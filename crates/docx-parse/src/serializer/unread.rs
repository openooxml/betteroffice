//! What a paragraph of the source holds and the model leaves out, such as a field or a link with
//! changes of its own, kept in what a save writes for that paragraph.

pub(super) mod restore;

#[doc(hidden)]
pub use restore::{MarkChange, change_numbers, change_of_mark};

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;

use crate::paragraph_identity::{
    ParagraphOccurrence, Tag, attribute, paragraph_occurrences, tags, unescaped,
};

use super::context::RecordedParagraphs;
use super::paragraph_ids::{
    S13SpliceAnchor, S13SplicedPart, S13StayedUnits, S13TouchedPart, S13WrittenParagraph,
};
use super::paragraph_settings::replaced;
use super::splice::{paragraph_span, required_prefixes, root_binds};

const CHANGES: [&str; 4] = ["w:ins", "w:del", "w:moveFrom", "w:moveTo"];

/// What is not read in a link: ruby text and a character with a form for other apps, as an emoji,
/// which are not read in a change either, and a control.
const UNREAD: [&str; 3] = ["<w:ruby", "<mc:AlternateContent", "<w:sdt"];

/// What the model reads in a simple field and does not write.
const IN_A_FIELD: [&str; 8] = [
    "<w:ruby",
    "<mc:AlternateContent",
    "<w:sdt",
    "<w:hyperlink",
    "<w:fldSimple",
    "<w:fldChar",
    "<w:bookmarkStart",
    "<m:oMath",
];

const DRAWN: [&str; 3] = ["<w:drawing", "<w:pict", "<w:object"];

/// Whether what an element `name` of `xml` holds `has` something, and no drawing.
fn holds(xml: &str, name: &str, has: impl Fn(&str) -> bool) -> bool {
    let end = format!("</{name}");
    xml.match_indices(&format!("<{name}")).any(|(at, start)| {
        let rest = &xml[at + start.len()..];
        // An empty one has no end to look for.
        if rest.find('>').is_none_or(|end| rest[..end].ends_with('/')) {
            return false;
        }
        let held = &rest[..rest.find(&end).unwrap_or(rest.len())];
        has(held) && !any(held, &DRAWN)
    })
}

fn any(xml: &str, names: &[&str]) -> bool {
    names.iter().any(|name| xml.contains(name))
}

/// Whether `xml` holds a tracked change.
#[doc(hidden)]
pub fn holds_change(xml: &str) -> bool {
    xml.match_indices("<w:").any(|(at, _)| {
        let name = &xml[at + 1..];
        let end = name.find(|next: char| next.is_whitespace() || next == '>' || next == '/');
        end.is_some_and(|end| CHANGES.contains(&&name[..end]))
    })
}

/// Whether a link of `xml` holds something that is not read there.
fn link_holds_more(xml: &str) -> bool {
    holds(xml, "w:hyperlink", |held| any(held, &UNREAD))
}

/// Whether a simple field of `xml` holds something the model reads and does not write.
fn field_holds_more(xml: &str) -> bool {
    holds(xml, "w:fldSimple", |held| {
        any(held, &IN_A_FIELD) || holds_change(held)
    })
}

/// Whether the paragraph `xml` holds a mark of a passage only some may edit. In such a paragraph only
/// what a tracked change or a link with one leaves out comes back, which [`restore`] places by these
/// marks.
fn holds_passage(xml: &str) -> bool {
    any(xml, &["<w:permStart", "<w:permEnd"])
}

/// Whether a paragraph of the part `xml` may hold something [`holds_unwritten`] looks for.
#[doc(hidden)]
pub fn may_hold_unwritten(xml: &str) -> bool {
    holds_change(xml) || link_holds_more(xml) || field_holds_more(xml)
}

/// Whether the paragraph `xml` holds something a save from the model would lose and [`keep`] can put
/// back.
#[doc(hidden)]
pub fn holds_unwritten(xml: &str) -> bool {
    holds_change(xml) || !holds_passage(xml) && may_hold_unwritten(xml)
}

/// Whether the text of the paragraph `xml` lacks a part that a save can put back; `fields` and
/// `passages` as in [`given_back_in`].
#[doc(hidden)]
pub fn leaves_out(xml: &str, fields: bool, passages: bool) -> bool {
    let changed = holds_change(xml);
    let lacks = || match fields && changed {
        true => restore::leaves_out(xml),
        false => changed || link_holds_more(xml),
    };
    given_back_in(xml, fields, passages) && lacks()
}

/// Whether a save puts something back into the edited paragraph `xml`. In a document one person has
/// open, which reads `fields` inside changes, not where the paragraph has a tracked change and its
/// part holds `passages` only some may edit.
fn given_back_in(xml: &str, fields: bool, passages: bool) -> bool {
    holds_unwritten(xml) && !(fields && passages && holds_change(xml))
}

/// The written paragraphs that hold something of a line of `source` with a mark of a passage. Lines
/// each joined to the next are one stretch, from the start of the first to the end of the last: a
/// mark anywhere in it counts for all of them.
fn beside_passages(
    source: &str,
    occurrences: &[ParagraphOccurrence],
    stayed: &[S13StayedUnits],
) -> HashSet<S13WrittenParagraph> {
    let mut lines: Vec<(Range<usize>, &S13StayedUnits)> = Vec::with_capacity(stayed.len());
    for stayed in stayed {
        let occurrence = occurrences.get(stayed.ordinal as usize);
        let span = occurrence.and_then(|occurrence| paragraph_span(source, occurrence));
        lines.extend(span.map(|span| (span, stayed)));
    }
    lines.sort_by_key(|(span, _)| span.start);
    let mut found = HashSet::new();
    for stretch in lines.chunk_by(|(_, line), (_, next)| line.joined_behind || next.joined_ahead) {
        // A line it met that is not known stands somewhere ahead of it, or behind.
        let ahead = stretch.first().filter(|(_, line)| !line.joined_ahead);
        let from = ahead.map_or(0, |(span, _)| span.start);
        let behind = stretch.last().filter(|(_, line)| !line.joined_behind);
        let end = stretch.iter().map(|(span, _)| span.end).max();
        let to = behind.and(end).unwrap_or(source.len());
        if holds_passage(&source[from..to]) {
            found.extend(stretch.iter().flat_map(|(_, line)| line.paragraphs()));
        }
    }
    found
}

/// Whether `xml` holds a mark a save may write beside another paragraph or take away with what it
/// belongs to: a page or column break, one of a comment, a permission or a move, or half a bookmark.
fn holds_lone_mark(xml: &str) -> bool {
    let Some(tags) = tags(xml) else {
        return true;
    };
    let bookmarks = whole_bookmarks(xml, &tags);
    tags.iter().any(|tag| match tag.name {
        "w:bookmarkStart" | "w:bookmarkEnd" if !tag.end => {
            let id = attribute(tag, "w:id").and_then(|at| unescaped(xml, at));
            !id.is_some_and(|id| bookmarks.contains(&*id))
        }
        "w:br" => {
            let kind = attribute(tag, "w:type").and_then(|at| unescaped(xml, at));
            matches!(kind.as_deref(), Some("page" | "column"))
        }
        // The mark of a note is written with its story.
        "w:footnoteRef" | "w:endnoteRef" => true,
        "w:commentReference"
        | "w:commentRangeStart"
        | "w:commentRangeEnd"
        | "w:permStart"
        | "w:permEnd"
        | "w:moveFromRangeStart"
        | "w:moveFromRangeEnd"
        | "w:moveToRangeStart"
        | "w:moveToRangeEnd" => true,
        _ => false,
    })
}

/// Puts what the model leaves out of each paragraph of `source` into the one `recorded` holds for
/// it, and into `serialized`, the whole part those were written in: the paragraph itself where
/// nobody edited it.
pub(super) fn keep(
    source: &str,
    part: &S13SplicedPart,
    recorded: &mut RecordedParagraphs,
    serialized: &mut String,
) {
    if recorded.conflict || !may_hold_unwritten(source) {
        return;
    }
    let Some(occurrences) = paragraph_occurrences(source) else {
        return;
    };
    let edited: HashSet<u32> = part.changed.iter().copied().collect();
    let target: &str = serialized;
    let paragraph = |ordinal: u32| {
        let occurrence = occurrences.get(ordinal as usize)?;
        Some(&source[paragraph_span(source, occurrence)?])
    };
    let bound = |xml: &str| {
        let prefixes = required_prefixes(xml)?;
        root_binds(target, source, &prefixes, false)
    };
    let kept: HashMap<u32, String> = recorded
        .written
        .iter()
        .filter(|&(ordinal, _)| !edited.contains(ordinal))
        .filter_map(|(&ordinal, written)| {
            let paragraph = paragraph(ordinal).filter(|xml| holds_unwritten(xml))?;
            let kept = unedited(paragraph, written)?;
            (bound(&kept) == Some(true)).then_some((ordinal, kept))
        })
        .collect();
    let fields = crate::xml::reads_fields_in_changes();
    let holds_passages = holds_passage(source);
    let passages = beside_passages(source, &occurrences, &part.stayed);
    let lines: Vec<_> = (part.stayed.iter())
        .filter(|stayed| !stayed.markers_only)
        .filter(|stayed| !kept.contains_key(&stayed.ordinal))
        .filter_map(|stayed| Some((paragraph(stayed.ordinal)?, stayed)))
        .filter(|(line, _)| given_back_in(line, fields, holds_passages))
        .collect();
    let known = recorded.inserted.len() == part.inserted.len();
    let written = |at| match at {
        S13WrittenParagraph::Source(ordinal) => recorded.written.get(&ordinal),
        S13WrittenParagraph::Inserted(at) => recorded.inserted.get(at as usize),
    };
    let written = |at| written(at).filter(|_| known).map(String::as_str);
    // The paragraphs behind which something new stands, and those that are gone.
    let parted: BTreeSet<u32> = (part.inserted.iter())
        .filter_map(|anchor| match *anchor {
            S13SpliceAnchor::After(at) => Some(at),
            S13SpliceAnchor::Before(at) => at.checked_sub(1),
        })
        .chain(part.removed.iter().copied())
        .collect();
    let beside = |from: u32, to: u32| parted.range(from..to).next().is_none();
    let count = occurrences.len() as u32;
    let rest = |ordinal: u32, bound: &dyn Fn(&str) -> bool| {
        let written = recorded.written.get(&ordinal)?;
        restore::without_fields(paragraph(ordinal)?, written, ordinal, bound)
    };
    // With the marks back a save takes another way, on which a passage may end elsewhere.
    let lists = if holds_passages { "" } else { source };
    let tries = fewer(lines, fields, lists);
    let marks = field_lines(count, paragraph);
    let changed = |line: u32| paragraph(line).is_some_and(holds_change);
    let saved = tries.into_iter().find_map(|(lines, parted)| {
        let mut inserted = HashMap::new();
        let bound = |xml: &str| bound(xml) == Some(true);
        let (back, mut kept) = with_fields(
            (&lines, &kept, parted),
            |barred| restore::restored(&lines, &passages, written, bound, barred),
            |whole, kept| {
                let there = |line| !part.removed.contains(&line);
                let undecided =
                    |line: u32| there(line) && (!edited.contains(&line) || !changed(line));
                let edited = whole.map(|whole| Edited {
                    whole,
                    undecided: &undecided,
                });
                drop_fields(count, marks.as_ref(), beside, edited, kept)
            },
            |ordinal| rest(ordinal, &bound),
        );
        for (at, whole) in back {
            match at {
                S13WrittenParagraph::Source(ordinal) => {
                    kept.insert(ordinal, whole);
                }
                S13WrittenParagraph::Inserted(at) => {
                    inserted.insert(at as usize, whole);
                }
            }
        }
        if kept.is_empty() && inserted.is_empty() {
            return None;
        }
        let whole = replaced(target, recorded, &kept, &inserted)?;
        fields_stand(&whole, target, source).then_some((whole, kept, inserted))
    });
    if let Some((whole, kept, inserted)) = saved {
        *serialized = whole;
        recorded.written.extend(kept);
        for (at, xml) in inserted {
            recorded.inserted[at] = xml;
        }
    }
}

/// `xml`, a part written whole, with what the model leaves out of the paragraphs of `source`: the
/// paragraph itself where `part` names it unedited, by ordinal and by the ID it is written with.
pub(super) fn keep_unedited(source: &str, part: &S13TouchedPart, xml: String) -> String {
    let source = part.opened.as_deref().unwrap_or(source);
    match with_unedited(source, part, &xml) {
        Some(whole) => whole,
        None => xml,
    }
}

/// Each of `names` with the paragraph of `xml` it stands for, in the stories that have as many
/// paragraphs as names: a save leaves none out and may add one, so these are the same ones.
fn named<'n>(
    names: &'n [(Option<String>, Vec<Option<String>>)],
    xml: &str,
    written: &[ParagraphOccurrence],
) -> Vec<(&'n str, usize)> {
    let mut stories: HashMap<Option<&str>, Vec<usize>> = HashMap::new();
    let mut end = 0;
    let lines = written.iter().enumerate().filter(|_| !names.is_empty());
    for (at, line) in lines {
        // One inside another stands in a text box.
        if line.tag.start >= end {
            end = paragraph_span(xml, line).map_or(line.tag.end, |span| span.end);
            let story = stories.entry(line.item_id.as_deref());
            story.or_default().push(at);
        }
    }
    let of_story = |(note, names): &'n (Option<String>, Vec<Option<String>>)| {
        let lines = stories.get(&note.as_deref())?;
        let named = names.iter().zip(lines.iter().copied());
        let named = named.filter_map(|(name, at)| Some((name.as_deref()?, at)));
        (names.len() == lines.len()).then_some(named)
    };
    let named = names.iter().filter_map(of_story).flatten();
    let nameless = named.filter(|(_, at)| written[*at].para_id.is_none());
    nameless.collect()
}

fn with_unedited(source: &str, part: &S13TouchedPart, xml: &str) -> Option<String> {
    let edited = part.lines.as_ref();
    if part.unedited.is_empty() && edited.is_none() {
        return None;
    }
    let occurrences = paragraph_occurrences(source)?;
    let written = paragraph_occurrences(xml)?;
    let mut places: HashMap<String, Option<usize>> = HashMap::new();
    for (at, occurrence) in written.iter().enumerate() {
        if let Some(id) = &occurrence.para_id {
            let place = places.entry(id.to_ascii_uppercase());
            place.and_modify(|at| *at = None).or_insert(Some(at));
        }
    }
    for (name, at) in named(&part.names, xml, &written) {
        let place = places.entry(name.to_owned());
        place.and_modify(|at| *at = None).or_insert(Some(at));
    }
    let paragraph = |ordinal: u32| {
        let occurrence = occurrences.get(ordinal as usize)?;
        Some(&source[paragraph_span(source, occurrence)?])
    };
    let mut spans = BTreeMap::new();
    let mut kept = HashMap::new();
    let place_of = |id: &str| {
        let named = places.get(id);
        *named.or_else(|| places.get(&id.to_ascii_uppercase()))?
    };
    let span_of = |id: &str| paragraph_span(xml, &written[place_of(id)?]);
    let mut stand: HashMap<u32, usize> = HashMap::new();
    let bound = |line: &str| {
        let prefixes = required_prefixes(line)?;
        root_binds(xml, source, &prefixes, false)
    };
    for (ordinal, id) in &part.unedited {
        let Some(span) = span_of(id) else {
            continue;
        };
        let line = paragraph(*ordinal).filter(|line| holds_unwritten(line));
        let Some(line) = line.and_then(|line| unedited(line, &xml[span.clone()])) else {
            continue;
        };
        if bound(&line) == Some(true) && !spans.contains_key(&span.start) {
            spans.insert(span.start, (span.end, *ordinal));
            stand.extend(place_of(id).map(|at| (*ordinal, at)));
            kept.insert(*ordinal, line);
        }
    }
    let fields = crate::xml::reads_fields_in_changes();
    let mut stands: HashMap<S13WrittenParagraph, Range<usize>> = HashMap::new();
    let (mut stayed, mut passages) = (Vec::new(), HashSet::new());
    if let Some(edited) = edited {
        let made = edited.made.iter().enumerate();
        let made = made.map(|(at, id)| (S13WrittenParagraph::Inserted(at as u32), id));
        // One nobody edited is its source or what the model writes, nothing in between.
        let named: HashSet<u32> = part.unedited.iter().map(|(ordinal, _)| *ordinal).collect();
        let own = edited.edited.iter();
        let own = own.filter(|(ordinal, _)| !named.contains(ordinal));
        let own = own.map(|(ordinal, id)| (S13WrittenParagraph::Source(*ordinal), id));
        let free = |span: &Range<usize>| !spans.contains_key(&span.start);
        let own = own.chain(made);
        stands.extend(own.filter_map(|(at, id)| Some((at, span_of(id).filter(free)?))));
        let holds_passages = holds_passage(source);
        let lines = (edited.stayed.iter())
            .filter(|stayed| !stayed.markers_only)
            .filter_map(|stayed| Some((paragraph(stayed.ordinal)?, stayed)))
            .filter(|(line, _)| given_back_in(line, fields, holds_passages));
        stayed.extend(lines);
        passages = beside_passages(source, &occurrences, &edited.stayed);
    }
    let written = |at| stands.get(&at).map(|span| &xml[span.clone()]);
    let beside = |from: u32, to: u32| {
        let places = stand.get(&from).zip(stand.get(&to));
        places.is_some_and(|(at, end)| end.checked_sub(*at) == Some((to - from) as usize))
    };
    let count = occurrences.len() as u32;
    let unedited: HashSet<u32> = part.unedited.iter().map(|(ordinal, _)| *ordinal).collect();
    let changed = |line: u32| paragraph(line).is_some_and(holds_change);
    let there = |line: u32| {
        let id = occurrences.get(line as usize)?.para_id.as_deref()?;
        place_of(id)
    };
    let rest = |ordinal: u32, bound: &dyn Fn(&str) -> bool| {
        let (start, (end, _)) = spans.iter().find(|(_, (_, line))| *line == ordinal)?;
        restore::without_fields(paragraph(ordinal)?, &xml[*start..*end], ordinal, bound)
    };
    let marks = field_lines(count, paragraph);
    let lists = if holds_passage(source) { "" } else { source };
    fewer(stayed, fields, lists)
        .into_iter()
        .find_map(|(stayed, parted)| {
            let bound = |line: &str| bound(line) == Some(true);
            let (back, mut kept) = with_fields(
                (&stayed, &kept, parted),
                |barred| restore::restored(&stayed, &passages, written, bound, barred),
                |whole, kept| {
                    let undecided = |line: u32| {
                        unedited.contains(&line) || there(line).is_some() && !changed(line)
                    };
                    let edited = whole.map(|whole| Edited {
                        whole,
                        undecided: &undecided,
                    });
                    drop_fields(count, marks.as_ref(), beside, edited, kept)
                },
                |ordinal| rest(ordinal, &bound),
            );
            let mut lines: BTreeMap<usize, (usize, String)> = BTreeMap::new();
            for (&start, &(end, ordinal)) in &spans {
                if let Some(line) = kept.remove(&ordinal) {
                    lines.insert(start, (end, line));
                }
            }
            for (at, line) in back {
                let span = &stands[&at];
                lines.insert(span.start, (span.end, line));
            }
            if lines.is_empty() {
                return None;
            }
            let mut whole = String::with_capacity(xml.len() + 1024);
            let mut cursor = 0;
            for (start, (end, line)) in lines {
                whole.push_str(&xml[cursor..start]);
                whole.push_str(&line);
                cursor = end;
            }
            whole.push_str(&xml[cursor..]);
            fields_stand(&whole, xml, source).then_some(whole)
        })
}

type EditedLine<'x> = (&'x str, &'x S13StayedUnits);

/// The `edited` lines to put something back into, fewer each time, and whether with their parts of
/// a field that goes on in another line: all of them with those, then without; those without a
/// tracked change, in a document one person has open, which reads `fields` inside changes; those
/// whose source holds no part of a field; none.
fn fewer<'x>(
    edited: Vec<EditedLine<'x>>,
    fields: bool,
    part: &str,
) -> Vec<(Vec<EditedLine<'x>>, bool)> {
    let of = |keep: &dyn Fn(&str) -> bool| {
        let lines = edited.iter().copied();
        lines.filter(|(source, _)| keep(source)).collect()
    };
    let mut tries = vec![of(&|source| !source.contains("w:fldChar")), Vec::new()];
    if fields {
        tries.insert(0, of(&|source| !holds_change(source)));
    }
    tries.insert(0, edited);
    tries.dedup_by_key(|lines| {
        let ordinals = lines.iter().map(|(_, stayed)| stayed.ordinal);
        ordinals.collect::<Vec<_>>()
    });
    let parted = tries.first().filter(|_| part.contains("w:fldChar"));
    let parted = parted.cloned();
    let parted = parted.into_iter().map(|lines| (lines, true));
    parted
        .chain(tries.into_iter().map(|lines| (lines, false)))
        .collect()
}

/// What `restored` puts back into the edited `lines`, and what is left of `kept` beside it: where
/// `parted` says so with the parts of fields that go on in another line. Of one that cannot stand
/// no line takes a part, so it is asked anew without the lines `drop` names, and of those kept the
/// `rest` stays where it was shown.
fn with_fields<Back>(
    (lines, kept, parted): (&[EditedLine<'_>], &HashMap<u32, String>, bool),
    restored: impl Fn(Option<&HashSet<u32>>) -> (Back, HashSet<u32>),
    drop: impl Fn(Option<&HashSet<u32>>, &mut HashMap<u32, String>) -> HashMap<u32, bool>,
    rest: impl Fn(u32) -> Option<String>,
) -> (Back, HashMap<u32, String>) {
    let mut barred = HashSet::new();
    loop {
        let (back, whole) = restored(parted.then_some(&barred));
        let mut left = kept.clone();
        let gone = drop(parted.then_some(&whole), &mut left);
        let before = barred.len();
        let edited = lines.iter().map(|(_, stayed)| stayed.ordinal);
        barred.extend(edited.filter(|line| gone.contains_key(line)));
        if !parted || barred.len() == before {
            let mut lines: Vec<u32> = kept.keys().copied().collect();
            lines.retain(|line| parted && gone.get(line) == Some(&true));
            left.extend(lines.iter().filter_map(|&line| Some((line, rest(line)?))));
            return (back, left);
        }
    }
}

/// Whether the fields of the part `saved` are whole, or no worse than in the one the model wrote or
/// in the `source`.
fn fields_stand(saved: &str, written: &str, source: &str) -> bool {
    let (stray, open) = field_faults(saved);
    let no_worse = |xml: &str| {
        let faults = field_faults(xml);
        stray <= faults.0 && open <= faults.1
    };
    (stray, open) == (0, 0) || no_worse(written) || no_worse(source)
}

/// How many field characters of `xml` stand outside a field, separate one again or end one that has
/// no separator around a text or the end of a line, and how many fields do not end.
fn field_faults(xml: &str) -> (usize, usize) {
    let mut stray = 0;
    let shows = |xml: &str| {
        ["<w:t>", "<w:t ", "</w:p>"]
            .iter()
            .any(|at| xml.contains(at))
    };
    // The open fields: where each begins, and whether it has its separator.
    let mut open = Vec::new();
    for (at, name) in xml.match_indices("<w:fldChar") {
        let tag = &xml[at + name.len()..];
        let tag = tag.split_once('>').map_or(tag, |(tag, _)| tag);
        let kind = tag.split_once("w:fldCharType").map_or("", |(_, kind)| kind);
        let kind = kind.trim_start_matches(|at: char| at.is_whitespace() || "='\"".contains(at));
        if kind.starts_with("begin") {
            open.push((at, false));
        } else if kind.starts_with("end") {
            let whole = |(from, separated)| separated || !shows(&xml[from..at]);
            stray += usize::from(!open.pop().is_some_and(whole));
        } else {
            match open.last_mut() {
                Some((_, separated)) if !*separated => *separated = true,
                _ => stray += 1,
            }
        }
    }
    (stray, open.len())
}

/// What came back into the lines somebody edited, where a field may go on in another line.
struct Edited<'e> {
    /// Those that hold all their parts of such fields again.
    whole: &'e HashSet<u32>,
    /// Whether a line stands and nobody can have decided what it showed: nobody edited it, or it
    /// holds no change.
    undecided: &'e dyn Fn(u32) -> bool,
}

/// What [`field_marks`] says of each line with a mark of a field.
type FieldLines = HashMap<u32, Vec<(String, bool)>>;

/// The lines that hold marks of fields, or `None` where those of one cannot be read.
fn field_lines<'x>(
    paragraphs: u32,
    paragraph: impl Fn(u32) -> Option<&'x str>,
) -> Option<FieldLines> {
    let lines = (0..paragraphs).filter_map(|line| Some((line, paragraph(line)?)));
    let lines = lines.filter(|(_, xml)| xml.contains("w:fldChar"));
    lines
        .map(|(line, xml)| Some((line, field_marks(xml)?)))
        .collect()
}

#[cfg(test)]
fn drop_parted_fields<'x>(
    paragraphs: u32,
    paragraph: impl Fn(u32) -> Option<&'x str>,
    beside: impl Fn(u32, u32) -> bool,
    edited: Option<Edited<'_>>,
    kept: &mut HashMap<u32, String>,
) -> HashMap<u32, bool> {
    let lines = field_lines(paragraphs, paragraph);
    drop_fields(paragraphs, lines.as_ref(), beside, edited, kept)
}

/// Takes the paragraphs of a field out of `kept` when the model may leave out a mark of it and not
/// all of them are in there, or `edited` and whole, or those up to its separator do not stand
/// `beside` each other as they did: of such a field it may write only a part, or none, and what
/// somebody put between two of them may stand in its code. Says whose parts of a field may not
/// stand, and whether all else in such a line was shown.
fn drop_fields(
    paragraphs: u32,
    lines: Option<&FieldLines>,
    beside: impl Fn(u32, u32) -> bool,
    edited: Option<Edited<'_>>,
    kept: &mut HashMap<u32, String>,
) -> HashMap<u32, bool> {
    let Some(lines) = lines else {
        kept.clear();
        return (0..paragraphs).map(|line| (line, false)).collect();
    };
    let mut open: Vec<Field> = Vec::new();
    let mut fields: Vec<Field> = Vec::new();
    for ordinal in 0..paragraphs {
        for field in open.iter_mut().filter(|field| !field.separated) {
            field.paragraphs.insert(ordinal);
        }
        for &(ref kind, unread) in lines.get(&ordinal).into_iter().flatten() {
            if kind == TEXT {
                for field in &mut open {
                    field.shows |= field.separated && field.paragraphs.first() == Some(&ordinal);
                }
                continue;
            }
            if kind == "begin" {
                open.push(Field::default());
            }
            if let Some(field) = open.last_mut() {
                field.paragraphs.insert(ordinal);
                field.unread |= unread;
                field.separated |= kind == "separate";
                if kind == "separate" {
                    field.code = field.code.or(Some(ordinal));
                }
            }
            if kind == "end" {
                let lone = || Field {
                    paragraphs: BTreeSet::from([ordinal]),
                    unread,
                    ..Default::default()
                };
                let ended = open.pop().map(|field| Field {
                    ends: true,
                    ..field
                });
                fields.push(ended.unwrap_or_else(lone));
            }
        }
    }
    fields.append(&mut open);
    // One that is not whole in the source stays only where nobody edited its lines.
    let several = |field: &Field| field.paragraphs.len() > 1 || edited.is_some() && !field.ends;
    fields.retain(|field| field.unread && several(field));
    let stands = |field: &Field| {
        let in_code = |line: u32| edited.is_none() || field.code.is_none_or(|code| line <= code);
        // Where the code goes on in another line, words put into one of these may stand in it.
        let only_code = field.paragraphs.first() != field.code.as_ref();
        let again = |line: u32| {
            edited
                .as_ref()
                .is_some_and(|edited| edited.whole.contains(&line))
        };
        let held = |&line: &u32| {
            let again = again(line) && field.ends && !(only_code && in_code(line));
            kept.contains_key(&line) || again
        };
        let next = field.paragraphs.iter().skip(1);
        let pairs = || field.paragraphs.iter().zip(next.clone());
        let near = || pairs().all(|(&from, &to)| beside(from, to));
        // Nothing beside its beginning says whether what it shows was decided: where somebody edited
        // one of its lines or put a new one there, nothing between them may have been.
        let seen = edited.as_ref().is_none_or(|edited| {
            let inner = field.paragraphs.first().zip(field.paragraphs.last());
            let mut inner = inner.map_or(0..0, |(from, to)| from + 1..*to);
            let alone = || !field.paragraphs.iter().any(|&line| again(line)) && near();
            field.shows || alone() || inner.all(edited.undecided)
        });
        field.paragraphs.iter().all(held)
            && pairs().all(|(&from, &to)| !in_code(to) || beside(from, to))
            && seen
    };
    let parted = (0..fields.len()).filter(|&at| !stands(&fields[at]));
    let mut parted: Vec<usize> = parted.collect();
    // A field goes with each of its paragraphs, and with it the others that share one.
    let mut held: HashMap<u32, Vec<usize>> = HashMap::new();
    for (at, field) in fields.iter().enumerate() {
        for &ordinal in &field.paragraphs {
            held.entry(ordinal).or_default().push(at);
        }
    }
    let mut gone = HashMap::new();
    while let Some(at) = parted.pop() {
        let field = std::mem::take(&mut fields[at]);
        for &ordinal in &field.paragraphs {
            kept.remove(&ordinal);
            *gone.entry(ordinal).or_insert(true) &= field.shows_in(ordinal);
            parted.extend(held.remove(&ordinal).into_iter().flatten());
        }
    }
    gone
}

/// The paragraphs that hold the marks of one field or stand in its code, and whether the model may
/// leave a mark out.
#[derive(Default)]
struct Field {
    paragraphs: BTreeSet<u32>,
    unread: bool,
    separated: bool,
    /// The paragraph its separator stands in.
    code: Option<u32>,
    /// Whether it shows a text in the paragraph it begins in.
    shows: bool,
    ends: bool,
}

impl Field {
    /// Whether none of the `line` stands in its code.
    fn shows_in(&self, line: u32) -> bool {
        let begins = || self.paragraphs.first() == Some(&line);
        self.code
            .is_some_and(|code| code < line || code == line && begins())
    }
}

/// What [`field_marks`] says for a text.
const TEXT: &str = "text";

/// The field characters of a paragraph, and whether the model may leave each out, with its texts.
fn field_marks(xml: &str) -> Option<Vec<(String, bool)>> {
    let tags = tags(xml)?;
    let unread = unread(&tags);
    let marks = tags
        .iter()
        .filter(|tag| !tag.end && ["w:fldChar", "w:t"].contains(&tag.name));
    let mark = |tag: &Tag<'_>| {
        if tag.name == "w:t" {
            return Some((TEXT.to_owned(), false));
        }
        let kind = unescaped(xml, attribute(tag, "w:fldCharType")?)?;
        let start = tag.range.start;
        Some((kind, unread.iter().any(|range| range.contains(&start))))
    };
    marks.map(mark).collect()
}

/// The paragraph `source` under the start tag of `written`, what the model writes for it, when it
/// holds something the model leaves out and `written` is all the rest of it. The last paragraph of
/// a section takes its properties from `written`: the section may have changed.
fn unedited(source: &str, written: &str) -> Option<String> {
    let from = tags(source)?;
    // A second prefix for the names read below, or a value that is not well formed.
    let strange = |(name, at): &(&str, Range<usize>)| match unescaped(source, at.clone()) {
        Some(value) => name.starts_with("xmlns") && value.contains("wordprocessingml"),
        None => true,
    };
    if from.iter().flat_map(|tag| &tag.attributes).any(strange) {
        return None;
    }
    let into = tags(written)?;
    let nested = |tags: &[Tag<'_>]| tags.iter().skip(1).any(|tag| !tag.end && tag.name == "w:p");
    let section = |tags: &[Tag<'_>]| tags.iter().any(|tag| tag.name == "w:sectPr");
    if nested(&from) || nested(&into) {
        return None;
    }
    let unread = unread(&from);
    if unread.is_empty() || settings(source, &from) != settings(written, &into) {
        return None;
    }
    let mut changes = Changes::default();
    let held = Content::read(source, &from, &unread, &mut changes)?;
    if !held.holds_all_but(&Content::read(written, &into, &[], &mut changes)?) {
        return None;
    }
    let open = written[into.first()?.range.clone()].trim_end_matches("/>");
    let open = open.trim_end_matches('>');
    let mut properties = "";
    let mut start = from.first()?.range.end;
    if section(&from) || section(&into) {
        properties = &written[into.first()?.range.end..content_start(&into)?];
        start = content_start(&from)?;
    }
    Some(format!("{open}>{properties}{}", &source[start..]))
}

/// Where the content of a paragraph begins, behind its properties.
fn content_start(tags: &[Tag<'_>]) -> Option<usize> {
    let start = tags.first()?.range.end;
    if tags.get(1).is_none_or(|tag| tag.name != "w:pPr") {
        return Some(start);
    }
    let mut depth = 0usize;
    for tag in tags[1..].iter().filter(|tag| tag.name == "w:pPr") {
        if tag.end {
            depth = depth.checked_sub(1)?;
        } else if !tag.empty {
            depth += 1;
        }
        if depth == 0 {
            return Some(tag.range.end);
        }
    }
    None
}

/// Where in a paragraph the model may leave something out: the changes that hold a field, a
/// formula, a link, another change, ruby text or an emoji, the links that hold a change or something
/// else [`UNREAD`], and the simple fields that hold any of these or a bookmark. Only the changes and
/// the links that hold one in a paragraph [`holds_passage`] tells.
fn unread(tags: &[Tag<'_>]) -> Vec<Range<usize>> {
    let passage = (tags.iter()).any(|tag| matches!(tag.name, "w:permStart" | "w:permEnd"));
    let mut open: Vec<(&str, usize, bool)> = Vec::new();
    let mut found = Vec::new();
    for tag in tags {
        if tag.end {
            if let Some((_, start, true)) = open.pop() {
                found.push(start..tag.range.end);
            }
            continue;
        }
        let change = CHANGES.contains(&tag.name);
        let inner = change
            || matches!(tag.name, "w:fldSimple" | "w:fldChar" | "w:hyperlink")
            || tag.name.starts_with("m:oMath");
        let unread = !passage && matches!(tag.name, "w:ruby" | "mc:AlternateContent" | "w:sdt");
        let in_field = !passage && (inner || unread || tag.name == "w:bookmarkStart");
        for (name, _, holds) in &mut open {
            *holds |= (inner || unread && tag.name != "w:sdt") && CHANGES.contains(name)
                || (change || unread) && *name == "w:hyperlink"
                || in_field && *name == "w:fldSimple";
        }
        if !tag.empty {
            open.push((tag.name, tag.range.start, false));
        }
    }
    found
}

/// The style and list position of a paragraph.
fn settings<'x>(xml: &'x str, tags: &[Tag<'_>]) -> Vec<(String, &'x str)> {
    tags.iter()
        .take_while(|tag| !(tag.end && tag.name == "w:pPr"))
        .filter(|tag| matches!(tag.name, "w:pStyle" | "w:numId" | "w:ilvl"))
        .filter_map(|tag| Some((tag.name.to_owned(), &xml[attribute(tag, "w:val")?])))
        .collect()
}

/// One character or object of a paragraph, with the changes around it by their place in
/// [`Changes`].
#[derive(PartialEq)]
struct Piece {
    what: What,
    changes: usize,
    unread: bool,
}

#[derive(PartialEq, Eq, Hash)]
enum What {
    Character(char),
    Object(String),
}

/// The changes that stand around pieces: each name with its author once, and each set of them once.
#[derive(Default)]
struct Changes {
    names: HashMap<String, usize>,
    around: HashMap<Vec<usize>, usize>,
}

impl Changes {
    fn name(&mut self, name: String) -> usize {
        let next = self.names.len();
        *self.names.entry(name).or_insert(next)
    }

    fn place(&mut self, open: &[(&str, Option<usize>)]) -> usize {
        let next = self.around.len();
        let around = open.iter().filter_map(|(_, change)| *change).collect();
        *self.around.entry(around).or_insert(next)
    }
}

/// Whether `name` is an end of a move or of a change to custom XML, which may lie in two paragraphs.
fn marks_a_range(name: &str) -> bool {
    let range = name.ends_with("RangeStart") || name.ends_with("RangeEnd");
    range && (name.starts_with("w:move") || name.starts_with("w:customXml"))
}

/// The ids of the bookmarks that begin and end in `xml`.
fn whole_bookmarks(xml: &str, tags: &[Tag<'_>]) -> HashSet<String> {
    let ids = |name: &str| -> HashSet<String> {
        let marks = tags.iter().filter(|tag| !tag.end && tag.name == name);
        marks
            .filter_map(|tag| unescaped(xml, attribute(tag, "w:id")?))
            .collect()
    };
    let ends = ids("w:bookmarkEnd");
    let mut whole = ids("w:bookmarkStart");
    whole.retain(|id| ends.contains(id));
    whole
}

/// What a paragraph holds: its pieces in order, and the marks between them, which a save may write
/// in another order or take from another paragraph.
#[derive(Default)]
struct Content {
    pieces: Vec<Piece>,
    /// How often each mark stands there, and how many of these in what the model leaves out.
    marks: BTreeMap<String, (usize, usize)>,
}

impl Content {
    fn read(
        xml: &str,
        tags: &[Tag<'_>],
        unread: &[Range<usize>],
        changes: &mut Changes,
    ) -> Option<Self> {
        let mut open: Vec<(&str, Option<usize>)> = Vec::new();
        let mut around = changes.place(&open);
        let mut content = Self::default();
        let whole = whole_bookmarks(xml, tags);
        // The open fields, and whether the model may leave out where each begins: then it leaves out
        // the other marks of it too, whatever they stand in.
        let mut fields: Vec<bool> = Vec::new();
        for (index, tag) in tags.iter().enumerate() {
            if tag.end {
                if open.pop().is_some_and(|(_, change)| change.is_some()) {
                    around = changes.place(&open);
                }
                continue;
            }
            let value = |name: &str| {
                let value = attribute(tag, name).and_then(|range| unescaped(xml, range));
                value.unwrap_or_default()
            };
            if !tag.empty {
                let change = CHANGES.contains(&tag.name);
                let name = change.then(|| format!("{} {}", tag.name, value("w:author")));
                open.push((tag.name, name.map(|name| changes.name(name))));
                if change {
                    around = changes.place(&open);
                }
            }
            let mut in_unread = unread.iter().any(|range| range.contains(&tag.range.start));
            if tag.name == "w:fldChar" {
                match value("w:fldCharType").as_str() {
                    "begin" => fields.push(in_unread),
                    "end" => in_unread |= fields.pop().unwrap_or_default(),
                    _ => in_unread |= fields.last().copied().unwrap_or_default(),
                }
            }
            // A page or column break may stand with the next paragraph, and is never just missing.
            let flows = tag.name == "w:br" && matches!(value("w:type").as_str(), "page" | "column");
            let mut add = |what: What| {
                content.pieces.push(Piece {
                    what,
                    changes: around,
                    unread: in_unread && !flows,
                });
            };
            let bookmark = || in_unread && whole.contains(&value("w:id"));
            let mark = match tag.name {
                "w:t" | "w:delText" if !tag.empty => {
                    let end = tags
                        .get(index + 1)
                        .map_or(tag.range.end, |next| next.range.start);
                    let text = if xml[tag.range.end..end].contains('<') {
                        super::field_data::text_in(&xml[tag.range.end..end])
                    } else {
                        unescaped(xml, tag.range.end..end)?
                    };
                    text.chars().for_each(|next| add(What::Character(next)));
                    None
                }
                "w:noBreakHyphen" => {
                    add(What::Character('\u{2011}'));
                    None
                }
                "w:softHyphen" => {
                    add(What::Character('\u{ad}'));
                    None
                }
                "w:tab" | "w:br" | "w:cr" | "w:sym"
                    if open.iter().any(|(name, _)| *name == "w:r") =>
                {
                    let (kind, character) = (value("w:type"), value("w:char"));
                    add(What::Object(format!("{} {kind}{character}", tag.name)));
                    None
                }
                "w:drawing" | "w:pict" | "w:object" | "m:oMath" | "w:sdt" => {
                    add(What::Object(tag.name.to_owned()));
                    None
                }
                "w:footnoteReference" | "w:endnoteReference" => {
                    add(What::Object(format!("{} {}", tag.name, value("w:id"))));
                    None
                }
                // The mark of a note stands with its first paragraph, whichever that is.
                "w:footnoteRef" | "w:endnoteRef" => {
                    add(What::Object(tag.name.to_owned()));
                    None
                }
                "w:fldChar" if !open.iter().any(|(_, change)| change.is_some()) => {
                    add(What::Object(format!(
                        "w:fldChar {}",
                        value("w:fldCharType")
                    )));
                    None
                }
                "w:commentReference" | "w:commentRangeStart" | "w:commentRangeEnd" => {
                    Some((value("w:id"), false))
                }
                "w:permStart" | "w:permEnd" => Some((value("w:id"), false)),
                "w:bookmarkStart" => Some((value("w:name"), bookmark())),
                "w:bookmarkEnd" => Some((String::new(), bookmark())),
                name if marks_a_range(name) => Some((value("w:id"), false)),
                _ => None,
            };
            if let Some((id, unread)) = mark {
                let held = content.marks.entry(format!("{} {id}", tag.name));
                let (all, missing) = held.or_default();
                *all += 1;
                *missing += usize::from(unread);
            }
        }
        Some(content)
    }

    /// Whether `written` is this without some of what the model leaves out.
    fn holds_all_but(&self, written: &Self) -> bool {
        let marks = self.marks.iter().all(|(mark, (all, unread))| {
            let written = written.marks.get(mark).map_or(0, |(all, _)| *all);
            written <= *all && written + unread >= *all
        });
        let known = |mark: &String| self.marks.contains_key(mark);
        marks && written.marks.keys().all(known) && holds_all_but(&self.pieces, &written.pieces)
    }
}

/// The most steps a paragraph is compared in.
const MOST_STEPS: usize = 1 << 27;

/// Whether `written` is `source` without some of its unread pieces. Bit `n` of `reached` says that
/// the first `n` pieces of `written` can stand for what was read of `source`.
fn holds_all_but(source: &[Piece], written: &[Piece]) -> bool {
    let words = written.len() / 64 + 1;
    if source.len().saturating_mul(words) > MOST_STEPS {
        return false;
    }
    let mut places: HashMap<(&What, usize), Vec<u64>> = HashMap::new();
    for (at, piece) in written.iter().enumerate() {
        let same = places.entry((&piece.what, piece.changes));
        same.or_insert_with(|| vec![0; words])[at / 64] |= 1 << (at % 64);
        if places.len().saturating_mul(words) > MOST_STEPS / 16 {
            return false;
        }
    }
    let mut reached = vec![0u64; words];
    reached[0] = 1;
    for piece in source {
        let same = places.get(&(&piece.what, piece.changes));
        let mut carried = 0;
        for (word, here) in reached.iter_mut().enumerate() {
            let next = same.map_or(0, |same| *here & same[word]);
            let stays = if piece.unread { *here } else { 0 };
            *here = stays | next << 1 | carried;
            carried = next >> 63;
        }
        if reached.iter().all(|word| *word == 0) {
            return false;
        }
    }
    reached[written.len() / 64] >> (written.len() % 64) & 1 == 1
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::serializer::paragraph_ids::{S13EditedLines, S13StayedRun};

    const RUN: &str = "<w:r><w:t>known</w:t></w:r>";
    const FIELD: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF a </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;

    fn change(name: &str, inner: &str) -> String {
        format!(r#"<w:{name} w:id="4" w:author="Ada">{inner}</w:{name}>"#)
    }

    fn paragraph(id: &str, inner: &str) -> String {
        format!(r#"<w:p w14:paraId="{id}">{inner}</w:p>"#)
    }

    fn held(source: &str, written: &str) -> Option<String> {
        unedited(&paragraph("1", source), &paragraph("2", written))
    }

    #[test]
    fn the_last_line_of_a_section_keeps_its_content_under_the_section_written() {
        let field = r#"<w:ins w:id="1" w:author="A"><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:ins>"#;
        let line = |top: u32, held: &str| {
            format!(
                r#"<w:p><w:pPr><w:pStyle w:val="B"/><w:sectPr><w:pgMar w:top="{top}"/></w:sectPr></w:pPr><w:r><w:t>Next</w:t></w:r>{held}</w:p>"#
            )
        };
        let kept = unedited(&line(1, field), &line(2, ""));
        assert_eq!(kept, Some(line(2, field)));
    }

    #[test]
    fn what_the_model_leaves_out_comes_back_under_the_written_start_tag() {
        let link = |inner: &str| format!(r#"<w:hyperlink w:anchor="a">{inner}</w:hyperlink>"#);
        let simple = format!(r#"<w:fldSimple w:instr=" PAGE ">{RUN}</w:fldSimple>"#);
        let known = |inner: &str| format!("{RUN}{inner}{RUN}");
        for (source, written) in [
            (change("ins", FIELD), change("ins", "")),
            (change("ins", &known(FIELD)), change("ins", &known(""))),
            (change("del", &simple), String::new()),
            (change("ins", &change("del", RUN)), change("ins", "")),
            (link(&change("ins", RUN)), String::new()),
            (
                format!("<w:r><w:t>\u{2011}</w:t></w:r>{}", change("ins", FIELD)),
                "<w:r><w:noBreakHyphen/></w:r>".to_owned(),
            ),
            (link(&known(&change("del", RUN))), link(&known(""))),
        ] {
            assert_eq!(held(&source, &written), Some(paragraph("2", &source)));
        }
        let source = change("ins", FIELD);
        assert_eq!(
            unedited(&paragraph("1", &source), r#"<w:p w14:paraId="2"/>"#),
            Some(paragraph("2", &source))
        );
    }

    #[test]
    fn a_line_keeps_a_field_whose_other_marks_stand_in_no_change() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let code = "<w:r><w:instrText> SEQ </w:instrText></w:r>";
        let begun = change("ins", &format!("{}{code}", mark("begin")));
        let shown = change("ins", RUN);
        let [separate, end] = ["separate", "end"].map(mark);
        for (source, kept) in [
            (
                format!("{begun}{separate}{shown}{}", change("ins", &end)),
                true,
            ),
            (format!("{begun}{separate}{shown}{end}"), true),
            // A field the model reads, one of whose marks is missing.
            (
                format!("{begun}{}{code}{separate}{shown}{end}", mark("begin")),
                false,
            ),
        ] {
            let source = paragraph("1", &source);
            let written = paragraph("1", &shown);
            assert_eq!(
                unedited(&source, &written).as_ref() == Some(&source),
                kept,
                "{source}"
            );
        }
    }

    #[test]
    fn the_paragraphs_of_one_field_are_kept_together() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let lines = [
            change(
                "ins",
                &format!("{}{}{FIELD}", mark("begin"), mark("separate")),
            ),
            change("ins", FIELD),
            change("ins", &mark("end")),
            change("ins", FIELD),
        ];
        let line = |ordinal: u32| lines.get(ordinal as usize).map(String::as_str);
        for (held, left) in [
            (vec![0, 1, 2, 3], vec![0, 1, 2, 3]),
            (vec![0, 2, 3], vec![0, 2, 3]),
            (vec![0, 1, 3], vec![1, 3]),
            (vec![1, 2], vec![1]),
        ] {
            let held = held.into_iter().map(|ordinal| (ordinal, String::new()));
            let mut kept: HashMap<u32, String> = held.collect();
            drop_parted_fields(4, line, |_, _| true, None, &mut kept);
            let mut ordinals: Vec<u32> = kept.into_keys().collect();
            ordinals.sort_unstable();
            assert_eq!(ordinals, left);
        }
    }

    #[test]
    fn a_field_of_several_lines_gives_up_all_of_them_or_none() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let line = |shape: &str| {
            let marks = shape.chars().map(|at| match at {
                '{' => change("ins", &mark("begin")),
                '|' => mark("separate"),
                '}' => change("ins", &mark("end")),
                _ => "<w:r><w:t>x</w:t></w:r>".to_owned(),
            });
            format!("<w:p>{}</w:p>", marks.collect::<String>())
        };
        // The lines kept as their source, those that hold their parts again, one that changed, and
        // whose parts may not stand.
        for (shape, kept, whole, changed, gone) in [
            ("{|x/x/x}", vec![2], vec![0], 1, vec![]),
            ("{|x/x/x}", vec![2], vec![], 1, vec![0, 2]),
            ("{|x/x/x}", vec![], vec![0, 2], 1, vec![]),
            ("{/|x/x}", vec![1, 2], vec![0], 0, vec![0, 1, 2]),
            ("{|/x/x}", vec![2], vec![0], 0, vec![]),
            ("{|/x/x}", vec![2], vec![0], 1, vec![0, 2]),
            ("{|x/x/x", vec![], vec![0], 0, vec![0]),
            ("x/x/x}", vec![], vec![2], 2, vec![2]),
            ("{|x/x}{|x/x}", vec![0], vec![1], 2, vec![0, 1, 2]),
            ("{|x/x}{|x/x}", vec![0, 2], vec![1], 1, vec![]),
        ] {
            let lines: Vec<String> = shape.split('/').map(line).collect();
            let line = |ordinal: u32| lines.get(ordinal as usize).map(String::as_str);
            let mut kept: HashMap<u32, String> =
                kept.into_iter().map(|at| (at, String::new())).collect();
            let edited = Edited {
                whole: &whole.iter().copied().collect(),
                undecided: &|line| line != changed,
            };
            let beside = |_: u32, _: u32| true;
            let found = drop_parted_fields(3, line, beside, Some(edited), &mut kept);
            let mut found: Vec<u32> = found.into_keys().collect();
            found.sort_unstable();
            assert_eq!(found, gone, "{shape} {whole:?} {changed}");
            assert!(!gone.iter().any(|at| kept.contains_key(at)), "{shape}");
        }
    }

    #[test]
    fn a_line_that_holds_only_code_goes_with_the_field_around_it() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let code = "<w:r><w:instrText> DATE </w:instrText></w:r>";
        let lines = [
            change("ins", &mark("begin")),
            change("ins", &change("ins", code)),
            change("ins", &format!("{}{}", mark("separate"), mark("end"))),
        ];
        let line = |ordinal: u32| lines.get(ordinal as usize).map(String::as_str);
        for (held, left) in [(vec![0, 1, 2], 3), (vec![1], 0), (vec![1, 2], 0)] {
            let held = held.into_iter().map(|ordinal| (ordinal, String::new()));
            let mut kept: HashMap<u32, String> = held.collect();
            drop_parted_fields(3, line, |_, _| true, None, &mut kept);
            assert_eq!(kept.len(), left);
        }
        // Whole, but with something new between two of its lines.
        let mut kept: HashMap<u32, String> = (0..3).map(|at| (at, String::new())).collect();
        drop_parted_fields(3, line, |from, to| (from, to) != (1, 2), None, &mut kept);
        assert!(kept.is_empty());
    }

    #[test]
    fn each_field_of_a_long_part_is_asked_once() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let begins = change("ins", &format!("{}{}", mark("begin"), mark("separate")));
        let ends = change("ins", &mark("end"));
        // Each field ends in the line the next one begins in, or in one of its own.
        for shared in [true, false] {
            let both = format!("{ends}{begins}");
            let line = |ordinal: u32| match ordinal {
                0 => Some(begins.as_str()),
                3999 => Some(ends.as_str()),
                _ if shared => Some(both.as_str()),
                _ if ordinal % 2 == 0 => Some(begins.as_str()),
                _ => Some(ends.as_str()),
            };
            let mut kept: HashMap<u32, String> = (0..4000).map(|at| (at, String::new())).collect();
            let asked = std::cell::Cell::new(0);
            let beside = |from: u32, _: u32| {
                asked.set(asked.get() + 1);
                from < 2000
            };
            drop_parted_fields(4000, line, beside, None, &mut kept);
            assert_eq!(kept.len(), if shared { 0 } else { 2000 });
            assert!(asked.get() < 4000, "{}", asked.get());
        }
    }

    /// The lines of `kept` that stay, by looking for each field from its beginning and starting
    /// again after each one that goes. A line is its marks, `true` for one in a change.
    fn stay(lines: &[Vec<(char, bool)>], gaps: &[usize], mut kept: Vec<bool>) -> Vec<bool> {
        let marks: Vec<_> = (lines.iter().enumerate())
            .flat_map(|(line, marks)| {
                marks
                    .iter()
                    .map(move |&(kind, unread)| (line, kind, unread))
            })
            .collect();
        let fields = (marks.iter().enumerate()).filter(|(_, mark)| mark.1 == '{');
        let fields: Vec<_> = fields
            .map(|(at, &(begun, _, begin))| {
                let (mut depth, mut unread, mut own) = (0, begin, vec![begun]);
                let mut code = Some(lines.len() - 1);
                for &(line, kind, changed) in &marks[at + 1..] {
                    match kind {
                        '{' => depth += 1,
                        '}' if depth > 0 => depth -= 1,
                        _ if depth > 0 => {}
                        _ => {
                            unread |= changed;
                            own.push(line);
                            own.extend(code.take().map(|_| begun..=line).into_iter().flatten());
                            if kind == '}' {
                                break;
                            }
                        }
                    }
                }
                own.extend(code.map(|last| begun..=last).into_iter().flatten());
                own.sort_unstable();
                own.dedup();
                (unread, own)
            })
            .filter(|(unread, own)| *unread && own.len() > 1)
            .collect();
        let parted = |own: &[usize], kept: &[bool]| {
            own.iter().any(|&line| !kept[line])
                || (own.windows(2))
                    .any(|pair| gaps.iter().any(|at| (pair[0]..pair[1]).contains(at)))
        };
        while let Some((_, own)) = (fields.iter())
            .find(|(_, own)| own.iter().any(|&line| kept[line]) && parted(own, &kept))
        {
            own.iter().for_each(|&line| kept[line] = false);
        }
        kept
    }

    #[test]
    fn lines_without_a_change_are_tried_by_themselves_where_one_person_has_the_document_open() {
        let sources = [change("ins", RUN), FIELD.to_owned()];
        let stayed = [0, 1].map(|ordinal| S13StayedUnits {
            ordinal,
            ..Default::default()
        });
        for (fields, expected) in [
            (true, &[&[0, 1][..], &[0, 1], &[1], &[0], &[]][..]),
            (false, &[&[0, 1], &[0, 1], &[0], &[]]),
        ] {
            let lines = sources.iter().map(String::as_str).zip(&stayed).collect();
            let tries = fewer(lines, fields, FIELD);
            // Only the first one takes the parts of a field that goes on in another line.
            let parted: Vec<usize> = (0..tries.len()).filter(|&at| tries[at].1).collect();
            assert_eq!(parted, [0]);
            let tries = tries.into_iter().map(|(lines, _)| {
                let ordinals = lines.iter().map(|(_, stayed)| stayed.ordinal);
                ordinals.collect::<Vec<_>>()
            });
            assert_eq!(tries.collect::<Vec<_>>(), expected);
        }
    }

    #[test]
    fn the_fields_of_random_lines_go_as_when_each_is_looked_for_anew() {
        let mut seed = 0x2545_f491_4f6c_dd1du64;
        let mut next = |below: u64| {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            (seed >> 11) % below
        };
        let mut dropped = 0;
        for _ in 0..6000 {
            let count = 2 + next(5) as usize;
            let mut lines = vec![Vec::new(); count];
            // Mostly whole fields, one inside another or side by side, and now and then a loose mark.
            let mut open: Vec<bool> = Vec::new();
            for line in &mut lines {
                for _ in 0..next(5) {
                    let kind = match (open.last().copied(), next(12)) {
                        (_, 0) => ['{', '|', '}'][next(3) as usize],
                        (Some(false), 1..=5) => '|',
                        (Some(true), 1..=6) => '}',
                        _ => '{',
                    };
                    match kind {
                        '{' => open.push(false),
                        '}' => drop(open.pop()),
                        _ => {
                            if let Some(separated) = open.last_mut() {
                                *separated = true;
                            }
                        }
                    }
                    line.push((kind, next(3) > 0));
                }
            }
            let gaps: Vec<_> = (0..count - 1).filter(|_| next(9) == 0).collect();
            let held: Vec<_> = (0..count).map(|_| next(8) > 0).collect();
            let xml = |marks: &Vec<(char, bool)>| {
                let marks = marks.iter().map(|&(kind, changed)| {
                    let kind = match kind {
                        '{' => "begin",
                        '|' => "separate",
                        _ => "end",
                    };
                    let mark = format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
                    if changed { change("ins", &mark) } else { mark }
                });
                marks.collect::<String>()
            };
            let written: Vec<_> = lines.iter().map(xml).collect();
            let mut kept: HashMap<u32, String> = (0..count)
                .filter(|&at| held[at])
                .map(|at| (at as u32, String::new()))
                .collect();
            let beside = |from: u32, to: u32| {
                !gaps
                    .iter()
                    .any(|&at| (from as usize..to as usize).contains(&at))
            };
            let line = |ordinal: u32| written.get(ordinal as usize).map(String::as_str);
            drop_parted_fields(count as u32, line, beside, None, &mut kept);
            let now: Vec<_> = (0..count)
                .map(|at| kept.contains_key(&(at as u32)))
                .collect();
            let expected = stay(&lines, &gaps, held.clone());
            assert_eq!(now, expected, "{lines:?} {gaps:?} {held:?}");
            dropped += usize::from(now != held);
        }
        assert!(dropped > 1000, "{dropped}");
    }

    #[test]
    fn a_field_that_begins_in_a_change_and_ends_outside_it_is_not_kept_in_part() {
        for begin in ["begin", "b&#101;gin"] {
            let begin = format!(r#"<w:r><w:fldChar w:fldCharType="{begin}"/></w:r>"#);
            let lines = [
                change("ins", &begin),
                r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#.to_owned(),
            ];
            let mut kept = HashMap::from([(0, String::new())]);
            let line = |ordinal: u32| lines.get(ordinal as usize).map(String::as_str);
            drop_parted_fields(2, line, |_, _| true, None, &mut kept);
            assert!(kept.is_empty(), "{begin}");
        }
    }

    #[test]
    fn a_whole_part_takes_the_lines_named_unedited_by_their_ids() {
        let part = |lines: &[String]| {
            format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">{}</w:document>"#,
                lines.concat()
            )
        };
        let line = |id: &str, inner: &str| format!(r#"<w:p w14:paraId="{id}">{inner}</w:p>"#);
        let (held, shown) = (change("ins", &format!("{RUN}{FIELD}")), change("ins", RUN));
        let bold = shown.replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
        let source = part(&[
            line("0000000a", &held),
            line("0000000B", &held),
            line("0000000C", &held),
            line("0000000D", &held),
        ]);
        let xml = part(&[
            line("0000000A", &shown),
            line("0000000B", &bold),
            line("0000000C", &shown),
            line("0000000C", &shown),
        ]);
        let named = |ids: &[(u32, &str)]| -> Vec<(u32, String)> {
            ids.iter().map(|(at, id)| (*at, (*id).to_owned())).collect()
        };
        let kept = xml.replacen(&line("0000000A", &shown), &line("0000000A", &held), 1);
        for (unedited, whole) in [
            (
                named(&[(0, "0000000A"), (2, "0000000C"), (3, "0000000D")]),
                &kept,
            ),
            (named(&[]), &xml),
            (named(&[(7, "0000000A")]), &xml),
        ] {
            let part = S13TouchedPart {
                unedited,
                ..S13TouchedPart::default()
            };
            assert_eq!(&keep_unedited(&source, &part, xml.clone()), whole);
        }
    }

    #[test]
    fn a_line_without_an_id_goes_by_its_name_where_it_reads_as_its_source() {
        let part = |lines: &[&str]| {
            let lines = lines.iter().map(|inner| format!("<w:p>{inner}</w:p>"));
            let lines: String = lines.collect();
            format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{lines}</w:document>"#
            )
        };
        let words = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
        let (own, other) = (words("first"), words("other"));
        let held = format!("{own}{}", change("ins", FIELD));
        let (source, xml) = (part(&[&held, &other]), part(&[&own, &other]));
        let stayed = S13StayedUnits {
            width: 5,
            runs: vec![S13StayedRun {
                from: 0,
                to: 5,
                at: 0,
                width: 5,
                paragraph: S13WrittenParagraph::Source(0),
            }],
            ..S13StayedUnits::default()
        };
        let edited = S13EditedLines {
            stayed: vec![stayed],
            edited: vec![(0, "#a".to_owned())],
            made: Vec::new(),
        };
        for (names, whole) in [
            (&["#a", "#b"][..], &source),
            (&["#b", "#a"], &xml),
            (&["#a"], &xml),
            (&["#a", "#b", "#c"], &xml),
        ] {
            let names = names.iter().map(|name| Some((*name).to_owned())).collect();
            let names = vec![(None, names)];
            let unedited = S13TouchedPart {
                unedited: vec![(0, "#a".to_owned())],
                names: names.clone(),
                ..S13TouchedPart::default()
            };
            let edited = S13TouchedPart {
                lines: Some(edited.clone()),
                names,
                ..S13TouchedPart::default()
            };
            for part in [unedited, edited] {
                assert_eq!(&keep_unedited(&source, &part, xml.clone()), whole);
            }
        }
    }

    #[test]
    fn a_mark_of_a_passage_between_joined_lines_counts_for_all_of_them() {
        let names = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let line = format!("<w:p>{RUN}</w:p>");
        let source = |mark: usize, count: usize| {
            let mut lines = vec![line.as_str(); count];
            lines.insert(mark, "<w:permEnd w:id=\"5\"/>");
            let lines = lines.concat();
            format!("<w:document {names}><w:body>{lines}</w:body></w:document>")
        };
        // The line that is left takes the first and the last; of those between nothing is left.
        let joined = |count: usize, joined: bool| -> Vec<S13StayedUnits> {
            let line = |at: usize| S13StayedUnits {
                ordinal: at as u32,
                runs: vec![S13StayedRun {
                    from: 0,
                    to: 1,
                    at: at as u32,
                    width: 2,
                    paragraph: S13WrittenParagraph::Source(if joined { 0 } else { at as u32 }),
                }],
                joined_ahead: joined && at > 0,
                joined_behind: joined && at + 1 < count,
                ..S13StayedUnits::default()
            };
            let mut lines: Vec<_> = (0..count).map(line).collect();
            let between = lines.iter_mut().skip(1).take(count.saturating_sub(2));
            between.for_each(|line| line.runs.clear());
            lines
        };
        for count in 2..=5 {
            for mark in 0..=count {
                let source = source(mark, count);
                let occurrences = paragraph_occurrences(&source).unwrap();
                let beside = |lines: &[S13StayedUnits]| {
                    let found = beside_passages(&source, &occurrences, lines);
                    found.contains(&S13WrittenParagraph::Source(0))
                };
                let between = (1..count).contains(&mark);
                assert_eq!(beside(&joined(count, true)), between, "{mark} of {count}");
                assert!(!beside(&joined(count, false)), "{mark} of {count}");
            }
        }
    }

    #[test]
    fn a_line_nobody_edited_takes_no_part_of_its_source() {
        let names = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
        let part = |inner: &str| {
            format!(
                "<w:document {names}>{}</w:document>",
                paragraph("0000000A", inner)
            )
        };
        let half = r#"<w:bookmarkStart w:id="8" w:name="half"/>"#;
        let source = part(&format!(
            "{RUN}{}{}",
            change("ins", FIELD),
            change("ins", half)
        ));
        let xml = part(RUN);
        let line = |unedited| S13TouchedPart {
            unedited,
            lines: Some(S13EditedLines {
                stayed: vec![S13StayedUnits {
                    width: 5,
                    runs: vec![S13StayedRun {
                        from: 0,
                        to: 5,
                        at: 0,
                        width: 5,
                        paragraph: S13WrittenParagraph::Source(0),
                    }],
                    ..S13StayedUnits::default()
                }],
                edited: vec![(0, "0000000A".to_owned())],
                made: Vec::new(),
            }),
            ..S13TouchedPart::default()
        };
        let field = part(&format!("{RUN}{}", change("ins", FIELD)));
        assert_eq!(
            keep_unedited(&source, &line(Vec::new()), xml.clone()),
            field
        );
        let named = line(vec![(0, "0000000A".to_owned())]);
        assert_eq!(keep_unedited(&source, &named, xml.clone()), xml);
    }

    #[test]
    fn a_field_that_begins_in_a_link_with_a_change_is_not_kept_in_part() {
        let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
        let insertion = change("ins", RUN);
        let lines = [
            format!(r#"<w:hyperlink w:anchor="a">{insertion}{begin}</w:hyperlink>"#),
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#.to_owned(),
        ];
        let mut kept = HashMap::from([(0, String::new())]);
        let line = |ordinal: u32| lines.get(ordinal as usize).map(String::as_str);
        drop_parted_fields(2, line, |_, _| true, None, &mut kept);
        assert!(kept.is_empty());
    }

    #[test]
    fn a_mark_the_save_moved_here_or_wrote_elsewhere_keeps_the_written_paragraph() {
        let field = change("ins", FIELD);
        let start = r#"<w:permStart w:id="7"/>"#;
        let end = r#"<w:permEnd w:id="7"/>"#;
        let named = r#"<w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/>"#;
        let comment = r#"<w:r><w:commentReference w:id="3"/></w:r>"#;
        let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
        let move_start = r#"<w:moveFromRangeStart w:id="9" w:name="m"/>"#;
        let half = r#"<w:bookmarkStart w:id="5" w:name="b"/>"#;
        for (source, written) in [
            (format!("{start}{RUN}{field}"), format!("{start}{RUN}{end}")),
            (format!("{RUN}{field}"), format!("{named}{RUN}")),
            (format!("{named}{RUN}{field}"), RUN.to_owned()),
            (format!(r#"{move_start}{RUN}{field}"#), RUN.to_owned()),
            (
                format!("{move_start}{RUN}{field}"),
                format!("{}{RUN}", move_start.replace("\"9\"", "\"8\"")),
            ),
            (
                format!("{RUN}{}", change("ins", &format!("{half}{FIELD}"))),
                RUN.to_owned(),
            ),
            (
                format!("{RUN}{}", change("ins", &format!("{FIELD}{page}"))),
                RUN.to_owned(),
            ),
            (
                format!(
                    "{RUN}{}",
                    change(
                        "ins",
                        &format!("{FIELD}{}", page.replace("page", "p&#97;ge"))
                    )
                ),
                RUN.to_owned(),
            ),
            (
                format!("{RUN}{}", change("ins", &format!("{FIELD}{comment}"))),
                RUN.to_owned(),
            ),
        ] {
            assert_eq!(held(&source, &written), None, "{source}");
        }
        for (source, written) in [
            (format!("{named}{RUN}{field}"), format!("{RUN}{named}")),
            (
                format!("{RUN}{}", change("ins", &format!("{named}{FIELD}"))),
                RUN.to_owned(),
            ),
        ] {
            assert_eq!(held(&source, &written), Some(paragraph("2", &source)));
        }
    }

    #[test]
    fn a_part_is_saved_only_with_fields_no_worse_than_before() {
        let part = |marks: &str| {
            let marks = marks.chars().map(|mark| match mark {
                '{' => r#"<w:fldChar w:fldCharType="begin"/>"#,
                '|' => "<w:fldChar w:dirty='1' w:fldCharType = 'separate' />",
                '}' => r#"<w:fldChar w:fldCharType="end"></w:fldChar>"#,
                _ => RUN,
            });
            marks.collect::<String>()
        };
        for (marks, faults) in [
            ("", (0, 0)),
            ("x{x|x}x{}", (0, 0)),
            ("{x{x|x}|x{|}}", (0, 0)),
            ("}x{", (1, 1)),
            ("{}|", (1, 0)),
            ("{|x|}", (1, 0)),
            ("{|", (0, 1)),
        ] {
            assert_eq!(field_faults(&part(marks)), faults, "{marks}");
        }
        for (saved, written, source, stands) in [
            ("{|}", "", "{|}", true),
            ("{|}}", "{|}", "{|}", false),
            ("{|}}", "{|}}", "{|}", true),
            ("{|", "", "{|", true),
            ("}{|", "", "{|}", false),
        ] {
            let [saved, written, source] = [saved, written, source].map(part);
            assert_eq!(fields_stand(&saved, &written, &source), stands, "{saved}");
        }
    }

    #[test]
    fn a_long_paragraph_is_compared_to_its_end() {
        let text = |value: &str| format!("<w:r><w:t>{value}</w:t></w:r>");
        let long = text(&"a tale of the same few letters, told again ".repeat(400));
        let held_line = change("ins", &format!("{long}{FIELD}{long}"));
        let shown = change("ins", &format!("{long}{long}"));
        assert_eq!(held(&held_line, &shown), Some(paragraph("2", &held_line)));
        let other = shown.replacen("tale", "tail", 1);
        assert_eq!(held(&held_line, &other), None);
    }

    #[test]
    fn the_names_around_a_long_text_are_held_once() {
        let author = "A".repeat(65_536);
        let text = format!("<w:r><w:t>{}</w:t></w:r>", "x".repeat(65_536));
        let line = change("ins", &format!("{text}{FIELD}{text}")).replace("Ada", &author);
        let xml = paragraph("1", &line);
        let mut changes = Changes::default();
        let content = Content::read(&xml, &tags(&xml).unwrap(), &[], &mut changes).unwrap();
        assert_eq!(content.pieces.len(), 2 * 65_536 + 2);
        assert_eq!((changes.names.len(), changes.around.len()), (1, 2));
    }

    #[test]
    fn a_change_is_seen_with_any_space_behind_its_name() {
        for (xml, holds) in [
            ("<w:p><w:ins\n w:id=\"1\"/></w:p>", true),
            ("<w:p><w:del w:id=\"1\"/></w:p>", true),
            ("<w:p><w:insideH/><w:delText>x</w:delText></w:p>", false),
            ("<w:hyperlink><w:r><w:ruby/></w:r></w:hyperlink>", true),
            (
                "<w:hyperlink><w:r/></w:hyperlink><w:r><w:ruby/></w:r>",
                false,
            ),
            (
                "<w:hyperlink><mc:AlternateContent><w:drawing/></w:hyperlink>",
                false,
            ),
            ("<w:fldSimple><m:oMath/></w:fldSimple>", true),
            (
                "<w:hyperlink><w:r/></w:hyperlink ><w:r><w:ruby/></w:r>",
                false,
            ),
            ("<w:fldSimple><w:r/></w:fldSimple><m:oMath/>", false),
            ("<w:fldSimple/><m:oMath/><w:fldSimple></w:fldSimple>", false),
        ] {
            assert_eq!(holds_unwritten(xml), holds, "{xml}");
        }
        assert!(!holds_change("<w:fldSimple><m:oMath/></w:fldSimple>"));
        for held in [
            "<w:hyperlink><w:r><w:ruby/></w:r></w:hyperlink>",
            "<w:fldSimple><m:oMath/></w:fldSimple>",
        ] {
            let beside = format!("{held}<w:permStart w:id=\"5\"/>");
            assert!(
                holds_unwritten(held) && may_hold_unwritten(&beside),
                "{held}"
            );
            assert!(!holds_unwritten(&beside) && !leaves_out(&beside, false, true));
        }
        for (held, more) in [("<w:ins w:id=\"1\"/>", true), ("<w:instrText/>", false)] {
            let field = format!("<w:fldSimple>{held}</w:fldSimple>");
            assert_eq!(field_holds_more(&field), more, "{held}");
        }
    }

    #[test]
    fn a_paragraph_with_names_or_values_of_its_own_stays_as_written() {
        let source = change("ins", &format!("{RUN}{FIELD}"));
        for source in [
            source.replace("Ada", "A & B"),
            source.replace(
                "<w:instrText>",
                "<w:instrText xmlns:x=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
            ),
        ] {
            let written = change("ins", RUN).replace("Ada", "A &amp; B");
            assert_eq!(held(&source, &written), None);
            assert_eq!(held(&source, &change("ins", RUN)), None);
        }
        let picture = r#"<w:r><w:drawing><a:graphic xmlns:a="a"/></w:drawing></w:r>"#;
        let source = format!("{picture}{source}");
        let written = format!("{picture}{}", change("ins", RUN));
        assert_eq!(held(&source, &written), Some(paragraph("2", &source)));
    }

    #[test]
    fn a_paragraph_written_otherwise_stays_as_written() {
        let source = change("ins", &format!("{RUN}{FIELD}"));
        let written = change("ins", RUN);
        let listed = |id: &str, inner: &str| {
            format!(r#"<w:pPr><w:numPr><w:numId w:val="{id}"/></w:numPr></w:pPr>{inner}"#)
        };
        let comment = r#"<w:r><w:commentReference w:id="3"/></w:r>"#;
        for (source, written) in [
            (RUN.to_owned(), RUN.to_owned()),
            (written.clone(), written.clone()),
            (source.clone(), RUN.to_owned()),
            (source.clone(), format!("{written}{RUN}")),
            (source.clone(), written.replace("Ada", "Ben")),
            (format!("{source}{RUN}"), written.clone()),
            (listed("1", &source), listed("2", &written)),
            (format!("{source}{comment}"), written.clone()),
        ] {
            assert_eq!(held(&source, &written), None, "{source} {written}");
        }
    }
}
