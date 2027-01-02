//! What the model leaves out of a paragraph somebody edited, put back between the characters it
//! stood between: the shared document says which of them are left, and in which paragraph.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;

use crate::paragraph_identity::{ParagraphOccurrence, Tag, attribute, tags, unescaped};
use crate::serializer::paragraph_ids::{S13StayedRun, S13StayedUnits, S13WrittenParagraph};
use crate::serializer::splice::paragraph_span;

use super::{CHANGES, DRAWN, holds_change, holds_lone_mark, holds_passage};

const WORD: [&str; 2] = [
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
];
const INSERTIONS: [&str; 2] = ["w:ins", "w:moveTo"];

struct Element<'t, 'a> {
    tag: &'t Tag<'a>,
    span: Range<usize>,
    parent: usize,
}

pub(in crate::serializer) struct Paragraph<'t, 'a> {
    xml: &'a str,
    elements: Vec<Element<'t, 'a>>,
    /// The markers of passages only some may edit.
    permissions: Vec<usize>,
}

/// One character or object of a line.
pub(in crate::serializer) struct Piece {
    pub(in crate::serializer) span: Range<usize>,
    /// The element that holds it: a `w:t`, or the object itself.
    element: usize,
    /// The run it stands in, for all but an object beside the runs.
    pub(in crate::serializer) run: Option<usize>,
    /// How many units of the shared document it is; none for a page break, which stands elsewhere.
    pub(in crate::serializer) width: u32,
}

/// A paragraph with the characters and objects the model reads of it.
pub(in crate::serializer) struct Line<'t, 'a> {
    paragraph: Paragraph<'t, 'a>,
    pub(in crate::serializer) pieces: Vec<Piece>,
    /// The first unit of each piece.
    pub(in crate::serializer) starts: Vec<u32>,
    pub(in crate::serializer) width: u32,
}

/// A child of a simple field.
struct Part {
    span: Range<usize>,
    run: bool,
    /// The text and the objects the model reads of a run.
    shown: Option<String>,
}

/// A part of a paragraph the model leaves out.
struct Gone {
    span: Range<usize>,
    /// How many fields that began ahead of it end in it, and how many go on behind it. One it holds
    /// only a separator or code of does both.
    closes: usize,
    opens: usize,
    /// Whether each field that goes on behind it has its separator, as far as this part says.
    shows: bool,
}

#[derive(Default)]
struct Edits {
    put: BTreeMap<usize, String>,
    /// Where a text that is cut in two begins to keep its spaces.
    spaced: BTreeSet<usize>,
    /// Where what a field holds ends, by where the source's goes in its place.
    fields: BTreeMap<usize, usize>,
}

/// Whether a document one person has open leaves out something of the paragraph `xml` that can go
/// back into it; see [`Paragraph::left_out`].
pub(super) fn leaves_out(xml: &str) -> bool {
    let left_out = |tags: &[Tag<'_>]| Paragraph::new(xml, tags)?.left_out(true, true, false);
    let gone = tags(xml).and_then(|tags| left_out(&tags));
    gone.is_some_and(|gone| !together(&gone, true, true).is_empty())
}

/// The written paragraphs that take what the model leaves out of `edited`, each a source paragraph
/// with what the shared document says of its units. A field that stands in several parts comes back
/// as it stood or not at all, and one that goes on in another line only where `barred` is given and
/// does not name the line, each line with its own parts; the ordinals say whose all came back,
/// wherever they stand now. In the paragraphs that hold something of a line with `passages`, or a
/// mark of one, only what stands in changes comes back, and nothing in a document one person has
/// open.
pub(super) fn restored<'x>(
    edited: &[(&str, &S13StayedUnits)],
    passages: &HashSet<S13WrittenParagraph>,
    written: impl Fn(S13WrittenParagraph) -> Option<&'x str>,
    bound: impl Fn(&str) -> bool,
    barred: Option<&HashSet<u32>>,
) -> (HashMap<S13WrittenParagraph, String>, HashSet<u32>) {
    let mut texts: HashMap<S13WrittenParagraph, String> = HashMap::new();
    for (_, stayed) in edited {
        for at in stayed.paragraphs() {
            if let Some(xml) = written(at) {
                texts.entry(at).or_insert_with(|| opened(xml));
            }
        }
    }
    let parsed: HashMap<_, _> = texts
        .iter()
        .filter_map(|(at, xml)| Some((*at, (xml.as_str(), tags(xml)?))))
        .collect();
    let lines: HashMap<_, _> = parsed
        .iter()
        .filter_map(|(at, (xml, tags))| Some((*at, Line::new(xml, tags, &[])?)))
        .collect();
    let mut edits: HashMap<S13WrittenParagraph, Edits> = HashMap::new();
    let mut again = HashMap::new();
    // In the order of the source: two lines that were joined meet at one place.
    let mut edited: Vec<_> = edited.to_vec();
    edited.sort_by_key(|(_, stayed)| stayed.ordinal);
    let one_person = crate::xml::reads_fields_in_changes();
    let marked = |at: S13WrittenParagraph| {
        passages.contains(&at) || texts.get(&at).is_some_and(|xml| holds_passage(xml))
    };
    for (source, stayed) in edited {
        let passage = holds_passage(source) || stayed.paragraphs().any(marked);
        if !(passage && one_person) {
            let parted = barred.is_some_and(|barred| !barred.contains(&stayed.ordinal));
            let mut put = |parted| {
                let what = [passage, parted, barred.is_some()];
                put_back(source, stayed, what, &lines, &bound, &mut edits)
            };
            // A line whose parts cannot go back with a mark at its edge takes the others.
            if parted && put(true).is_some() {
                again.insert(stayed.ordinal, stayed);
            } else {
                put(false);
            }
        }
    }
    let back = edits
        .into_iter()
        .map(|(at, edits)| (at, edits.apply(&texts[&at])));
    let (back, lost): (HashMap<_, _>, HashMap<_, _>) = back.partition(|(_, line)| nests(line));
    again.retain(|_, stayed| !stayed.paragraphs().any(|at| lost.contains_key(&at)));
    (back, again.into_keys().collect())
}

/// What the model wrote of the line `source`, which nobody edited, with what it leaves out of it
/// but for the parts of fields that go on in another line.
pub(super) fn without_fields(
    source: &str,
    written: &str,
    ordinal: u32,
    bound: impl Fn(&str) -> bool,
) -> Option<String> {
    let paragraph = S13WrittenParagraph::Source(ordinal);
    let text = opened(written);
    let width = Line::new(&text, &tags(&text)?, &[])?.width;
    let all = S13StayedRun {
        from: 0,
        to: width,
        at: 0,
        width,
        paragraph,
    };
    let stayed = S13StayedUnits {
        ordinal,
        width,
        runs: vec![all],
        ..Default::default()
    };
    let lines = [(source, &stayed)];
    let barred = HashSet::from([ordinal]);
    let written = |_| Some(written);
    let (mut back, _) = restored(&lines, &HashSet::new(), written, bound, Some(&barred));
    back.remove(&paragraph)
}

/// The one change the mark of a paragraph stands in, where the paragraph holds more of it.
#[doc(hidden)]
#[derive(Debug, PartialEq, Eq)]
pub struct MarkChange {
    pub deletion: bool,
    /// Its number, author and time.
    pub stamp: (String, String, String),
    /// The other numbers what else of it the paragraph holds has. Word cuts one change into
    /// several with a number each, so its kind, author and time tell them.
    pub numbers: Vec<i64>,
}

/// The change of the mark of the paragraph at `occurrence` of `part`; `None` where the mark stands
/// in none, in several, in a move or in one without a time, and where nothing else is of it.
#[doc(hidden)]
pub fn change_of_mark(part: &str, occurrence: &ParagraphOccurrence) -> Option<MarkChange> {
    let xml = &part[paragraph_span(part, occurrence)?];
    let tags = tags(xml)?;
    let paragraph = Paragraph::new(xml, &tags)?;
    let mark = paragraph.mark_change()?;
    let deletion = paragraph.name(mark) == "w:del";
    (deletion || paragraph.name(mark) == "w:ins").then_some(())?;
    let value = |name: &str| paragraph.value(mark, name).unwrap_or_default();
    let own = number(xml, paragraph.elements[mark].tag)?;
    let mut numbers = (1..paragraph.elements.len())
        .filter(|&at| at != mark && paragraph.same_host(mark, &paragraph, at))
        .map(|at| number(xml, paragraph.elements[at].tag))
        .collect::<Option<Vec<_>>>()
        .filter(|numbers| !numbers.is_empty())?;
    numbers.retain(|number| *number != own);
    Some(MarkChange {
        deletion,
        stamp: (value("w:id"), value("w:author"), value("w:date")),
        numbers,
    })
}

/// The number of each change in `part`, as often as it stands there; `None` where one cannot be
/// read for certain, as where the names of Word have another prefix than `w:`.
#[doc(hidden)]
pub fn change_numbers(part: &str) -> Option<Vec<i64>> {
    if !part.contains("wordprocessingml") {
        return Some(Vec::new());
    }
    let tags = tags(part)?;
    let renamed = |(name, uri): &(&str, Range<usize>)| {
        name.strip_prefix("xmlns")
            .is_some_and(|prefix| prefix != ":w")
            && unescaped(part, uri.clone()).is_none_or(|uri| WORD.contains(&uri.trim()))
    };
    if tags.iter().flat_map(|tag| &tag.attributes).any(renamed) {
        return None;
    }
    let changes = tags.iter().filter(|tag| !tag.end && is_change(tag));
    changes.map(|tag| number(part, tag)).collect()
}

/// Whether `tag` begins a change somebody decides: whatever has an author, but a comment, which has
/// numbers of its own.
fn is_change(tag: &Tag<'_>) -> bool {
    CHANGES.contains(&tag.name) || tag.name != "w:comment" && attribute(tag, "w:author").is_some()
}

fn number(xml: &str, tag: &Tag<'_>) -> Option<i64> {
    unescaped(xml, attribute(tag, "w:id")?)?.trim().parse().ok()
}

/// Whether each element of `xml` ends under its own name, inside the one around it.
fn nests(xml: &str) -> bool {
    let mut open = Vec::new();
    let ends = |tag: &Tag<'_>| match (tag.end, tag.empty) {
        (true, _) => open.pop().as_deref() == Some(tag.name),
        (false, empty) => {
            if !empty {
                open.push(tag.name.to_owned());
            }
            true
        }
    };
    tags(xml).is_some_and(|tags| tags.iter().all(ends)) && open.is_empty()
}

/// `xml` with an end tag, when it is one tag.
fn opened(xml: &str) -> String {
    match xml.strip_suffix("/>") {
        Some(open) if !open.contains('>') => format!("{}></w:p>", open.trim_end()),
        _ => xml.to_owned(),
    }
}

impl Edits {
    fn apply(mut self, xml: &str) -> String {
        for at in self.spaced {
            self.put.insert(at, r#" xml:space="preserve""#.to_owned());
        }
        let mut output = String::with_capacity(xml.len() + 1024);
        let mut cursor = 0;
        for (at, put) in self.put {
            output.push_str(&xml[cursor..at]);
            output.push_str(&put);
            cursor = self.fields.get(&at).copied().unwrap_or(at);
        }
        output.push_str(&xml[cursor..]);
        output
    }
}

/// Adds what `source` holds and the model leaves out to the edits of `lines`, beside a `passage`
/// only what stands in changes. Nothing is added where the characters of a line are not the ones
/// the shared document counts, nor what is not `bound`. A line takes all its parts of fields that
/// go on in another one, or nothing.
fn put_back(
    source: &str,
    stayed: &S13StayedUnits,
    [passage, parted, alone]: [bool; 3],
    lines: &HashMap<S13WrittenParagraph, Line<'_, '_>>,
    bound: &impl Fn(&str) -> bool,
    edits: &mut HashMap<S13WrittenParagraph, Edits>,
) -> Option<()> {
    let source_tags = tags(source)?;
    let fields = crate::xml::reads_fields_in_changes() && holds_change(source);
    let left_out =
        Paragraph::new(source, &source_tags)?.left_out(fields, stayed.alone(), passage)?;
    let spans: Vec<_> = left_out.iter().map(|gone| gone.span.clone()).collect();
    let line = Line::new(source, &source_tags, &spans)?;
    let counted = |run: &S13StayedRun| {
        let written = lines.get(&run.paragraph);
        written.is_some_and(|written| written.width == run.width && line.reads_as(written, run))
    };
    if line.width != stayed.width || !stayed.runs.iter().all(counted) {
        return None;
    }
    let lines = Lines {
        source: &line,
        left_out: &left_out,
        stayed,
        written: lines,
        alone: fields,
        bound,
    };
    let mut placed = Vec::new();
    for parts in together(&left_out, parted, alone) {
        let of_mark = |gone: &Gone| line.paragraph.in_change_of_mark(gone);
        let went = stayed.went && parts.iter().all(of_mark);
        let xml: String = (parts.iter())
            .map(|gone| &source[gone.span.clone()])
            .collect();
        let goes = !went && !holds_lone_mark(&xml) && bound(&xml);
        match goes.then(|| lines.together(parts)).flatten() {
            Some(parts) => placed.extend(parts),
            None if goes_on(parts) != (false, false) => return None,
            None => {}
        }
    }
    // Characters keep their order, and so does what stood between them.
    let mut last: HashMap<S13WrittenParagraph, usize> = HashMap::new();
    let ordered = placed.iter().all(|(at, put): &(_, Put)| {
        let last = last.entry(*at).or_insert_with(|| {
            let put = edits.get(at).and_then(|edits| edits.put.last_key_value());
            put.map_or(0, |(&at, _)| at)
        });
        std::mem::replace(last, put.at) <= put.at
    });
    if !ordered {
        return None;
    }
    for (at, put) in placed {
        let edits = edits.entry(at).or_default();
        edits.put.entry(put.at).or_default().push_str(&put.xml);
        edits.spaced.extend(put.space);
    }
    for (at, written, held) in lines.fields().filter(|_| !passage) {
        if !holds_lone_mark(&held) && bound(&held) {
            let edits = edits.entry(at).or_default();
            edits.put.insert(written.start, held);
            edits.fields.insert(written.start, written.end);
        }
    }
    Some(())
}

/// The parts that go back together, those of one field or one by itself; those of a field that
/// another line begins or ends only where `parted` says so, and without them, `alone`, what it
/// shows.
fn together(left_out: &[Gone], parted: bool, alone: bool) -> Vec<&[Gone]> {
    let mut found = Vec::new();
    let (mut from, mut open, mut whole) = (0, 0, true);
    for (at, gone) in left_out.iter().enumerate() {
        whole &= gone.closes <= open;
        open = open.saturating_sub(gone.closes) + gone.opens;
        if open == 0 {
            if whole || parted {
                found.push(&left_out[from..=at]);
            }
            (from, whole) = (at + 1, true);
        }
    }
    if open > 0 {
        // The parts of each field that goes on behind it; what they show behind them goes by itself.
        let rest = &left_out[from..];
        let mut depth = 0_usize;
        let around = rest.iter().map(|gone| {
            let around = depth.saturating_sub(gone.closes);
            depth = around + gone.opens;
            around
        });
        let around: Vec<usize> = around.collect();
        // A part is of one when nothing behind it ends what it leaves open.
        let left = |at: usize| around[at] + rest[at].closes.min(rest[at].opens);
        // Where a part of one is at an end: behind itself, or behind the end of another field that
        // it begins, too.
        let (mut least, mut of_one) = (usize::MAX, vec![None; rest.len()]);
        for (at, gone) in rest.iter().enumerate().rev() {
            if gone.opens > 0 && around[at] < least {
                let goes_on = least.min(around[at] + gone.opens);
                let ended = (at + 1..rest.len()).find(|&later| left(later) <= goes_on);
                let begun = ended.filter(|_| goes_on < around[at] + gone.opens);
                of_one[at] = Some(begun.unwrap_or(at) + 1);
            }
            least = least.min(left(at));
        }
        let (mut next, mut outer) = (0, Vec::<Range<usize>>::new());
        for (at, gone) in rest.iter().enumerate() {
            let Some(end) = of_one[at] else {
                continue;
            };
            match outer.last_mut().filter(|_| gone.opens <= gone.closes) {
                Some(parts) => parts.end = end,
                None => outer.push(at..end),
            }
        }
        // What stands in the code of one is shown to nobody.
        let mut shown = alone;
        for parts in outer {
            if shown {
                found.extend(together(&rest[next..parts.start], false, true));
            }
            next = parts.end;
            let parts = &rest[parts];
            if parted {
                found.push(parts);
            } else if shown && parts[0].shows {
                found.extend(together(&parts[1..], false, true));
            }
            let last = parts.last().filter(|gone| gone.opens > 0);
            shown &= last.map_or(parts[0].shows, |gone| gone.shows);
        }
        if shown {
            found.extend(together(&rest[next..], false, true));
        }
    }
    found
}

/// Whether `parts` hold the end of a field that began ahead of them, and whether one they begin goes
/// on behind them.
fn goes_on(parts: &[Gone]) -> (bool, bool) {
    let (mut open, mut ends) = (0, false);
    for gone in parts {
        ends |= gone.closes > open;
        open = open.saturating_sub(gone.closes) + gone.opens;
    }
    (ends, open > 0)
}

/// A piece of a written line.
#[derive(Clone, Copy)]
struct Live {
    at: S13WrittenParagraph,
    piece: usize,
}

struct Lines<'l, 't, 'a> {
    source: &'l Line<'t, 'a>,
    /// What the model leaves out of the source.
    left_out: &'l [Gone],
    stayed: &'l S13StayedUnits,
    written: &'l HashMap<S13WrittenParagraph, Line<'t, 'a>>,
    /// Whether one person has the document open.
    alone: bool,
    /// Whether the written part declares the prefixes of an XML.
    bound: &'l dyn Fn(&str) -> bool,
}

/// What is left of a field the model leaves parts of out.
struct Field {
    /// The letters it showed that are left, by their pieces in the source.
    letters: Vec<(usize, Live)>,
    /// How the changes around its parts were decided, if they were.
    fate: Option<Fate>,
}

impl Field {
    /// What is left of its part `xml`.
    fn left<'x>(&self, xml: &'x str) -> Option<Cow<'x, str>> {
        match self.fate {
            Some(fate) => decided(xml, fate).map(Cow::Owned),
            None => Some(Cow::Borrowed(xml)),
        }
    }
}

/// What becomes of something nobody was shown, once the changes that tell it are decided.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Fate {
    /// What was struck goes, what was inserted is text.
    Accepted,
    /// What was struck is text again, what was inserted stays an insertion.
    Rejected,
    /// Nobody can tell: what was struck goes, what was inserted stays an insertion.
    Unknown,
}

impl<'a> Lines<'_, '_, 'a> {
    /// Where the source's piece at `index` stands now.
    fn live(&self, index: usize) -> Option<Live> {
        let unit = self.source.starts[index];
        let runs = &self.stayed.runs;
        let run = runs.iter().find(|run| (run.from..run.to).contains(&unit))?;
        let piece = self.written[&run.paragraph].piece_at(run.at + unit - run.from)?;
        Some(Live {
            at: run.paragraph,
            piece,
        })
    }

    /// What each simple field of the line holds, for those of which the model wrote the runs alone,
    /// and where: those runs as they are written, with the rest around them. One that shows
    /// something else now is not among them, nor one somebody deleted or brought back: text has
    /// another name in a deletion.
    fn fields(&self) -> impl Iterator<Item = (S13WrittenParagraph, Range<usize>, String)> {
        let source = &self.source.paragraph;
        let pieces = self.source.pieces.iter().enumerate();
        pieces.filter_map(|(index, piece)| {
            let (_, held) = source.field(piece.element)?;
            let live = self.live(index)?;
            let line = &self.written[&live.at];
            let now = line.pieces[live.piece].element;
            (source.goes(piece.element) == line.paragraph.goes(now)).then_some(())?;
            let (at, runs) = line.paragraph.field(now)?;
            let shown = |parts: &[Part]| -> Vec<String> {
                let shown = parts.iter().filter_map(|part| part.shown.clone());
                shown.collect()
            };
            let (was, now) = (shown(&held), shown(&runs));
            let more = was.len() < held.len() && runs.iter().all(|part| part.run);
            (more && was.concat() == now.concat()).then_some(())?;
            let same = was == now;
            let mut runs = runs.iter().filter(|part| part.shown.is_some() && same);
            let mut inner = String::new();
            for part in &held {
                let written = part.shown.as_ref().and_then(|_| runs.next());
                inner.push_str(match written {
                    Some(run) => &line.paragraph.xml[run.span.clone()],
                    None => &source.xml[part.span.clone()],
                });
            }
            if self.alone && self.stayed.decided {
                inner = decided(&inner, Fate::Unknown)?;
            }
            Some((live.at, at, inner))
        })
    }

    /// What of `gone` goes back. The change that holds it, the innermost of its `hosts`, decides: its
    /// letters next to `gone` tell how, on both sides. Where none holds it nobody can tell, once all
    /// changes the line showed are decided. `None` when nothing is left.
    fn rest(&self, gone: &Range<usize>, hosts: &[(usize, bool)]) -> Option<Cow<'a, str>> {
        let source = &self.source.paragraph;
        let xml = &source.xml[gone.clone()];
        let mut holders = hosts.iter().rev();
        let holder = holders.find(|(at, _)| CHANGES.contains(&source.name(*at)));
        if !self.alone || holder.map_or(!self.stayed.decided, |(_, stands)| *stands) {
            return Some(Cow::Borrowed(xml));
        }
        let rest = match holder.map(|(holder, _)| *holder) {
            None => decided(xml, Fate::Unknown)?,
            Some(holder) => {
                // At least one of them lies in the holder, as [`Self::hosts`] found what it shows.
                let (_, left, right) = self.neighbours(gone);
                let mut beside = [left, right].into_iter().flatten();
                let known = beside.all(|at| {
                    let live = self.live(at);
                    !self.shows(holder, at)
                        || live.is_some_and(|live| self.stands(holder, live).is_none())
                });
                match (source.inserts(holder), known) {
                    (true, true) => decided(xml, Fate::Accepted)?,
                    (true, false) => {
                        let rest = decided(xml, Fate::Unknown)?;
                        format!("{}{rest}</{}>", source.open(holder), source.name(holder))
                    }
                    (false, true) => decided(xml, Fate::Rejected)?,
                    (false, false) => return None,
                }
            }
        };
        // What is left has to declare its prefixes and hold both ends of a mark, as the source does.
        (!holds_lone_mark(&rest) && (self.bound)(&rest)).then_some(Cow::Owned(rest))
    }

    /// The first or the last character of the paragraph that holds the first or the last unit
    /// left.
    fn at_edge(&self, first: bool) -> Option<Live> {
        let runs = &self.stayed.runs;
        let run = if first { runs.first() } else { runs.last() };
        let at = run?.paragraph;
        let mut pieces = self.written[&at].pieces.iter();
        let shown = |piece: &Piece| piece.width > 0;
        let piece = if first {
            pieces.position(shown)
        } else {
            pieces.rposition(shown)
        };
        Some(Live { at, piece: piece? })
    }

    /// The last character of the line, or the first one, whoever typed it. `None` where another line
    /// was joined to it there, and where it shows none.
    fn line_edge(&self, last: bool) -> Option<Live> {
        let joined = if last {
            self.stayed.joined_behind
        } else {
            self.stayed.joined_ahead
        };
        (!joined).then_some(())?;
        let bare = self.source.pieces.iter().all(|piece| piece.width == 0);
        let edge = self.at_edge(!last);
        edge.or_else(|| {
            bare.then_some(())?;
            let at = S13WrittenParagraph::Source(self.stayed.ordinal);
            let mut pieces = self.written.get(&at)?.pieces.iter();
            let shown = |piece: &Piece| piece.width > 0;
            let piece = if last {
                pieces.rposition(shown)
            } else {
                pieces.position(shown)
            };
            Some(Live { at, piece: piece? })
        })
    }

    /// The characters `gone` stood between.
    fn neighbours(&self, gone: &Range<usize>) -> (usize, Option<usize>, Option<usize>) {
        let pieces = &self.source.pieces;
        let next = pieces.partition_point(|piece| piece.span.start < gone.start);
        let left = (0..next).rev().find(|&at| pieces[at].width > 0);
        let right = (next..pieces.len()).find(|&at| pieces[at].width > 0);
        (next, left, right)
    }

    /// The changes and links around `gone`.
    fn around(&self, gone: &Range<usize>) -> Option<Vec<usize>> {
        let source = &self.source.paragraph;
        source.hosts(source.within(gone).start)
    }

    /// Whether the character `gone` stood ahead of shares more of the changes and links around it
    /// than the one it stood behind.
    fn leans_ahead(&self, gone: &Range<usize>) -> bool {
        let (_, left, right) = self.neighbours(gone);
        let around = self.around(gone).unwrap_or_default();
        let shared = |at: Option<usize>| {
            let within = |host: &&usize| at.is_some_and(|at| self.shows(**host, at));
            around.iter().filter(within).count()
        };
        shared(right) > shared(left)
    }

    /// Whether the source's piece at `index` stands, as `live`, in the links it stood in and in no
    /// change but those it stood in, of which some may be decided.
    fn keeps_place(&self, index: usize, live: Live) -> bool {
        let source = &self.source.paragraph;
        let mut was = source.around(self.source.pieces[index].anchor());
        was.retain(|&at| !CHANGES.contains(&source.name(at)) || self.stands(at, live).is_some());
        let line = &self.written[&live.at];
        let now = line.paragraph.around(line.pieces[live.piece].anchor());
        let same = |(&was, &now)| source.same_host(was, &line.paragraph, now);
        was.len() == now.len() && was.iter().zip(&now).all(same)
    }

    /// Whether the piece of the written paragraph `at` stood in the source.
    fn stood(&self, at: S13WrittenParagraph, piece: usize) -> bool {
        let unit = self.written[&at].starts[piece];
        let mut runs = self.stayed.runs.iter().filter(|run| run.paragraph == at);
        runs.any(|run| (run.at..run.at + run.to - run.from).contains(&unit))
    }

    /// Whether something is left of the characters `shown`, and none that is left tells that one of
    /// the `changes` was decided, or any other one where theirs all went. Where some stood in a
    /// change and others in none, the former say it.
    fn pending(&self, shown: Vec<usize>, changes: &[usize]) -> bool {
        let source = &self.source.paragraph;
        let around = |at: usize| {
            let around = source.around(self.source.pieces[at].anchor()).into_iter();
            around.filter(|&host| CHANGES.contains(&source.name(host)))
        };
        let (changed, plain): (Vec<usize>, Vec<usize>) =
            shown.iter().partition(|&&at| around(at).next().is_some());
        let asked = if changed.is_empty() { plain } else { changed };
        let left = asked.iter().filter_map(|&at| Some((at, self.live(at)?)));
        let left: Vec<(usize, Live)> = left.collect();
        let own = |host: &usize| {
            changes
                .iter()
                .any(|&at| source.same_host(at, source, *host))
        };
        let holds = |at: usize| around(at).any(|host| own(&host));
        let went = asked.iter().any(|&at| holds(at)) && !left.iter().any(|&(at, _)| holds(at));
        let stands = |&(at, live): &(usize, Live)| {
            let mut told = around(at).filter(|host| went || own(host));
            told.all(|host| self.stands(host, live).is_some())
        };
        asked.is_empty() || !left.is_empty() && left.iter().all(stands)
    }

    /// The places of `parts`, one by itself or all of a field: around what the field shows, or all
    /// beside one character when it shows nothing.
    fn together(&self, parts: &[Gone]) -> Option<Vec<(S13WrittenParagraph, Put)>> {
        if goes_on(parts) != (false, false) {
            return self.across(parts);
        }
        let (first, last) = (parts.first()?, parts.last()?);
        let shown = self.source.showing(&(first.span.end..last.span.start));
        if shown.is_empty() {
            let ahead = self.leans_ahead(&last.span);
            let placed = |gone: &Gone| self.placed(&gone.span, ahead, parts.len() > 1, None);
            return parts.iter().map(placed).collect();
        }
        let field = self.field(parts, &shown)?;
        let left = |gone: &Gone| field.left(&self.source.paragraph.xml[gone.span.clone()]);
        let left: Vec<Cow<str>> = parts.iter().map(left).collect::<Option<_>>()?;
        // A mark that begins in one part of it may end in another.
        let all = left.concat();
        (!holds_lone_mark(&all) && (self.bound)(&all)).then_some(())?;
        let placed = |(gone, left): (&Gone, &Cow<str>)| self.placed_part(&gone.span, left, &field);
        parts.iter().zip(&left).map(placed).collect()
    }

    /// The places of `parts` of fields that go on in another line: beside what they show in this one,
    /// or at its edge where they show nothing. `None` where all it shows here went or was decided.
    fn across(&self, parts: &[Gone]) -> Option<Vec<(S13WrittenParagraph, Put)>> {
        let source = self.source;
        let (ends, begins) = goes_on(parts);
        (ends != begins).then_some(())?;
        let pieces = &source.pieces;
        let code = parts.first()?.span.start..parts.last()?.span.start;
        let in_code = |piece: &Piece| piece.width > 0 && code.contains(&piece.span.start);
        // What it shows in its code would say nothing of what somebody typed there.
        (ends || !pieces.iter().any(in_code)).then_some(())?;
        // It shows what stands behind its beginning, or ahead of its end, other fields among it.
        let (from, to) = (parts.first()?.span.end, parts.last()?.span.start);
        let shows = |&at: &usize| {
            let start = source.pieces[at].span.start;
            source.pieces[at].width > 0 && if begins { from <= start } else { start < to }
        };
        let shown: Vec<usize> = (0..source.pieces.len()).filter(shows).collect();
        // The end of its line is all it shows there.
        let empty = begins && shown.is_empty() && self.stayed.joined_behind;
        // What somebody typed at that edge of the line stays out of the field.
        let left = |&at: &usize| Some((Some(at), self.live(at)?, ends));
        let letter = if begins {
            shown.iter().find_map(left)
        } else {
            shown.iter().rev().find_map(left)
        };
        let bare = shown.is_empty();
        let at_line = || Some((None, self.line_edge(begins)?, begins));
        let edge = if bare { at_line() } else { letter };
        // A field the line holds whole may end in one part with it: it keeps its place around what
        // it shows, all of which has to be there.
        let inner = parts.first()?.span.end..parts.last()?.span.start;
        let inside = |at: &usize| inner.contains(&source.pieces[*at].span.start);
        let whole = (shown.iter().copied().filter(inside)).all(|at| self.live(at).is_some());
        (begins || whole).then_some(())?;
        // The changes that put it in: what somebody changed in it later says nothing of it.
        let text = &source.paragraph;
        let marks = parts.iter().flat_map(|gone| {
            let within = text.within(&gone.span);
            text.around(within.start).into_iter().chain(within)
        });
        let changes: Vec<usize> = marks
            .filter(|&at| CHANGES.contains(&text.name(at)))
            .collect();
        (!empty && self.pending(shown, &changes)).then_some(())?;
        let last = parts.len() - 1;
        let placed = |(at, gone): (usize, &Gone)| {
            if begins || bare || at == last {
                self.placed(&gone.span, begins, true, edge)
            } else {
                self.placed(&gone.span, gone.opens > 0, true, None)
            }
        };
        parts.iter().enumerate().map(placed).collect()
    }

    /// What is left of a field with these `parts` that showed the pieces `shown`. `None` unless
    /// those that are left stand in one paragraph and in no new change, where the changes of its
    /// parts tell two things, and where nothing is left between two of the parts.
    fn field(&self, parts: &[Gone], shown: &[usize]) -> Option<Field> {
        let pieces = &self.source.pieces;
        let emptied = |pair: &[Gone]| {
            let was = self.source.showing(&(pair[0].span.end..pair[1].span.start));
            !was.is_empty() && was.iter().all(|&at| self.live(at).is_none())
        };
        if parts.windows(2).any(emptied) {
            return None;
        }
        let left = shown.iter().filter_map(|&at| Some((at, self.live(at)?)));
        let letters: Vec<(usize, Live)> = left.collect();
        let keeps = letters.iter().all(|&(at, live)| self.keeps_place(at, live));
        // Once a letter is gone, one typed in the field or right beside it may correct it, and an
        // update would take that back or write it twice. Else what somebody typed between two of
        // them belongs to the field, if no part of it does.
        let lost = letters.len() < shown.len();
        let stand = |pair: &[(usize, Live)]| {
            let [(from, left), (to, right)] = [pair[0], pair[1]];
            let line = &self.written[&left.at].pieces;
            let typed = || {
                let mut inner = line[left.piece + 1..right.piece].iter();
                inner.any(|piece| piece.width > 0)
            };
            let between = pieces[from].span.start..pieces[to].span.start;
            let parted = || (parts.iter()).any(|gone| between.contains(&gone.span.start));
            let apart = left.at != right.at || left.piece >= right.piece;
            !apart && !(typed() && (lost || parted()))
        };
        if !keeps || !letters.windows(2).all(stand) || lost && self.typed_beside(&letters)? {
            return None;
        }
        let fate = self.told(parts, shown)?;
        Some(Field { letters, fate })
    }

    /// Whether somebody typed right ahead of the `letters` left of a field, or right behind them.
    fn typed_beside(&self, letters: &[(usize, Live)]) -> Option<bool> {
        let (&(_, ahead), &(_, behind)) = (letters.first()?, letters.last()?);
        let pieces = &self.written[&ahead.at].pieces;
        let shows = |piece: &usize| pieces[*piece].width > 0;
        let typed = |piece: Option<usize>| piece.is_some_and(|piece| !self.stood(ahead.at, piece));
        let mut following = behind.piece + 1..pieces.len();
        Some(typed((0..ahead.piece).rev().find(shows)) || typed(following.find(shows)))
    }

    /// How the changes around the `parts` of a field were decided, one answer for all of them, and
    /// no fate while they stand. The letters of a change among those `shown` tell, or where it has
    /// none there those it showed beside the field: one that still stands there is enough. A change
    /// that showed no letter tells nothing. `None` where they tell two things, where nothing is left
    /// of what a change showed in the field, and where a deletion shows nothing any more.
    fn told(&self, parts: &[Gone], shown: &[usize]) -> Option<Option<Fate>> {
        let source = &self.source.paragraph;
        let holders: Vec<usize> = (parts.iter())
            .flat_map(|gone| {
                let within = source.within(&gone.span);
                let parent = source.elements[within.start].parent;
                let own = within.clone();
                let own = own.filter(move |&at| source.elements[at].parent == parent);
                source.around(within.start).into_iter().chain(own)
            })
            .filter(|&at| CHANGES.contains(&source.name(at)))
            .collect();
        let (mut fate, mut open) = (None, false);
        for (index, &change) in holders.iter().enumerate() {
            let one = |at: &usize| source.same_host(change, source, *at);
            if holders[..index].iter().any(one) {
                continue;
            }
            let inside = shown.iter().copied().filter(|&at| {
                let around = source.around(self.source.pieces[at].anchor());
                around.iter().any(one)
            });
            let of_it = holders[index..].iter().filter(|&at| one(at));
            let beside = of_it.flat_map(|&at| self.source.showing(&source.elements[at].span));
            let beside = beside.filter(|at| !(shown[0]..=shown[shown.len() - 1]).contains(at));
            let (inside, beside): (Vec<usize>, Vec<usize>) = (inside.collect(), beside.collect());
            let stand = |letters: &[usize]| -> Vec<bool> {
                let live = letters.iter().filter_map(|&at| self.live(at));
                live.map(|live| self.stands(change, live).is_some())
                    .collect()
            };
            let own = !inside.is_empty();
            let stand_now = stand(if own { &inside } else { &beside });
            match (stand_now.contains(&true), stand_now.contains(&false)) {
                (true, true) if own => return None,
                (true, _) => open = true,
                (false, true) => {
                    let now = if source.inserts(change) {
                        Fate::Accepted
                    } else {
                        Fate::Rejected
                    };
                    if fate.replace(now).is_some_and(|before| before != now) {
                        return None;
                    }
                }
                (false, false) if own => return None,
                (false, false) if beside.is_empty() => {}
                (false, false) if source.inserts(change) => open = true,
                (false, false) => return None,
            }
        }
        (fate.is_none() || !open).then_some(fate)
    }

    /// Where the part `gone` of a `field` goes, of which `left` is left: beside the nearest of its
    /// letters, into the changes that hold it there, or into none once they are decided. An
    /// insertion of which no letter is left goes back around it.
    fn placed_part(
        &self,
        gone: &Range<usize>,
        left: &str,
        field: &Field,
    ) -> Option<(S13WrittenParagraph, Put)> {
        let source = &self.source.paragraph;
        let pieces = &self.source.pieces;
        let stood_ahead = |(at, _): &&(usize, Live)| pieces[*at].span.start < gone.start;
        let ahead = field.letters.iter().rev().find(stood_ahead);
        let behind = ahead.is_some();
        let &(at, live) = ahead.or(field.letters.first())?;
        let (next, ..) = self.neighbours(gone);
        let around = self.around(gone)?;
        let mut hosts = self.hosts(&around, next, Some(at), false, true)?;
        let is_change = |host: &Host| CHANGES.contains(&host.name.as_str());
        let taken = |host: &Host| host.standing.is_none() && !is_change(host);
        if hosts.iter().any(taken) {
            return None;
        }
        let rest = if field.fate.is_some() {
            for host in &mut hosts {
                if is_change(host) {
                    host.standing = None;
                }
            }
            Cow::Borrowed(left)
        } else if let Some(lost) = hosts.iter().position(|host| host.standing.is_none()) {
            let all = hosts[lost..].iter().all(|host| host.standing.is_none());
            let wrap = |inner: String, &at: &usize| {
                format!("{}{inner}</{}>", source.open(at), source.name(at))
            };
            let inserts = around[lost..].iter().all(|&at| source.inserts(at));
            (all && inserts).then_some(())?;
            Cow::Owned(around[lost..].iter().rev().fold(left.to_owned(), wrap))
        } else {
            let stand: Vec<_> = around.iter().map(|&at| (at, true)).collect();
            self.rest(gone, &stand)?
        };
        let line = &self.written[&live.at];
        let cut = line.cut(live.piece, behind);
        let (cut, anchor) = match self.beside_marker(gone, live.at, cut.at) {
            Some((at, marker)) => (Cut::whole(at), marker),
            None => (cut, line.pieces[live.piece].anchor()),
        };
        let put = line.put(cut, anchor, &hosts, live.at, &rest)?;
        Some((live.at, put))
    }

    /// The paragraph `gone` goes into, where in it, and what goes in there. It goes behind the
    /// character it stood behind, or `ahead` of the one it stood ahead of, or beside the only one
    /// of the two that is left. `None` when neither is left, not even an edge that no other line
    /// was joined to, when nothing is left of what a change or link around it showed, and when one
    /// of those was decided or taken away and it is a part of a `field` that shows nothing. A mark
    /// of a field that goes on in another line goes beside the letter at the `edge` of what it
    /// shows here, behind it or not.
    fn placed(
        &self,
        gone: &Range<usize>,
        ahead: bool,
        field: bool,
        edge: Option<(Option<usize>, Live, bool)>,
    ) -> Option<(S13WrittenParagraph, Put)> {
        let source = &self.source.paragraph;
        let (next, left, right) = self.neighbours(gone);
        let own = S13WrittenParagraph::Source(self.stayed.ordinal);
        let around = self.around(gone)?;
        if edge.is_none() && left.is_none() && right.is_none() {
            // A change or link around it that holds something else too stands elsewhere now.
            if self.stayed.joined_behind || !around.is_empty() {
                return None;
            }
            let line = self.written.get(&own)?;
            let rest = self.rest(gone, &[])?;
            let end = line.paragraph.elements[0].span.end - "</w:p>".len();
            let put = match self.beside_marker(gone, own, end) {
                Some((at, marker)) => line.put(Cut::whole(at), marker, &[], own, &rest)?,
                None => Put {
                    at: end,
                    xml: rest.into_owned(),
                    space: None,
                },
            };
            return Some((own, put));
        }
        let left_live = left.and_then(|at| Some((at, self.live(at)?)));
        let right_live = right.and_then(|at| Some((at, self.live(at)?)));
        // While the change that holds it still stands on one side, it stays in there, but for a part of
        // a field: what somebody typed beside the field stays out of it.
        let mut holders = around.iter().rev().copied();
        let holder = holders.find(|at| CHANGES.contains(&source.name(*at)));
        let stands = |side: Option<(usize, Live)>| {
            side.zip(holder).is_some_and(|((at, live), holder)| {
                self.shows(holder, at) && self.stands(holder, live).is_some()
            })
        };
        let (left_live, right_live) = match (stands(left_live), stands(right_live)) {
            (false, true) if self.alone && !field => (None, right_live),
            (true, false) if self.alone && !field => (left_live, None),
            _ => (left_live, right_live),
        };
        let edge =
            edge.map(|(at, live, behind)| (at.or(if ahead { left } else { right }), live, behind));
        let (neighbour, live, behind) = match (left_live, right_live) {
            _ if edge.is_some() => edge?,
            (Some(_), Some((right, live))) if ahead => (Some(right), live, false),
            (Some((left, live)), _) => (Some(left), live, true),
            (None, Some((right, live))) => (Some(right), live, false),
            _ if left.is_none() && !self.stayed.joined_ahead => (None, self.at_edge(true)?, false),
            _ if right.is_none() && !self.stayed.joined_behind => {
                (None, self.at_edge(false)?, true)
            }
            _ => return None,
        };
        let equation = source.xml[gone.clone()].starts_with("<m:oMath");
        let mut hosts = self.hosts(&around, next, neighbour, equation, false)?;
        if field && hosts.iter().any(|host| host.standing.is_none()) {
            return None;
        }
        let stand = hosts.iter().map(|host| host.standing.is_some());
        let stand: Vec<_> = around.iter().copied().zip(stand).collect();
        let rest = self.rest(gone, &stand)?;
        let line = &self.written[&live.at];
        let cut = line.cut(live.piece, behind);
        let beside = self.beside_marker(gone, live.at, cut.at);
        if equation && beside.is_none() {
            let here = |host: &Host| {
                let standing = host.standing.as_ref();
                let standing = standing.filter(|standing| standing.at == live.at);
                standing.map(|standing| standing.element)
            };
            let known: Vec<_> = hosts.iter().map(here).collect();
            let struck = self.struck(gone, live, behind).into_iter();
            hosts.extend(struck.filter(|host| !known.contains(&here(host))));
            if hosts.len() > known.len() {
                hosts.sort_by_key(here);
            }
        }
        let (cut, anchor) = match beside {
            Some((at, marker)) => (Cut::whole(at), marker),
            None => (cut, line.pieces[live.piece].anchor()),
        };
        let put = line.put(cut, anchor, &hosts, live.at, &rest)?;
        Some((live.at, put))
    }

    /// The permission marker of the written paragraph `own` that `gone` would stand on the other side
    /// of at `at` than in the source, and the place beside it where it does not. `None` too where a
    /// character that is left stands between the two, and in a line that was joined to another.
    fn beside_marker(
        &self,
        gone: &Range<usize>,
        own: S13WrittenParagraph,
        at: usize,
    ) -> Option<(usize, usize)> {
        let joined = self.stayed.joined_ahead || self.stayed.joined_behind;
        (!joined).then_some(())?;
        let source = &self.source.paragraph;
        let written = self.written.get(&own)?;
        let line = &written.paragraph;
        let (mut ahead, mut behind) = (None, None);
        for (element, marker) in line.permissions() {
            let mut same = source.permissions().filter(|(_, other)| *other == marker);
            let (Some((was, _)), None) = (same.next(), same.next()) else {
                continue;
            };
            let span = &line.elements[element].span;
            let stood = source.elements[was].span.start;
            if stood < gone.start {
                ahead = Some((span.end, element, stood));
            } else if behind.is_none() {
                behind = Some((span.start, element, stood));
            }
        }
        // The nearest marker may stand in another line of those it was split into: one further away
        // tells nothing then.
        let nearest = |between: Range<usize>| {
            let mut stood = source.permissions();
            let holds = |at: usize| between.contains(&source.elements[at].span.start);
            self.stayed.alone() || !stood.any(|(at, _)| holds(at))
        };
        let ahead = ahead.filter(|(end, _, stood)| at < *end && nearest(*stood + 1..gone.start));
        let behind = behind.filter(|(start, _, stood)| *start < at && nearest(gone.start..*stood));
        let (beside, marker, _) = ahead.or(behind)?;
        let beside = (beside, marker);
        let between = at.min(beside.0)..at.max(beside.0);
        let left = |unit: u32| {
            let mut runs = self.stayed.runs.iter().filter(|run| run.paragraph == own);
            runs.any(|run| (run.at..run.at + run.to - run.from).contains(&unit))
        };
        let mut pieces = written.pieces.iter().zip(&written.starts);
        let crossed = pieces.any(|(piece, unit)| {
            piece.width > 0 && between.contains(&piece.span.start) && left(*unit)
        });
        (!crossed).then_some(beside)
    }

    /// Whether the source's piece at `at` is shown inside the change or link `host`.
    fn shows(&self, host: usize, at: usize) -> bool {
        let piece = &self.source.pieces[at];
        let span = &self.source.paragraph.elements[host].span;
        piece.width > 0 && span.contains(&piece.span.start)
    }

    /// Where the change or link `host` of the source stands around the character `live`.
    fn stands(&self, host: usize, live: Live) -> Option<usize> {
        let line = &self.written[&live.at];
        let around = line.paragraph.around(line.pieces[live.piece].anchor());
        let source = &self.source.paragraph;
        let mut around = around.into_iter();
        around.find(|&other| source.same_host(host, &line.paragraph, other))
    }

    /// The deletions made since the file was opened that an equation goes into, `behind` or ahead of
    /// the character `live`: those that hold both characters it stood between in the source, and both
    /// beside that place now. At an edge of the line they hold all of its characters. One with the
    /// same author and date is the same deletion. Where it ends at that place, nothing but equations
    /// was left out there: anything else goes beside it, and all of them in their order.
    fn struck(&self, gone: &Range<usize>, live: Live, behind: bool) -> Vec<Host> {
        let Some(stood) = self.stood_between(gone) else {
            return Vec::new();
        };
        let line = &self.written[&live.at];
        let shows = |piece: &usize| line.pieces[*piece].width > 0;
        let at = live.piece + usize::from(behind);
        let left = (0..at).rev().find(shows);
        let right = (at..line.pieces.len()).find(shows);
        let within = |other: Live, element: usize| {
            let into = &self.written[&other.at];
            let around = into.paragraph.around(into.pieces[other.piece].anchor());
            let same = |&at: &usize| line.paragraph.same_host(element, &into.paragraph, at);
            around.iter().any(same)
        };
        let here = |piece: usize| Live { at: live.at, piece };
        let holds = |element: usize| match (left, right) {
            (Some(left), Some(right)) => {
                let one = [left, right].iter().all(|&piece| {
                    let around = line.paragraph.around(line.pieces[piece].anchor());
                    around.contains(&element)
                });
                let both = within(here(left), element) && within(here(right), element);
                both && (one || self.between_equations(gone))
            }
            _ => {
                let mut shown = (0..line.pieces.len()).filter(shows);
                self.between_equations(gone) && shown.all(|piece| within(here(piece), element))
            }
        };
        let source = &self.source.paragraph;
        let new = |element: usize| {
            let same = |at: usize| source.same_host(at, &line.paragraph, element);
            !(1..source.elements.len()).any(same)
        };
        let goes = |element: &usize| {
            matches!(line.paragraph.name(*element), "w:del" | "w:moveFrom")
                && stood.iter().all(|stood| within(*stood, *element))
                && holds(*element)
                && new(*element)
        };
        let around = line.paragraph.around(line.pieces[live.piece].anchor());
        let host = |element: usize| Host {
            name: line.paragraph.name(element).to_owned(),
            standing: Some(Standing {
                at: live.at,
                element,
                tag: line.paragraph.open(element).to_owned(),
            }),
        };
        around.into_iter().filter(goes).map(host).collect()
    }

    /// Where the characters `gone` stood between are now, one where it stood at an edge of its line.
    /// `None` where one of them is not left: the other is not enough to tell.
    fn stood_between(&self, gone: &Range<usize>) -> Option<Vec<Live>> {
        let (_, left, right) = self.neighbours(gone);
        let beside = [left, right].into_iter().flatten();
        beside.map(|at| self.live(at)).collect()
    }

    /// Whether the model leaves out nothing but equations between the characters `gone` stood between.
    fn between_equations(&self, gone: &Range<usize>) -> bool {
        let (_, left, right) = self.neighbours(gone);
        let source = self.source;
        let from = left.map_or(0, |at| source.pieces[at].span.end);
        let to = right.map_or(usize::MAX, |at| source.pieces[at].span.start);
        let beside = |other: &&Gone| (from..to).contains(&other.span.start);
        let mut others = self.left_out.iter().filter(beside);
        others.all(|other| source.paragraph.xml[other.span.clone()].starts_with("<m:oMath"))
    }

    /// The changes and links `around` something that stood ahead of the piece `next` as they stand
    /// now: at its `neighbour`, or at the nearest character left of those they showed. Those that
    /// were decided or taken away there say so, and for a `part` of a field insertions that show
    /// nothing any more. `None` when another one of them shows nothing any more, and for all but an
    /// `equation` in a shared document where another change of the kind stands there.
    fn hosts(
        &self,
        around: &[usize],
        next: usize,
        neighbour: Option<usize>,
        equation: bool,
        part: bool,
    ) -> Option<Vec<Host>> {
        let source = &self.source.paragraph;
        let count = self.source.pieces.len();
        let mut hosts = Vec::new();
        for &host in around {
            let mut nearest = neighbour
                .into_iter()
                .chain(next..count)
                .chain((0..next).rev())
                .filter(|&at| self.shows(host, at));
            let name = source.name(host);
            let Some(live) = nearest.find_map(|at| self.live(at)) else {
                (part && source.inserts(host)).then_some(())?;
                hosts.push(Host {
                    name: name.to_owned(),
                    standing: None,
                });
                continue;
            };
            let line = &self.written[&live.at].paragraph;
            let standing = self.stands(host, live);
            if standing.is_none() && !self.alone && !equation && CHANGES.contains(&name) {
                let anchor = self.written[&live.at].pieces[live.piece].anchor();
                if line.around(anchor).iter().any(|&at| line.name(at) == name) {
                    return None;
                }
            }
            hosts.push(Host {
                name: name.to_owned(),
                standing: standing.map(|element| Standing {
                    at: live.at,
                    element,
                    tag: line.open(element).to_owned(),
                }),
            });
        }
        Some(hosts)
    }
}

/// A change or link around something the model leaves out.
struct Host {
    name: String,
    standing: Option<Standing>,
}

/// The change or link in the written paragraph `at` that a [`Host`] is.
struct Standing {
    at: S13WrittenParagraph,
    element: usize,
    tag: String,
}

impl Piece {
    /// The element whose surroundings are the piece's: its run, or itself.
    fn anchor(&self) -> usize {
        self.run.unwrap_or(self.element)
    }
}

impl<'t, 'a> Line<'t, 'a> {
    /// Whether the letters of `run` stand in `written`, where it has no ID to know it by.
    fn reads_as(&self, written: &Self, run: &S13StayedRun) -> bool {
        let letter = |line: &Self, unit: u32| {
            let piece = &line.pieces[line.starts.binary_search(&unit).ok()?];
            let text = &line.paragraph.xml[piece.span.clone()];
            (!text.starts_with(['<', '&'])).then_some(text)
        };
        let same = |at: u32| {
            let pair = letter(self, run.from + at).zip(letter(written, run.at + at));
            pair.is_none_or(|(was, now)| was == now)
        };
        written.paragraph.value(0, "w14:paraId").is_some()
            || (0..run.to.saturating_sub(run.from)).all(same)
    }

    pub(in crate::serializer) fn new(
        xml: &'a str,
        tags: &'t [Tag<'a>],
        left_out: &[Range<usize>],
    ) -> Option<Self> {
        let paragraph = Paragraph::new(xml, tags)?;
        let pieces = paragraph.pieces(left_out)?;
        let mut width = 0u32;
        let mut starts = Vec::with_capacity(pieces.len());
        for piece in &pieces {
            starts.push(width);
            width = width.checked_add(piece.width)?;
        }
        Some(Self {
            paragraph,
            pieces,
            starts,
            width,
        })
    }

    fn piece_at(&self, unit: u32) -> Option<usize> {
        let from = self.starts.partition_point(|start| *start < unit);
        (from..self.pieces.len())
            .take_while(|&at| self.starts[at] == unit)
            .find(|&at| self.pieces[at].width > 0)
    }

    /// The characters and objects of `units` as the paragraph writes them.
    pub(in crate::serializer) fn shown(&self, units: Range<u32>) -> impl Iterator<Item = &'a str> {
        let pieces = self.pieces.iter().zip(&self.starts);
        pieces
            .filter(move |(piece, start)| piece.width > 0 && units.contains(start))
            .map(|(piece, _)| &self.paragraph.xml[piece.span.clone()])
    }

    /// The place behind everything the paragraph holds.
    pub(in crate::serializer) fn content_end(&self) -> Cut {
        Cut::whole(self.paragraph.elements[0].span.end - "</w:p>".len())
    }

    /// The place as [`Self::cut`] gives it, beside the links and changes that begin or end there.
    pub(in crate::serializer) fn cut_beside(&self, index: usize, behind: bool) -> Cut {
        let mut cut = self.cut(index, behind);
        let hosts = self.paragraph.around(self.pieces[index].anchor());
        for host in hosts.into_iter().rev().filter(|_| !cut.splits) {
            let host = &self.paragraph.elements[host];
            if cut.at == host.tag.range.end {
                cut.at = host.span.start;
            } else if cut.at == host.span.end - "</>".len() - host.tag.name.len() {
                cut.at = host.span.end;
            } else {
                break;
            }
        }
        cut
    }

    /// The place right behind the piece at `index`, or right ahead of it.
    pub(in crate::serializer) fn cut(&self, index: usize, behind: bool) -> Cut {
        let piece = &self.pieces[index];
        let beside = if behind {
            self.pieces.get(index + 1)
        } else {
            index.checked_sub(1).map(|at| &self.pieces[at])
        };
        match (piece.run, beside) {
            (Some(run), Some(beside)) if beside.run == Some(run) => {
                let (left, right) = if behind {
                    (piece, beside)
                } else {
                    (beside, piece)
                };
                self.between(run, left, right)
            }
            (Some(run), _) => {
                let span = &self.paragraph.elements[run].span;
                Cut::whole(if behind { span.end } else { span.start })
            }
            _ => Cut::whole(if behind {
                piece.span.end
            } else {
                piece.span.start
            }),
        }
    }

    /// The pieces that begin in `span` and show something.
    fn showing(&self, span: &Range<usize>) -> Vec<usize> {
        let ahead = |end: usize| self.pieces.partition_point(|piece| piece.span.start < end);
        let from = ahead(span.start);
        let inner = from..ahead(span.end).max(from);
        inner.filter(|&at| self.pieces[at].width > 0).collect()
    }

    /// The place between two neighbouring pieces of `run`, which it cuts in two.
    fn between(&self, run: usize, left: &Piece, right: &Piece) -> Cut {
        let paragraph = &self.paragraph;
        let element = &paragraph.elements[run];
        let properties = paragraph.elements[run + 1..]
            .iter()
            .take_while(|inner| inner.span.start < element.span.end)
            .find(|inner| inner.parent == run && inner.tag.name == "w:rPr")
            .map_or("", |inner| &paragraph.xml[inner.span.clone()]);
        let mut cut = Cut {
            at: paragraph.elements[left.element].span.end,
            close: "</w:r>".to_owned(),
            open: format!("{}{properties}", paragraph.open(run)),
            space: None,
            splits: true,
        };
        if left.element == right.element {
            let text = paragraph.elements[left.element].tag;
            if !paragraph.open(left.element).contains("xml:space") {
                cut.space = Some(text.range.end - ">".len());
            }
            cut.at = right.span.start;
            cut.close = format!("</{}></w:r>", text.name);
            let again = format!(r#"<{} xml:space="preserve">"#, text.name);
            cut.open.push_str(&again);
        }
        cut
    }

    /// `inner` at `cut` beside the element `anchor`, inside those of `hosts` that still stand.
    fn put(
        &self,
        cut: Cut,
        anchor: usize,
        hosts: &[Host],
        own: S13WrittenParagraph,
        inner: &str,
    ) -> Option<Put> {
        let paragraph = &self.paragraph;
        let mut open = paragraph.hosts(anchor)?;
        let wanted: Vec<_> = hosts
            .iter()
            .filter_map(|host| Some((host.name.as_str(), host.standing.as_ref()?)))
            .collect();
        let mut shared = open
            .iter()
            .zip(&wanted)
            .take_while(|(open, (_, host))| host.at == own && host.element == **open)
            .count();
        let mut at = cut.at;
        while open.len() > shared && !cut.splits {
            let host = &paragraph.elements[open[open.len() - 1]];
            if at == host.span.end - "</>".len() - host.tag.name.len() {
                at = host.span.end;
            } else if at == host.tag.range.end {
                at = host.span.start;
            } else {
                break;
            }
            open.pop();
        }
        // Into the change or link itself where it begins or ends right there.
        while !cut.splits && open.len() == shared {
            let Some((_, host)) = wanted.get(shared).filter(|(_, host)| host.at == own) else {
                break;
            };
            let element = &paragraph.elements[host.element];
            if element.span.start == at && !element.tag.empty {
                at = element.tag.range.end;
            } else if element.span.end == at && !element.tag.empty {
                at -= "</>".len() + element.tag.name.len();
            } else {
                break;
            }
            open.push(host.element);
            shared += 1;
        }
        let mut xml = cut.close;
        for host in open[shared..].iter().rev() {
            xml.push_str(&format!("</{}>", paragraph.name(*host)));
        }
        for (_, host) in &wanted[shared..] {
            xml.push_str(&host.tag);
        }
        let restored = hosts.iter().any(|host| {
            host.standing.is_none() && matches!(host.name.as_str(), "w:del" | "w:moveFrom")
        });
        if restored {
            xml.push_str(&no_longer_deleted(inner)?);
        } else {
            xml.push_str(inner);
        }
        for (name, _) in wanted[shared..].iter().rev() {
            xml.push_str(&format!("</{name}>"));
        }
        for host in &open[shared..] {
            xml.push_str(paragraph.open(*host));
        }
        xml.push_str(&cut.open);
        let space = cut.space;
        Some(Put { at, xml, space })
    }
}

impl<'t, 'a> Paragraph<'t, 'a> {
    pub(in crate::serializer) fn new(xml: &'a str, tags: &'t [Tag<'a>]) -> Option<Self> {
        let mut elements: Vec<Element<'t, 'a>> = Vec::new();
        let mut permissions = Vec::new();
        let mut open = Vec::new();
        for tag in tags {
            if tag.end {
                let at: usize = open.pop()?;
                elements[at].span.end = tag.range.end;
                continue;
            }
            let parent = open.last().copied().unwrap_or(0);
            if matches!(tag.name, "w:permStart" | "w:permEnd") {
                permissions.push(elements.len());
            }
            if !tag.empty {
                open.push(elements.len());
            }
            elements.push(Element {
                tag,
                span: tag.range.clone(),
                parent,
            });
        }
        (open.is_empty() && !elements.is_empty()).then_some(Self {
            xml,
            elements,
            permissions,
        })
    }

    fn name(&self, at: usize) -> &'a str {
        self.elements[at].tag.name
    }

    /// The start tag of the element `at`.
    fn open(&self, at: usize) -> &'a str {
        &self.xml[self.elements[at].tag.range.clone()]
    }

    /// The markers of passages only some may edit, each with its name and ID.
    fn permissions(&self) -> impl Iterator<Item = (usize, (&'a str, Option<&'a str>))> {
        self.permissions.iter().map(|&at| {
            let tag = self.elements[at].tag;
            let id = attribute(tag, "w:id").map(|range| &self.xml[range]);
            (at, (tag.name, id))
        })
    }

    /// The elements around `at`, from the paragraph's own children inwards.
    fn around(&self, mut at: usize) -> Vec<usize> {
        let mut around = Vec::new();
        while at != 0 {
            at = self.elements[at].parent;
            if at != 0 {
                around.push(at);
            }
        }
        around.reverse();
        around
    }

    /// Whether the element `at` stands in a deletion or in what was moved away.
    fn goes(&self, at: usize) -> bool {
        let mut around = self.around(at).into_iter();
        around.any(|at| matches!(self.name(at), "w:del" | "w:moveFrom"))
    }

    /// Where the content of the simple field `at` stands, and its parts.
    fn field(&self, at: usize) -> Option<(Range<usize>, Vec<Part>)> {
        let field = &self.elements[at];
        (field.tag.name == "w:fldSimple" && !field.tag.empty).then_some(())?;
        let content = field.tag.range.end..field.span.end - "</w:fldSimple>".len();
        let mut parts: Vec<Part> = Vec::new();
        // How many fields are open in it.
        let mut open = 0usize;
        for index in self.within(&content) {
            let inner = &self.elements[index];
            if inner.parent == at {
                parts.push(Part {
                    span: inner.span.clone(),
                    run: inner.tag.name == "w:r",
                    shown: None,
                });
            } else if self.name(inner.parent) == "w:r" && self.elements[inner.parent].parent == at {
                let shown = &mut parts.last_mut()?.shown;
                match inner.tag.name {
                    "w:fldChar" => match self.mark(inner) {
                        Some("begin") => open += 1,
                        Some("end") => open = open.checked_sub(1)?,
                        _ => {}
                    },
                    _ if open > 0 => {}
                    "w:rPr" | "w:lastRenderedPageBreak" | "w:ruby" => {}
                    "mc:AlternateContent" if !self.draws(index) => {}
                    "w:t" if inner.tag.empty => {}
                    "w:t" => {
                        let text = inner.tag.range.end..inner.span.end - "</w:t>".len();
                        let text = unescaped(self.xml, text)?;
                        shown.get_or_insert_default().push_str(&text);
                    }
                    name => shown.get_or_insert_default().push_str(name),
                }
            }
        }
        Some((content, parts))
    }

    /// The elements that begin in `span`.
    fn within(&self, span: &Range<usize>) -> Range<usize> {
        let before = |end: usize| {
            self.elements
                .partition_point(|element| element.span.start < end)
        };
        before(span.start)..before(span.end)
    }

    fn inserts(&self, at: usize) -> bool {
        INSERTIONS.contains(&self.name(at))
    }

    /// Who made the change `at`, as a save writes the name.
    fn author(&self, at: usize) -> String {
        let author = self.told(at, "w:author");
        author.unwrap_or_else(|| "Unknown".to_owned())
    }

    /// The value `name` of the element `at`, unless it is blank.
    fn told(&self, at: usize, name: &str) -> Option<String> {
        let value = unescaped(self.xml, attribute(self.elements[at].tag, name)?)?;
        let value = value.trim();
        (!value.is_empty()).then(|| value.to_owned())
    }

    /// The changes and links around `at`; `None` inside anything else, such as a control.
    fn hosts(&self, at: usize) -> Option<Vec<usize>> {
        self.known(self.around(at))
    }

    /// [`Self::hosts`], through the tags around them that the model does not read.
    fn read_hosts(&self, at: usize) -> Option<Vec<usize>> {
        let mut hosts = self.around(at);
        hosts.retain(|&at| !matches!(self.name(at), "w:smartTag" | "w:dir" | "w:bdo"));
        self.known(hosts)
    }

    fn known(&self, hosts: Vec<usize>) -> Option<Vec<usize>> {
        let known =
            |&at: &usize| CHANGES.contains(&self.name(at)) || self.name(at) == "w:hyperlink";
        hosts.iter().all(known).then_some(hosts)
    }

    /// The pieces of the paragraph without those in `left_out`, spans in the order of the text.
    fn pieces(&self, left_out: &[Range<usize>]) -> Option<Vec<Piece>> {
        let mut pieces = Vec::new();
        let (mut passed, mut left_out) = (0, left_out.iter().peekable());
        for (at, element) in self.elements.iter().enumerate().skip(1) {
            let start = element.span.start;
            if let Some(gone) = left_out.next_if(|gone| gone.start <= start) {
                passed = passed.max(gone.end);
            }
            if start < passed {
                continue;
            }
            let object = |end: usize, run: Option<usize>, width: u32| Piece {
                span: start..end,
                element: at,
                run,
                width,
            };
            let name = element.tag.name;
            let end = element.span.end;
            if self.name(element.parent) == "w:r" {
                let run = Some(element.parent);
                passed = end;
                match name {
                    "w:t" | "w:delText" => self.characters(at, &mut pieces)?,
                    "w:br" => {
                        let kind = attribute(element.tag, "w:type").map(|at| &self.xml[at]);
                        let flows = matches!(kind, Some("page" | "column"));
                        pieces.push(object(end, run, u32::from(!flows)));
                    }
                    "w:rPr" | "w:lastRenderedPageBreak" | "w:instrText" | "w:delInstrText" => {}
                    // The mark of a note is not in its story.
                    "w:footnoteRef" | "w:endnoteRef" => {}
                    "w:fldChar" => return None,
                    _ => pieces.push(object(end, run, 1)),
                }
                continue;
            }
            match name {
                "w:r" if self.holds_field_mark(at) => {
                    passed = self.field_end(at)??;
                    pieces.push(object(passed, None, 1));
                }
                "w:r" | "w:hyperlink" | "w:smartTag" | "w:dir" | "w:bdo" => {}
                name if CHANGES.contains(&name) => {}
                // The model reads what it holds as the text of the paragraph.
                "w:customXml" if self.within(&element.span).any(|at| self.name(at) == "w:r") => {
                    return None;
                }
                "w:sdt" | "w:fldSimple" | "mc:AlternateContent" => {
                    passed = end;
                    pieces.push(object(end, None, 1));
                }
                name if name.starts_with("m:oMath") => {
                    passed = end;
                    pieces.push(object(end, None, 1));
                }
                _ => passed = end,
            }
        }
        Some(pieces)
    }

    /// Adds each character of the text element `at` to `pieces`, those of a CDATA section as they
    /// stand; a comment or processing instruction is none.
    fn characters(&self, at: usize, pieces: &mut Vec<Piece>) -> Option<()> {
        let element = &self.elements[at];
        if element.tag.empty {
            return Some(());
        }
        let mut start = element.tag.range.end;
        let end = element.span.end - "</>".len() - element.tag.name.len();
        let mut literal = false;
        while start < end {
            let rest = &self.xml[start..end];
            if literal && rest.starts_with("]]>") {
                literal = false;
                start += "]]>".len();
                continue;
            }
            if !literal && rest.starts_with('<') {
                literal = rest.starts_with("<![CDATA[");
                start += if literal {
                    "<![CDATA[".len()
                } else if rest.starts_with("<!--") {
                    rest.find("-->")? + "-->".len()
                } else if rest.starts_with("<?") {
                    rest.find("?>")? + "?>".len()
                } else {
                    return None;
                };
                continue;
            }
            let length = if !literal && rest.starts_with('&') {
                rest.find(';')? + 1
            } else {
                rest.chars().next()?.len_utf8()
            };
            let text = if literal {
                rest[..length].to_owned()
            } else {
                unescaped(self.xml, start..start + length)?
            };
            pieces.push(Piece {
                span: start..start + length,
                element: at,
                run: Some(element.parent),
                width: u32::try_from(text.encode_utf16().count()).ok()?,
            });
            start += length;
        }
        Some(())
    }

    /// Where the parts lie that the model leaves out, which reads the fields inside changes when
    /// `fields` says so: also those a save does not put back beside a passage.
    pub(in crate::serializer) fn left_out_spans(&self, fields: bool) -> Option<Vec<Range<usize>>> {
        let left_out = self.left_out(fields, true, false)?;
        Some(left_out.into_iter().map(|gone| gone.span).collect())
    }

    /// The parts of this paragraph a document that others can have open leaves out: a field, a
    /// formula or a change inside a change, and a change inside a link, each with the changes and
    /// links that hold nothing else. Of a field whose beginning stands in a change, each run of
    /// marks or code. `None` where a mark that stands in no change has no field in this paragraph.
    /// A document one person has open reads `fields` that lie in one change whole, a change inside a
    /// link that stands in none, and the formulas of a link. What lies in `tags` the model does not
    /// read, such as smart tags, is told only when asked for. Ruby text, emoji and the controls of a
    /// link are not told beside a `passage`.
    fn left_out(&self, fields: bool, tags: bool, passage: bool) -> Option<Vec<Gone>> {
        let hosts = |at: usize| match tags {
            true => self.read_hosts(at),
            false => self.hosts(at),
        };
        let mut found: Vec<Gone> = Vec::new();
        // How many fields are open that the model does not read, and where the last part or a field
        // it reads ends.
        let (mut open, mut passed) = (0usize, 0);
        for (at, element) in self.elements.iter().enumerate().skip(1) {
            if element.span.start < passed {
                continue;
            }
            let hosts = hosts(at);
            let host = hosts.as_ref().and_then(|hosts| hosts.last());
            let in_change = host.is_some_and(|&host| CHANGES.contains(&self.name(host)));
            let within = |names: &[&str]| {
                let mut around = hosts.iter().flatten();
                around.any(|&host| names.contains(&self.name(host)))
            };
            let gone = match element.tag.name {
                "w:r" => match self.marks(at).next() {
                    Some("begin") if !in_change || fields && self.field_end(at).is_some() => {
                        passed = self.field_end(at)??;
                        // One that ends in a change is not read as the file has it.
                        self.xml[..passed].ends_with("</w:r>").then_some(())?;
                        continue;
                    }
                    // The model drops code outside a field.
                    Some(_) if open == 0 && !self.holds_field_mark(at) => continue,
                    // Word leaves the separator out of the change a field was put in with.
                    Some(_) if in_change || open > 0 && hosts.is_some() => {
                        self.field_part(at, fields)?
                    }
                    Some(_) => return None,
                    None if !passage && host.is_some() && self.shows_unread_only(at) => {
                        self.gone(element.span.clone())?
                    }
                    None => continue,
                },
                "mc:AlternateContent"
                    if !passage && host == Some(&element.parent) && !self.draws(at) =>
                {
                    self.gone(element.span.clone())?
                }
                "w:sdt"
                    if !passage && host.is_some_and(|&host| self.name(host) == "w:hyperlink") =>
                {
                    // With a change around it or in it, but for one in a field, it is read there.
                    let changed = |inner: usize| {
                        let mut around = self.around(inner).into_iter().map(|at| self.name(at));
                        CHANGES.contains(&self.name(inner)) && around.all(|at| at != "w:fldSimple")
                    };
                    if within(&CHANGES) || self.within(&element.span).any(changed) {
                        continue;
                    }
                    self.gone(element.span.clone())?
                }
                "w:fldSimple" if in_change && !fields => self.gone(element.span.clone())?,
                name if in_change && name.starts_with("m:oMath") => {
                    if fields && within(&["w:hyperlink"]) {
                        continue;
                    }
                    self.gone(element.span.clone())?
                }
                name if host.is_some() && CHANGES.contains(&name) => {
                    let read = fields && !within(&CHANGES);
                    if read || in_change && self.xml[element.span.clone()].contains("<w:sdt") {
                        continue;
                    }
                    self.gone(element.span.clone())?
                }
                _ => continue,
            };
            passed = gone.span.end;
            open = open.saturating_sub(gone.closes) + gone.opens;
            found.push(gone);
        }
        let spans: Vec<_> = found.iter().map(|gone| gone.span.clone()).collect();
        let pieces = self.pieces(&spans)?;
        let (mut left_out, mut found) = (Vec::new(), found.into_iter().peekable());
        let mut passed = 0;
        for (at, element) in self.elements.iter().enumerate().skip(1) {
            let span = &element.span;
            if span.start < passed {
                continue;
            }
            left_out.extend(found.next_if(|gone| gone.span.start <= span.start));
            let host = CHANGES.contains(&element.tag.name) || element.tag.name == "w:hyperlink";
            let holds = found.peek().is_some_and(|gone| gone.span.start < span.end);
            let next = pieces.partition_point(|piece| piece.span.start < span.start);
            let shows = (pieces.get(next)).is_some_and(|piece| piece.span.start < span.end);
            if host && holds && !shows && hosts(at).is_some() {
                left_out.push(self.gone(span.clone())?);
                while found.next_if(|gone| gone.span.start < span.end).is_some() {}
                passed = span.end;
            }
        }
        left_out.extend(found);
        Some(left_out)
    }

    /// Whether the run `at` shows ruby text or a character with a form for other apps, as an emoji,
    /// and nothing else. The model reads neither in a change or a link.
    fn shows_unread_only(&self, at: usize) -> bool {
        let inner = self.within(&self.elements[at].span);
        let mut shown = inner.filter(|&inner| {
            self.elements[inner].parent == at
                && !matches!(self.name(inner), "w:rPr" | "w:lastRenderedPageBreak")
        });
        let unread = |inner: usize| {
            matches!(self.name(inner), "w:ruby" | "mc:AlternateContent") && !self.draws(inner)
        };
        shown.next().is_some_and(unread) && shown.all(unread)
    }

    /// Whether a drawing or an object stands in the element `at`.
    fn draws(&self, at: usize) -> bool {
        let xml = &self.xml[self.elements[at].span.clone()];
        DRAWN.iter().any(|name| xml.contains(name))
    }

    /// What the model leaves out in `span`, with the fields it holds only a part of.
    fn gone(&self, span: Range<usize>) -> Option<Gone> {
        let mut closes = 0;
        // The fields that go on, and whether each has its separator.
        let mut open = Vec::new();
        for at in &self.elements[self.within(&span)] {
            match self.mark(at) {
                Some("begin") => open.push(false),
                Some("end") => closes += usize::from(open.pop().is_none()),
                Some(kind @ ("separate" | "code")) => {
                    let begun = open.pop();
                    closes += usize::from(begun.is_none());
                    open.push(kind == "separate" || begun == Some(true));
                }
                Some(_) => return None,
                None => {}
            }
        }
        Some(Gone {
            span,
            closes,
            opens: open.len(),
            shows: open.iter().all(|separated| *separated),
        })
    }

    /// The one change the mark of the paragraph stands in, where that change has a time.
    fn mark_change(&self) -> Option<usize> {
        let mut marks = (1..self.elements.len()).filter(|&at| {
            let around = self.around(at).into_iter().map(|at| self.name(at));
            CHANGES.contains(&self.name(at)) && around.eq(["w:pPr", "w:rPr"])
        });
        let mark = marks.next().filter(|_| marks.next().is_none())?;
        let time = self.value(mark, "w:date")?;
        (!time.trim().is_empty()).then_some(mark)
    }

    /// The value of `name` in the start tag of the element `at`.
    fn value(&self, at: usize, name: &str) -> Option<String> {
        unescaped(self.xml, attribute(self.elements[at].tag, name)?)
    }

    /// Whether `gone` holds nothing but the change the mark of the paragraph stood in, with no
    /// other change of any kind in it.
    fn in_change_of_mark(&self, gone: &Gone) -> bool {
        let Some(mark) = self.mark_change() else {
            return false;
        };
        let of_mark = |at: usize| self.same_host(mark, self, at);
        let inside = |at: &usize| gone.span.contains(&self.elements[*at].span.start);
        let mut inside = (1..self.elements.len()).filter(inside).peekable();
        let within = |at: usize| match self.name(at) {
            _ if is_change(self.elements[at].tag) => of_mark(at),
            "w:hyperlink" => true,
            "w:commentRangeEnd" => self.around(at).into_iter().any(of_mark),
            // Its start says whose change it is, and that is never the one of a mark.
            name if name.ends_with("RangeEnd") => false,
            _ => self.around(at).into_iter().any(of_mark),
        };
        inside.peek().is_some() && inside.all(within)
    }

    /// The kind of field character `element` is, or that it is the code of a field.
    fn mark(&self, element: &Element<'_, '_>) -> Option<&'a str> {
        match element.tag.name {
            "w:fldChar" => {
                let kind = attribute(element.tag, "w:fldCharType");
                Some(kind.map_or("", |at| &self.xml[at]))
            }
            "w:instrText" | "w:delInstrText" => Some("code"),
            _ => None,
        }
    }

    /// The field characters and the code in the run `at`.
    fn marks(&self, at: usize) -> impl Iterator<Item = &'a str> {
        let end = self.elements[at].span.end;
        let inner = self.elements[at + 1..].iter();
        let inner = inner.take_while(move |inner| inner.span.start < end);
        inner.filter_map(|inner| self.mark(inner))
    }

    /// The field the run `at` begins inside a change; where it does not end there, the rest of the
    /// change, of which the model reads no more, or the run itself where it `reads` what the field
    /// shows. For a run that goes on with a field, itself.
    fn field_part(&self, at: usize, reads: bool) -> Option<Gone> {
        let run = &self.elements[at];
        if !reads && self.marks(at).next()? == "begin" {
            if let Some(end) = self.field_end(at) {
                return self.gone(run.span.start..end?);
            }
            let parent = &self.elements[run.parent];
            let end = parent.span.end - "</>".len() - parent.tag.name.len();
            let part = self.gone(run.span.start..end)?;
            return (part.opens > 0 && part.closes == 0).then_some(part);
        }
        let bare = |at: usize| {
            let run = &self.elements[at];
            (self.elements[at + 1..].iter())
                .take_while(|inner| inner.span.start < run.span.end)
                .filter(|inner| inner.parent == at)
                .all(|inner| inner.tag.name == "w:rPr" || self.mark(inner).is_some())
        };
        let begins = |at: usize| self.marks(at).any(|kind| kind == "begin");
        if !reads {
            return (bare(at) && !begins(at)).then(|| self.gone(run.span.clone()))?;
        }
        (bare(at) && self.reads_around(at)).then_some(())?;
        // The code and the separator right behind its beginning are one part with it.
        let mut end = run.span.end;
        for (next, other) in self.elements.iter().enumerate().skip(at + 1) {
            let follows = other.parent == run.parent && other.span.start == end;
            let mut marks = self.marks(next).peekable();
            let marks = marks.peek().is_some()
                && marks.all(|kind| matches!(kind, "code" | "separate"))
                && self.marks(at).all(|kind| kind != "end");
            if follows && other.tag.name == "w:r" && marks && bare(next) {
                end = other.span.end;
            } else if other.span.start >= end {
                break;
            }
        }
        self.gone(run.span.start..end)
    }

    /// Whether the model reads what a field shows without the marks in the run `at`: where a field
    /// begins in what another one of the same change shows, it reads the inner one whole.
    fn reads_around(&self, at: usize) -> bool {
        let marks: Vec<_> = self.marks(at).filter(|kind| *kind != "code").collect();
        let ends = |kind: &&str| matches!(*kind, "begin" | "end");
        if marks.iter().filter(|kind| ends(kind)).count() > 1 || marks[..] == ["end", "separate"] {
            return false;
        }
        let parent = &self.elements[self.elements[at].parent];
        let ahead = self.within(&(parent.span.start..self.elements[at].span.start));
        // The open fields, and whether each has its separator.
        let mut open = Vec::new();
        for element in &self.elements[ahead] {
            match self.mark(element) {
                Some("begin") => open.push(false),
                Some("end") => _ = open.pop(),
                Some("separate") => open.last_mut().into_iter().for_each(|shows| *shows = true),
                _ => {}
            }
        }
        !open.contains(&true) || self.marks(at).all(|kind| kind != "begin")
    }

    /// The end of the field the run `at` begins; `Some(None)` where it begins none, `None` where
    /// the field does not end among the same runs.
    fn field_end(&self, at: usize) -> Option<Option<usize>> {
        let parent = self.elements[at].parent;
        let end = self.elements[parent].span.end;
        let mut depth = 0usize;
        let mut begun = false;
        let mut run = at;
        for (index, mark) in self.elements.iter().enumerate().skip(at) {
            if mark.span.start >= end {
                break;
            }
            if mark.parent == parent {
                if begun && depth == 0 {
                    break;
                }
                run = index;
            }
            if mark.tag.name != "w:fldChar" {
                continue;
            }
            match attribute(mark.tag, "w:fldCharType").map(|at| &self.xml[at]) {
                Some("begin") => (depth, begun) = (depth + 1, true),
                Some("end") => depth = depth.checked_sub(1)?,
                Some("separate") if depth > 0 => {}
                _ => return None,
            }
        }
        if depth > 0 {
            return None;
        }
        Some(begun.then_some(self.elements[run].span.end))
    }

    fn holds_field_mark(&self, run: usize) -> bool {
        self.marks(run).any(|kind| kind != "code")
    }

    /// Whether `other` of `into` is the change or the link `host` of this paragraph.
    fn same_host(&self, host: usize, into: &Paragraph<'_, '_>, other: usize) -> bool {
        self.name(host) == into.name(other)
            && self.author(host) == into.author(other)
            && ["w:date", "r:id", "w:anchor"]
                .iter()
                .all(|name| self.told(host, name) == into.told(other, name))
    }
}

/// `xml`, something nobody was shown, after its `fate`; `None` when nothing is left.
fn decided(xml: &str, fate: Fate) -> Option<String> {
    let source_tags = tags(xml)?;
    let source = Paragraph::new(xml, &source_tags)?;
    // What goes: a whole change, or only its tags.
    let mut cuts = Vec::new();
    let (mut passed, mut left) = (0, false);
    for (at, element) in source.elements.iter().enumerate() {
        let (span, tag) = (&element.span, element.tag);
        if span.start < passed {
            continue;
        }
        if !CHANGES.contains(&tag.name) {
            left |= tag.name != "w:hyperlink";
            continue;
        }
        let inserts = source.inserts(at);
        if tag.empty || !inserts && fate != Fate::Rejected {
            cuts.push(span.clone());
            passed = span.end;
        } else if !inserts || fate == Fate::Accepted {
            cuts.push(tag.range.clone());
            cuts.push(span.end - "</>".len() - tag.name.len()..span.end);
        }
    }
    cuts.sort_by_key(|cut| cut.start);
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for cut in cuts {
        output.push_str(&xml[cursor..cut.start]);
        cursor = cut.end;
    }
    output.push_str(&xml[cursor..]);
    let rest = left.then_some(output)?;
    match fate {
        Fate::Rejected => no_longer_deleted(&rest),
        _ => Some(rest),
    }
}

/// `inner`, which stood in a deletion that was rejected, with its text as text again. What stands
/// in a deletion of its own stays deleted.
fn no_longer_deleted(inner: &str) -> Option<String> {
    let mut output = String::with_capacity(inner.len());
    let mut cursor = 0;
    let mut deleted = 0usize;
    for tag in tags(inner)? {
        let name = match tag.name {
            "w:del" | "w:moveFrom" if tag.end => {
                deleted = deleted.checked_sub(1)?;
                continue;
            }
            "w:del" | "w:moveFrom" => {
                deleted += usize::from(!tag.empty);
                continue;
            }
            "w:delText" if deleted == 0 => "w:t",
            "w:delInstrText" if deleted == 0 => "w:instrText",
            _ => continue,
        };
        let at = tag.range.start + if tag.end { "</".len() } else { "<".len() };
        output.push_str(&inner[cursor..at]);
        output.push_str(name);
        cursor = at + tag.name.len();
    }
    output.push_str(&inner[cursor..]);
    Some(output)
}

/// A place in a paragraph, and the tags that end and begin again the run it lies in.
pub(in crate::serializer) struct Cut {
    pub(in crate::serializer) at: usize,
    pub(in crate::serializer) close: String,
    pub(in crate::serializer) open: String,
    /// The end of the start tag of a text that has to keep its spaces now.
    pub(in crate::serializer) space: Option<usize>,
    pub(in crate::serializer) splits: bool,
}

/// What goes into the written paragraph, and where; see [`Cut::space`].
struct Put {
    at: usize,
    xml: String,
    space: Option<usize>,
}

impl Cut {
    fn whole(at: usize) -> Self {
        Self {
            at,
            close: String::new(),
            open: String::new(),
            space: None,
            splits: false,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use S13WrittenParagraph::{Inserted, Source};

    const FIELD: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF a </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;

    fn text(value: &str) -> String {
        format!(r#"<w:r><w:t xml:space="preserve">{value}</w:t></w:r>"#)
    }

    fn change(name: &str, inner: &str) -> String {
        format!(r#"<w:{name} w:id="4" w:author="Ada">{inner}</w:{name}>"#)
    }

    fn link(inner: &str) -> String {
        format!(r#"<w:hyperlink w:anchor="a">{inner}</w:hyperlink>"#)
    }

    /// What goes into the first source line and the first new one, after each unit range of
    /// `source` in `runs` came to stand at a place of one of them.
    fn put_back(
        (source, width): (&str, u32),
        runs: &[(Range<u32>, S13WrittenParagraph, u32)],
        written: &[(S13WrittenParagraph, &str, u32)],
    ) -> [Option<String>; 2] {
        put_back_joined((source, width), runs, written, [false, false])
    }

    /// [`put_back`] into a line that another was joined to, `[ahead, behind]` of it.
    fn put_back_joined(
        (source, width): (&str, u32),
        runs: &[(Range<u32>, S13WrittenParagraph, u32)],
        written: &[(S13WrittenParagraph, &str, u32)],
        [joined_ahead, joined_behind]: [bool; 2],
    ) -> [Option<String>; 2] {
        let paragraph = |inner: &str| format!("<w:p>{inner}</w:p>");
        let lines: Vec<_> = (written.iter())
            .map(|(at, xml, width)| (*at, paragraph(xml), *width))
            .collect();
        let runs = runs.iter().map(|(units, paragraph, at)| S13StayedRun {
            from: units.start,
            to: units.end,
            at: *at,
            width: lines.iter().find(|line| line.0 == *paragraph).unwrap().2,
            paragraph: *paragraph,
        });
        let stayed = S13StayedUnits {
            ordinal: 0,
            width,
            runs: runs.collect(),
            joined_ahead,
            joined_behind,
            ..Default::default()
        };
        let find = |at| lines.iter().find(|line| line.0 == at);
        let source = paragraph(source);
        let written = |at| find(at).map(|line| line.1.as_str());
        let edited = [(source.as_str(), &stayed)];
        let (mut whole, _) = restored(&edited, &HashSet::new(), written, |_| true, None);
        [Source(0), Inserted(0)].map(|at| {
            let xml = whole.remove(&at)?;
            Some(
                xml.strip_prefix("<w:p>")?
                    .strip_suffix("</w:p>")?
                    .to_owned(),
            )
        })
    }

    const EMOJI: &str = r#"<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"/></mc:AlternateContent></w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:char="1F60A"/></mc:Choice><mc:Fallback><w:t>x</w:t></mc:Fallback></mc:AlternateContent></w:r>"#;
    const RUBY: &str =
        "<w:r><w:ruby><w:rubyBase><w:r><w:t>x</w:t></w:r></w:rubyBase></w:ruby></w:r>";
    const CONTROL: &str = "<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>";

    #[test]
    fn the_marks_of_a_field_that_goes_on_stand_apart_from_what_it_shows() {
        // `{` begins a field with its separator and `(` one without, `|` and `=` are a separator and
        // code alone, `x` is something else. `2` begins two fields, `3` two without a separator,
        // and `)` ends two. For each group the parts it holds.
        for (parts, across, within) in [
            ("{{}", vec![(0, 1), (1, 3)], vec![(1, 3)]),
            ("({}|", vec![(0, 4)], vec![]),
            ("({}", vec![(0, 1)], vec![]),
            ("({}=x", vec![(0, 4)], vec![]),
            ("(|x", vec![(0, 2), (2, 3)], vec![(2, 3)]),
            ("(=x", vec![(0, 2)], vec![]),
            ("{=x", vec![(0, 2)], vec![]),
            ("{{", vec![(0, 1), (1, 2)], vec![]),
            ("}{x", vec![(0, 1), (1, 2), (2, 3)], vec![(2, 3)]),
            (
                "{x{x",
                vec![(0, 1), (1, 2), (2, 3), (3, 4)],
                vec![(1, 2), (3, 4)],
            ),
            (
                "{{}{|{}",
                vec![(0, 1), (1, 3), (3, 5), (5, 7)],
                vec![(1, 3), (5, 7)],
            ),
            ("{}}", vec![(0, 2), (2, 3)], vec![(0, 2)]),
            ("2}", vec![(0, 2)], vec![]),
            ("2x}{}", vec![(0, 3), (3, 5)], vec![(1, 2), (3, 5)]),
            ("2{}}x", vec![(0, 4), (4, 5)], vec![(1, 3), (4, 5)]),
            ("2x", vec![(0, 1), (1, 2)], vec![(1, 2)]),
            ("3|x}x", vec![(0, 4)], vec![]),
            ("3|}|x", vec![(0, 4), (4, 5)], vec![(4, 5)]),
            ("{)", vec![(0, 2)], vec![]),
            ("{x)x", vec![(0, 3), (3, 4)], vec![(3, 4)]),
        ] {
            let gone = |(at, kind)| {
                let (closes, opens, shows) = match kind {
                    '{' => (0, 1, true),
                    '(' => (0, 1, false),
                    '|' => (1, 1, true),
                    '=' => (1, 1, false),
                    '}' => (1, 0, true),
                    '2' => (0, 2, true),
                    '3' => (0, 2, false),
                    ')' => (2, 0, true),
                    _ => (0, 0, true),
                };
                Gone {
                    span: at..at + 1,
                    closes,
                    opens,
                    shows,
                }
            };
            let left_out: Vec<Gone> = parts.chars().enumerate().map(gone).collect();
            let groups = |parted| -> Vec<(usize, usize)> {
                let groups = together(&left_out, parted, true).into_iter();
                let span = |group: &[Gone]| (group[0].span.start, group[group.len() - 1].span.end);
                let mut groups: Vec<_> = groups.map(span).collect();
                groups.sort_unstable();
                groups
            };
            assert_eq!(groups(true), across, "{parts}");
            assert_eq!(groups(false), within, "{parts}");
        }
    }

    #[test]
    fn what_a_link_or_a_change_shows_no_letter_for_comes_back() {
        let known = |inner: &str| format!("{}{inner}{}", text("see "), text(" there"));
        let hosts: [fn(&str) -> String; 2] = [link, |inner| change("ins", inner)];
        for (held, hosts) in [
            (EMOJI, &hosts[..]),
            (RUBY, &hosts[..]),
            (CONTROL, &hosts[..1]),
        ] {
            for host in hosts {
                let source = host(&known(held));
                let typed = format!("{}{}", text("X"), host(&known("")));
                let runs = [(0..10, Source(0), 1)];
                let written = [(Source(0), &*typed, 11)];
                let [line, _] = put_back((&source, 10), &runs, &written);
                assert_eq!(line, Some(format!("{}{source}", text("X"))));
            }
        }
        let leaves_out = |line: &str| {
            let xml = format!("<w:p>{line}</w:p>");
            let tags = tags(&xml).unwrap();
            let paragraph = Paragraph::new(&xml, &tags).unwrap();
            let beside = paragraph.left_out(true, true, true).unwrap();
            assert!(beside.is_empty());
            !paragraph.left_out_spans(true).unwrap().is_empty()
        };
        // A control in a link that stands in a change is read: an equation beside it comes back.
        let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
        let beside =
            |inner: &str| change("ins", &(link(CONTROL) + &text("a") + inner + &text("b")));
        let (source, typed) = (beside(math), text("X") + &beside(""));
        let written = [(Source(0), &*typed, 4)];
        let [line, _] = put_back((&source, 3), &[(0..3, Source(0), 1)], &written);
        assert_eq!(line, Some(text("X") + &source));
        let field = format!("<w:fldSimple>{}</w:fldSimple>", change("ins", RUBY));
        for (inner, read) in [(change("ins", &text("x")), true), (field, false)] {
            let control = link(&CONTROL.replace("<w:r><w:t>x</w:t></w:r>", &inner));
            assert_eq!(leaves_out(&control), !read, "{control}");
        }
        // An equation in a link is read.
        assert!(!leaves_out(&link(math)));
        // A picture is read, and so are a control in a change and what stands in neither.
        let picture = "<w:r><mc:AlternateContent><w:drawing/></mc:AlternateContent></w:r>";
        for line in [
            link(picture),
            change("ins", CONTROL),
            known(EMOJI),
            known(RUBY),
        ] {
            assert!(!leaves_out(&line), "{line}");
        }
    }

    #[test]
    fn what_shows_no_letter_does_not_come_back_beside_a_passage() {
        let passage =
            |inner: &str| format!(r#"<w:permStart w:id="5"/>{inner}<w:permEnd w:id="5"/>"#);
        let field = format!("<w:fldSimple>{}{RUBY}</w:fldSimple>", text("e"));
        let bare = format!("<w:fldSimple>{}</w:fldSimple>", text("e"));
        for (held, now, width) in [
            (link(EMOJI), String::new(), 0),
            (link(RUBY), String::new(), 0),
            (link(CONTROL), String::new(), 0),
            (change("ins", EMOJI), String::new(), 0),
            (field, bare, 1),
        ] {
            let line = |ahead: &str, held: &str| format!("{ahead}{held}{}", text("cd"));
            let back = |source: &str, runs: u32, typed: &str, all: u32| {
                let runs = [(0..runs, Source(0), all - runs)];
                let [line, _] =
                    put_back((source, runs[0].0.end), &runs, &[(Source(0), typed, all)]);
                line
            };
            let (ab, kept) = (text("ab"), width + 4);
            let (source, typed) = (line(&ab, &held), text("X") + &line(&ab, &now));
            let whole = text("X") + &source;
            assert_eq!(back(&source, kept, &typed, kept + 1), Some(whole), "{held}");
            let ab = passage(&ab);
            let (source, typed) = (line(&ab, &held), text("X") + &line(&ab, &now));
            assert_eq!(back(&source, kept, &typed, kept + 1), None, "{held}");
            // A line that was joined to the one with the passage.
            let (source, typed) = (line("", &held), line(&ab, &now));
            assert_eq!(back(&source, width + 2, &typed, kept), None, "{held}");
        }
    }

    #[test]
    fn a_simple_field_keeps_what_it_holds_beside_its_runs() {
        let field =
            |inner: &str| format!(r#"<w:fldSimple w:instr=" REF a ">{inner}</w:fldSimple>"#);
        let bold = |shown: &str| text(shown).replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
        let runs = [(0..1, Source(0), 1)];
        let kept = |source: &str, written: &str| {
            let typed = format!("{}{}", text("X"), field(written));
            put_back((&field(source), 1), &runs, &[(Source(0), &*typed, 2)])[0].clone()
        };
        let whole = |inner: &str| Some(format!("{}{}", text("X"), field(inner)));
        let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
        for held in [
            math,
            CONTROL,
            RUBY,
            EMOJI,
            FIELD,
            &link(&text("x")),
            &change("ins", &text("x")),
        ] {
            assert_eq!(kept(held, ""), whole(held));
            // The runs stay as they are written.
            let (source, now) = (text("a") + held + &text("b"), bold("a") + &text("b"));
            assert_eq!(kept(&source, &now), whole(&(bold("a") + held + &text("b"))));
            // Two runs that were written as one come back with the rest.
            assert_eq!(kept(&source, &text("ab")), whole(&source));
            // A field that shows something else now is not the one of the source.
            assert_eq!(kept(&source, &text("c")), None);
        }
        assert_eq!(
            kept(&(text("a") + "<w:r><w:t/></w:r>"), &text("a")),
            whole(&(text("a") + "<w:r><w:t/></w:r>"))
        );
        // What is written already is not written twice.
        assert_eq!(kept(&(text("a") + math), &(text("a") + math)), None);
    }

    #[test]
    fn comes_back_at_its_place_after_typing_ahead_of_it() {
        let known = |inner: &str| format!("{}{inner}{}", text("see "), text(" there"));
        for (held, shown, width) in [
            (change("ins", FIELD), String::new(), 0),
            (change("ins", &known(FIELD)), change("ins", &known("")), 10),
            (
                change("ins", &known(&change("del", &text("x")))),
                change("ins", &known("")),
                10,
            ),
            (link(&change("ins", &text("x"))), String::new(), 0),
            (
                link(&known(&change("ins", &text("x")))),
                link(&known("")),
                10,
            ),
        ] {
            let line = |head: &str, held: &str| format!("{}{held}{}", text(head), text(" tail"));
            let now = line("New Head ", &shown);
            assert_eq!(
                put_back(
                    (&line("Head ", &held), 10 + width),
                    &[(0..10 + width, Source(0), 4)],
                    &[(Source(0), &now, 14 + width)],
                ),
                [Some(line("New Head ", &held)), None]
            );
        }
    }

    #[test]
    fn a_document_one_person_has_open_takes_back_only_what_it_does_not_read() {
        let formula = r#"<m:oMath xmlns:m="m"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
        let struck = change("del", "<w:r><w:delText>c</w:delText></w:r>");
        let simple = r#"<w:fldSimple w:instr=" DATE "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
        let asked = |xml: &str| leaves_out(&format!("<w:p>{xml}</w:p>"));
        for read in [simple, FIELD, &text("b"), &link(&text("b"))] {
            assert!(!asked(&change("ins", read)), "{read}");
            assert!(asked(&change("ins", &format!("{read}{formula}"))), "{read}");
            let source = change("ins", &format!("{read}{formula}{struck}"));
            let line = format!("{}{source}", text("a"));
            let written = format!("{}{}", text("Xa"), change("ins", read));
            let back = crate::xml::with_fields_in_changes(true, || {
                let runs = [(0..2, Source(0), 1)];
                put_back((&line, 2), &runs, &[(Source(0), &written, 3)])
            });
            let whole = format!("{}{source}", text("Xa"));
            assert_eq!(back, [Some(whole), None], "{read}");
        }
        assert!(!asked(&link(&change("ins", &text("b")))));
        assert!(!asked(&link(&change(
            "ins",
            &format!("{}{formula}", text("b"))
        ))));
        assert!(asked(&change("ins", &link(&struck))));
    }

    #[test]
    fn what_is_decided_goes_back_only_with_its_prefixes_and_marks() {
        let struck = r#"<w:del w:id="9"><w:r><w:delText>c</w:delText></w:r><w:bookmarkEnd w:id="1"/></w:del>"#;
        let own =
            r#"<w:ins w:id="8" w:author="Bob" xmlns:q="u"><w:r q:a="1"><w:t>b</w:t></w:r></w:ins>"#;
        let mark = r#"<w:bookmarkStart w:id="1" w:name="n"/>"#;
        let marked = change("ins", &format!("{mark}{}{struck}", text("b")));
        let sound = change("ins", &text("b"));
        let stayed = S13StayedUnits {
            width: 1,
            runs: vec![S13StayedRun {
                from: 0,
                to: 1,
                at: 0,
                width: 1,
                paragraph: Source(0),
            }],
            ..S13StayedUnits::default()
        };
        for (hidden, back) in [(own, None), (&marked, None), (&sound, Some(text("b")))] {
            let line = format!(
                "<w:p>{}</w:p>",
                change("ins", &format!("{}{hidden}", text("a")))
            );
            let written = format!("<w:p>{}</w:p>", text("a"));
            let mut whole = crate::xml::with_fields_in_changes(true, || {
                let declared = |xml: &str| xml.contains("xmlns:q") || !xml.contains("q:");
                restored(
                    &[(&line, &stayed)],
                    &HashSet::new(),
                    |_| Some(written.as_str()),
                    declared,
                    None,
                )
                .0
            });
            let expected = back.map(|back| format!("<w:p>{}{back}</w:p>", text("a")));
            assert_eq!(whole.remove(&Source(0)), expected, "{hidden}");
        }
    }

    #[test]
    fn the_parts_of_a_field_in_two_changes_go_back_around_what_it_shows_or_not_at_all() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let code = r"<w:r><w:instrText> DATE </w:instrText></w:r>";
        let begun = format!("{}{code}{}", mark("begin"), mark("separate"));
        let opens = change("ins", &begun);
        let closes = change("ins", &mark("end"));
        let line = |parts: &[&str]| parts.concat();
        let (may, next, head) = (text("May"), text("Next"), text("Head"));
        let shows_may = line(&[&opens, &may, &closes]);
        for (source, width, left, now, whole) in [
            (
                &shows_may,
                3,
                Some((0..3, 1)),
                "XMay",
                Some(line(&[&text("X"), &shows_may])),
            ),
            (&shows_may, 3, None, "June", None),
            (&line(&[&closes, &next]), 4, Some((0..4, 1)), "XNext", None),
            (&line(&[&head, &opens]), 4, Some((0..4, 0)), "HeadX", None),
            (&closes, 0, None, "X", None),
            (&opens, 0, None, "X", None),
        ] {
            let runs: Vec<_> = left
                .map(|(units, at)| (units, Source(0), at))
                .into_iter()
                .collect();
            let written = text(now);
            let written = [(Source(0), written.as_str(), now.len() as u32)];
            assert_eq!(
                put_back((source, width), &runs, &written)[0],
                whole,
                "{source} {now}"
            );
        }
    }

    #[test]
    fn a_deletion_inside_a_rejected_one_stays_deleted() {
        let struck = |text: &str| format!("<w:r><w:delText>{text}</w:delText></w:r>");
        let inner = change("del", &struck("w:delText b"));
        let line = |parts: &[&str]| parts.concat();
        let source = change("del", &line(&[&struck("a"), &inner, FIELD, &struck("c")]));
        let now = format!("{}{}", text("a"), text("c"));
        let written = [(Source(0), now.as_str(), 2)];
        let put = put_back((&source, 2), &[(0..2, Source(0), 0)], &written);
        let whole = line(&[&text("a"), &inner, FIELD, &text("c")]);
        assert_eq!(put[0].as_deref(), Some(whole.as_str()));
    }

    #[test]
    fn only_what_stood_in_the_change_of_its_mark_goes_with_a_line() {
        const TIME: &str = "2026-01-01T00:00:00Z";
        let stamp = |id: u32, author: &str, date: &str| match date {
            "" => format!(r#"w:id="{id}" w:author="{author}""#),
            _ => format!(r#"w:id="{id}" w:author="{author}" w:date="{date}""#),
        };
        let within =
            |name: &str, stamp: &str, inner: &str| format!("<w:{name} {stamp}>{inner}</w:{name}>");
        let whole = |marks: &str, inner: &str| {
            format!("<w:p><w:pPr><w:rPr>{marks}<w:b/></w:rPr></w:pPr>{inner}</w:p>")
        };
        let mark = |name: &str, stamp: &str| format!("<w:{name} {stamp}/>");
        let now = whole("", "");
        let left = |source: &str, went: bool| {
            let stayed = S13StayedUnits {
                went,
                ..Default::default()
            };
            let written = |at| (at == Source(0)).then_some(now.as_str());
            let (mut lines, _) = restored(
                &[(source, &stayed)],
                &HashSet::new(),
                written,
                |_| true,
                None,
            );
            lines.remove(&Source(0)).unwrap_or_else(|| now.clone())
        };
        let (own, other) = (stamp(4, "Ada", TIME), stamp(5, "Bo", TIME));
        let field = within("ins", &own, FIELD);
        let others = within("ins", &other, FIELD);
        let anchor = r#"<w:bookmarkStart w:id="8" w:name="b"/><w:bookmarkEnd w:id="8"/>"#;
        let nested = within("ins", &own, &within("del", &other, FIELD));
        let ins = mark("ins", &stamp(3, "Ada", TIME));
        for (marks, held, stays) in [
            (&ins, field.clone(), String::new()),
            (&mark("ins", &own), field.clone(), String::new()),
            (&ins, link(&field), String::new()),
            (&ins, format!("{field}{others}"), others.clone()),
            (
                &ins,
                link(&format!("{field}{others}")),
                link(&format!("{field}{others}")),
            ),
            (
                &ins,
                link(&format!("{anchor}{field}")),
                link(&format!("{anchor}{field}")),
            ),
            (&ins, nested.clone(), nested.clone()),
            (
                &mark("del", &stamp(3, "Ada", TIME)),
                field.clone(),
                field.clone(),
            ),
            (
                &mark("ins", &stamp(3, "Ada", "2026-01-02T00:00:00Z")),
                field.clone(),
                field.clone(),
            ),
            (
                &(ins.clone() + &mark("del", &other)),
                field.clone(),
                field.clone(),
            ),
        ] {
            let source = whole(marks, &held);
            assert_eq!(left(&source, true), whole("", &stays), "{source}");
            assert_eq!(left(&source, false), whole("", &held), "{source}");
        }
        let undated = within("ins", &stamp(4, "Ada", ""), FIELD);
        let source = whole(&mark("ins", &stamp(3, "Ada", "")), &undated);
        assert_eq!(left(&source, true), whole("", &undated));
        let format = FIELD.replace(
            "<w:r><w:t>",
            r#"<w:r><w:rPr><w:rPrChange w:id="6" w:author="Bo" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>"#,
        );
        assert_ne!(format, FIELD);
        let formatted = within("ins", &own, &format);
        assert_eq!(left(&whole(&ins, &formatted), true), whole("", &formatted));
        let range = |end: &str| {
            let author = r#"w:author="Bo" w:date="2026-01-01T00:00:00Z""#;
            let start = format!(r#"<w:customXmlInsRangeStart w:id="6" {author}/>"#);
            let start = if end.is_empty() { start } else { String::new() };
            let result = format!(r#"{start}<w:r><w:t>"#);
            let end = r#"</w:t></w:r><w:customXmlInsRangeEnd w:id="6"/>"#;
            FIELD
                .replacen("<w:r><w:t>", &result, 1)
                .replacen("</w:t></w:r>", end, 1)
        };
        for field in [range(""), range("alone")] {
            assert_ne!(field, FIELD);
            let ranged = within("ins", &own, &field);
            assert_eq!(left(&whole(&ins, &ranged), true), whole("", &ranged));
        }
    }

    #[test]
    fn the_change_of_a_mark_is_told_with_the_numbers_of_the_rest_of_it() {
        let time = r#"w:author="Ada" w:date="2026-01-01T00:00:00Z""#;
        let line = |marks: &str, inner: &str| {
            format!("<w:body><w:p><w:pPr><w:rPr>{marks}</w:rPr></w:pPr>{inner}</w:p></w:body>")
        };
        let ins = |id: u32| format!(r#"<w:ins w:id="{id}" {time}>{FIELD}</w:ins>"#);
        let mark = format!(r#"<w:ins w:id="3" {time}/>"#);
        let read = |xml: &str| {
            let lines = crate::paragraph_identity::paragraph_occurrences(xml).unwrap();
            change_of_mark(xml, &lines[0])
        };
        let xml = line(&mark, &format!("{}{}", ins(4), link(&ins(5))));
        let bound = |inner: &str| format!(r#"<w:body xmlns:w="{}">{inner}</w:body>"#, WORD[0]);
        let told = read(&xml).unwrap();
        assert_eq!((told.deletion, told.stamp.0.as_str()), (false, "3"));
        assert_eq!(told.numbers, [4, 5]);
        let same = line(&mark, &format!("{}{}", ins(3), ins(4)));
        assert_eq!(read(&same).unwrap().numbers, [4]);
        assert_eq!(change_numbers(&bound(&xml)), Some(vec![3, 4, 5]));
        for (count, other) in [
            (1, r#"<w:rPrChange w:id="4" w:author="Bo"/>"#),
            (1, r#"<w:del w:id="4"/>"#),
            (1, "<w:ins\n w:author='Bo'\tw:id = '4'/>"),
            (
                1,
                r#"<w:cellIns w:id="04" w:author="Bo" xmlns:id="urn:x"/>"#,
            ),
            (
                1,
                r#"<w:customXmlInsRangeStart w:id="&#52;" w:author="Bo"/>"#,
            ),
            (0, r#"<w:bookmarkStart w:id="4" w:name="author"/>"#),
            (0, r#"<w:comment w:id="4" w:author="Bo"/>"#),
            (0, r#"<!-- <w:ins w:id="4" w:author="Bo"/> -->"#),
        ] {
            assert_eq!(
                change_numbers(&bound(other)),
                Some(vec![4; count]),
                "{other}"
            );
        }
        let renamed = format!(r#"<x:del xmlns:x="{}" x:id="4"/>"#, WORD[0]);
        let default = format!(r#"<del xmlns="{}"/>"#, WORD[1]);
        for unknown in [
            r#"<w:ins w:id="5" w:author="Bo"#,
            r#"<w:ins w:author="Bo"/>"#,
            r#"<w:ins w:id="five" w:author="Bo"/>"#,
            &renamed,
            &default,
        ] {
            assert_eq!(change_numbers(&bound(unknown)), None, "{unknown}");
        }
        assert_eq!(change_numbers("<!DOCTYPE svg><svg a=b>"), Some(Vec::new()));
        for other in [
            line(&mark, ""),
            line(&mark, FIELD),
            line("", &ins(4)),
            line(
                &mark.replace(" w:date=\"2026-01-01T00:00:00Z\"", ""),
                &ins(4),
            ),
            line(&mark, &ins(4)).replace("2026-01-01T00:00:00Z", ""),
            line(&mark, &ins(4)).replace("w:id=\"4\"", ""),
            line(&(mark.clone() + &mark.replace("ins", "del")), &ins(4)),
            line(
                &mark.replace("ins", "moveTo"),
                &ins(4).replace("w:ins", "w:moveTo"),
            ),
        ] {
            assert_eq!(read(&other), None, "{other}");
        }
    }

    #[test]
    fn no_second_end_for_a_field_that_begins_outside_the_change() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let begun = format!("{}{}{}", mark("begin"), mark("separate"), text("1"));
        let source = format!("{}{begun}{}", text("Page"), change("ins", &mark("end")));
        let now = format!("{}{begun}{}", text("XPage"), mark("end"));
        let written = [(Source(0), now.as_str(), 6)];
        let put = put_back((&source, 5), &[(0..5, Source(0), 1)], &written);
        assert_eq!(put, [None, None]);
    }

    #[test]
    fn a_whole_bookmark_comes_back_and_no_field_without_its_code() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let bookmark = r#"<w:bookmarkStart w:id="8" w:name="whole"/><w:bookmarkEnd w:id="8"/>"#;
        let held = change("ins", &format!("{FIELD}{bookmark}"));
        let line = |head: &str, held: &str| format!("{}{held}", text(head));
        let put = |source: &str, now: &str, width| {
            let written = [(Source(0), now, width + 1)];
            let [line, _] = put_back((source, width), &[(0..width, Source(0), 1)], &written);
            // Parts at one place of a text leave empty runs between them.
            line.map(|line| line.replace(&text(""), ""))
        };
        let whole = line("XHead", &held);
        assert_eq!(put(&line("Head", &held), &text("XHead"), 4), Some(whole));
        let code = "<w:r><w:instrText> DATE </w:instrText></w:r>";
        let field = |code: &str, inner: &str| {
            let [begin, separate, end] =
                ["begin", "separate", "end"].map(|kind| change("ins", &mark(kind)));
            format!("{begin}{code}{separate}{}{end}{inner}", text("May"))
        };
        // With its code plain, in a part of its own and beside a whole bookmark, but none of it with
        // half of one, which takes nothing else of the line along.
        let typed = |field: &str| Some(format!("{}{field}", text("X")));
        let start = r#"<w:bookmarkStart w:id="8" w:name="half"/>"#;
        let nested = |inner: &str| change("ins", &change("ins", inner));
        for code in [code, &nested(code), &nested(&format!("{code}{bookmark}"))] {
            let source = field(code, &held);
            assert_eq!(put(&source, &text("XMay"), 3), typed(&source), "{code}");
        }
        let half = field(&nested(&format!("{start}{code}")), &held);
        assert_eq!(put(&half, &text("XMay"), 3), Some(line("XMay", &held)));
        let inner = format!("{}{}", nested(code), nested(&format!("{start}{FIELD}")));
        assert_eq!(put(&field(&inner, ""), &text("XMay"), 3), None);
    }

    /// `{` begins a field, `|` separates it and `}` ends it, `=` is code, `_` a control that holds
    /// some, and `*` half a bookmark;
    /// `[ ]` stands for an insertion, `( )` for a deletion, and `< >` for one inside another.
    fn drawn(line: &str) -> String {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let ins = r#"<w:ins w:id="4" w:author="Ada">"#;
        let line = line.chars().map(|at| match at {
            '{' => mark("begin"),
            '|' => mark("separate"),
            '}' => mark("end"),
            '=' => "<w:r><w:instrText> = </w:instrText></w:r>".to_owned(),
            '*' => r#"<w:bookmarkStart w:id="8" w:name="half"/>"#.to_owned(),
            '_' => "<w:sdt><w:r><w:instrText> = </w:instrText></w:r></w:sdt>".to_owned(),
            '[' => ins.to_owned(),
            ']' => "</w:ins>".to_owned(),
            '(' => r#"<w:del w:id="6" w:author="Bob">"#.to_owned(),
            ')' => "</w:del>".to_owned(),
            '<' => ins.repeat(2),
            '>' => "</w:ins>".repeat(2),
            at => text(&at.to_string()),
        });
        line.collect()
    }

    #[test]
    fn a_field_in_several_parts_comes_back_as_it_stood_or_not_at_all() {
        let units = |line: &str| line.chars().filter(char::is_ascii_alphanumeric).count() as u32;
        let show = |line: &str| {
            let line: String = line.chars().filter(|at| !"{|}=*<>".contains(*at)).collect();
            line.replace("[]", "").replace("()", "")
        };
        // Its first and its last part in one line, as Word writes them, and an `X` typed in front of
        // it, behind it, and between its letters.
        for field in [
            "[{=][|][x][}]",
            "[{=]|[x][}]",
            "[{=|][x][}]",
            "[{][=][|][x][}]",
            "[{=]|[12][}]",
            "[{=][|][x](y)[}]",
            "[{=][|]x[}]",
            "[{=|]x[<=>}]",
            "[{={=|]1[}]<=>[|]2[}]",
            "[{=][{=][|1}][|][}]",
            "[{=]<=>[|x}]",
            "[{=][|]x}",
            "[{=][|][}]",
            "[{=]|[}]",
        ] {
            let inside = units(field);
            let source = format!("A{field}B");
            let shown = show(field);
            for (at, now, whole) in [
                (0, format!("XA{shown}B"), format!("XA{field}B")),
                (1, format!("AX{shown}B"), format!("AX{field}B")),
                (1 + inside, format!("A{shown}XB"), format!("A{field}XB")),
                (2 + inside, format!("A{shown}BX"), format!("A{field}BX")),
            ] {
                let runs = [(0..at, Source(0), 0), (at..2 + inside, Source(0), at + 1)];
                let runs: Vec<_> = runs.into_iter().filter(|run| !run.0.is_empty()).collect();
                let (source, now) = (drawn(&source), drawn(&now));
                let written = [(Source(0), &*now, 3 + inside)];
                let back = || put_back((&source, 2 + inside), &runs, &written);
                let [saved, _] = back();
                // Behind the letter in front where it shows nothing.
                let whole = match inside {
                    0 if at == 1 => format!("A{field}XB"),
                    _ => whole,
                };
                assert_eq!(saved, Some(drawn(&whole)), "{source} {at}");
                // One person alone keeps it too.
                let alone = crate::xml::with_fields_in_changes(true, back);
                assert_eq!(alone, [saved, None], "{source} {at}");
            }
        }
        // Something typed in what it shows stands in the field too.
        let typed = [(0..2, Source(0), 0), (2..4, Source(0), 3)];
        for (field, now) in [("[{=]|[1%2][}]", "[1]X[2]"), ("[{=]|1%2[}]", "1X2")] {
            let (source, now) = (format!("A{}B", field.replace('%', "")), format!("A{now}B"));
            let whole = format!("A{}B", field.replace("[1%2]", "[1]X[2]").replace('%', "X"));
            let (source, now) = (drawn(&source), drawn(&now));
            let back = || put_back((&source, 4), &typed, &[(Source(0), &*now, 5)]);
            for alone in [false, true] {
                let back = crate::xml::with_fields_in_changes(alone, back);
                assert_eq!(back, [Some(drawn(&whole)), None], "{field} {alone}");
            }
        }
        // Not between what two fields of it show, where the code of one may stand.
        let nested = drawn("A[{=][{={=|]1[}]<=>[|]2[}][|]3[}]B");
        let runs = [(0..2, Source(0), 0), (2..5, Source(0), 3)];
        let now = drawn("A1X23B");
        let back = || put_back((&nested, 5), &runs, &[(Source(0), &*now, 6)]);
        for alone in [false, true] {
            let back = crate::xml::with_fields_in_changes(alone, back);
            assert_eq!(back, [None, None], "{alone}");
        }
        // Something typed between it and words in a change with one of its marks stays out of it.
        for (source, units, at, now, whole) in [
            ("A[x{=]|[12][}]B", 5, 2, "A[x]X[12]B", "A[x]X[{=]|[12][}]B"),
            ("A[{=]|12[}y]B", 5, 3, "A12X[y]B", "A[{=]|12[}]X[y]B"),
            ("A[x{=]|[}y]B", 4, 2, "A[x]X[y]B", "A[x]X[{=]|[}y]B"),
        ] {
            let (source, now) = (drawn(source), drawn(now));
            let runs = [(0..at, Source(0), 0), (at..units, Source(0), at + 1)];
            let back = || put_back((&source, units), &runs, &[(Source(0), &*now, units + 1)]);
            for alone in [false, true] {
                let back = crate::xml::with_fields_in_changes(alone, back);
                assert_eq!(back, [Some(drawn(whole)), None], "{whole} {alone}");
            }
        }
        let cut = [
            (Source(0), &*drawn("A[x]"), 2),
            (Inserted(0), &*drawn("[12]B"), 3),
        ];
        let runs = [(0..2, Source(0), 0), (2..5, Inserted(0), 0)];
        let source = drawn("A[x{=]|[12][}]B");
        let back = || put_back((&source, 5), &runs, &cut);
        for alone in [false, true] {
            let back = crate::xml::with_fields_in_changes(alone, back);
            assert_eq!(back, [None, Some(drawn("[{=]|[12][}]B"))], "{alone}");
        }
        // One person alone is shown a field whole that begins in another one of the same change.
        for (source, now) in [
            ("A[{=|{=|7][}}]B", "XA[7]B"),
            ("A[{=|{=|7][8][}}]B", "XA[78]B"),
        ] {
            let width = units(source);
            let (source, now) = (drawn(source), drawn(now));
            let back = crate::xml::with_fields_in_changes(true, || {
                let written = [(Source(0), &*now, width + 1)];
                put_back((&source, width), &[(0..width, Source(0), 1)], &written)
            });
            assert_eq!(back, [None, None], "{source}");
        }
        let joined = drawn("A[{=][{=|7}|][1}]B").replacen(
            &drawn("}|"),
            r#"<w:r><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="separate"/></w:r>"#,
            1,
        );
        let back = crate::xml::with_fields_in_changes(true, || {
            let now = drawn("XA[71]B");
            put_back(
                (&joined, 4),
                &[(0..4, Source(0), 1)],
                &[(Source(0), &*now, 5)],
            )
        });
        assert_eq!(back, [None, None]);
        // The end of a field of another line behind one of this line takes nothing along.
        let (source, now) = (drawn("A[{=]|[7}}]B"), drawn("XA[7]B"));
        let back = || {
            put_back(
                (&source, 3),
                &[(0..3, Source(0), 1)],
                &[(Source(0), &*now, 4)],
            )
        };
        for alone in [false, true] {
            let back = crate::xml::with_fields_in_changes(alone, back);
            assert_eq!(back, [Some(drawn("XA[{=]|[7}]B")), None], "{alone}");
        }
        // One letter of two deleted, its change decided, and that of a letter beside it alone.
        for (source, runs, now, saved) in [
            (
                "A[{=]|[12][}]B",
                vec![(0..1, 0), (2..4, 1)],
                "A[2]B",
                "A[{=]|[2][}]B",
            ),
            ("A[{=][|][x][}]B", vec![(0..3, 0)], "AxB", "A{=|x}B"),
            ("[A{=][|x}B]", vec![(0..3, 0)], "A[xB]", "A[{=][|x}B]"),
        ] {
            let runs: Vec<_> = (runs.into_iter())
                .map(|(units, at)| (units, Source(0), at))
                .collect();
            let written = [(Source(0), &*drawn(now), units(now))];
            let line = drawn(source);
            let back = || put_back((&line, units(source)), &runs, &written);
            for alone in [false, true] {
                let put = crate::xml::with_fields_in_changes(alone, back);
                assert_eq!(put, [Some(drawn(saved)), None], "{source} {now} {alone}");
            }
        }
        // The last of them in the changes of two days, where the letter stands in the other one.
        let ins = r#"<w:ins w:id="4" w:author="Ada">"#;
        let dated = ins.replace('>', r#" w:date="2026-01-02T00:00:00Z">"#);
        let two = |line: &str| {
            let line = drawn(line);
            let (ahead, behind) = line.rsplit_once(ins).unwrap();
            format!("{ahead}{dated}{behind}")
        };
        let source = two("[A{=][|x}B]");
        let written = [(Source(0), &*two("A[xB]"), 3)];
        let back = || put_back((&source, 3), &[(0..3, Source(0), 0)], &written);
        for alone in [false, true] {
            let put = crate::xml::with_fields_in_changes(alone, back);
            assert_eq!(put, [None, None], "{alone}");
        }
        // All of what it shows deleted, half of it decided, a letter in a new change, half a
        // bookmark, code in a control, and a part of it in another line.
        for (source, runs, now) in [
            ("A[{=]|[1][}]B", vec![(0..1, 0), (2..3, 1)], "AB"),
            ("A({=|)(xy)(})B", vec![(0..4, 0)], "A(x)yB"),
            ("A[{=][|][x][}]B", vec![(0..3, 0)], "A[(x)]B"),
            ("A[{=*]|[x][}]B", vec![(0..3, 0)], "A[x]B"),
            ("A[{]_[|x}]B", vec![(0..4, 0)], "A_[x]B"),
            ("A[{=]", vec![(0..1, 1)], "XA"),
            ("A[{=]<=>", vec![(0..1, 1)], "XA"),
            ("<=>[|]x[}]B", vec![(0..2, 1)], "XxB"),
            ("[|][x][}]B", vec![(0..2, 1)], "X[x]B"),
            ("[}]B", vec![(0..1, 1)], "XB"),
            ("<=>", vec![], "X"),
        ] {
            let runs: Vec<_> = (runs.into_iter())
                .map(|(units, at)| (units, Source(0), at))
                .collect();
            let width = |line: &str| units(line) + u32::from(line.contains('_'));
            let written = [(Source(0), &*drawn(now), width(now))];
            let line = drawn(source);
            let back = || put_back((&line, width(source)), &runs, &written);
            for alone in [false, true] {
                let put = crate::xml::with_fields_in_changes(alone, back);
                assert_eq!(put, [None, None], "{source} {now} {alone}");
            }
        }
        // What stands whole beside a part of another field.
        let written = [(Source(0), &*drawn("XAB"), 3)];
        let source = drawn("A[{=|}]B[{=]");
        let put = put_back((&source, 2), &[(0..2, Source(0), 1)], &written);
        assert_eq!(put, [Some(drawn("XA[{=|}]B")), None]);
        // Enter in front of it takes it along.
        let cut = [
            (Source(0), &*drawn("A"), 1),
            (Inserted(0), &*drawn("[x]B"), 2),
        ];
        let runs = [(0..1, Source(0), 0), (1..3, Inserted(0), 0)];
        let put = put_back((&drawn("A[{=]|[x][}]B"), 3), &runs, &cut);
        assert_eq!(put, [None, Some(drawn("[{=]|[x][}]B"))]);
    }

    #[test]
    fn a_part_inside_a_field_around_the_change_stays_out() {
        let mark = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let code = "<w:r><w:instrText> IF </w:instrText></w:r>";
        let field = |inner: &str| format!("{}{code}{inner}{}", mark("begin"), mark("end"));
        let held = change("ins", FIELD);
        let shown = field(&format!("{}{}", mark("separate"), text("1")));
        for inner in [
            format!("{}{}", change("ins", &mark("separate")), text("1")),
            format!("{held}{}{}", mark("separate"), text("1")),
            format!("{}{held}{}", mark("separate"), text("1")),
        ] {
            let end = format!("{}{held}", text("."));
            let source = format!("{}{}{end}", text("Page"), field(&inner));
            let now = |held: &str| format!("{}{shown}{}{held}", text("XPage"), text("."));
            let written = [(Source(0), &*now(""), 7)];
            let put = put_back((&source, 6), &[(0..6, Source(0), 1)], &written);
            assert_eq!(put, [Some(now(&held)), None], "{inner}");
        }
    }

    #[test]
    fn goes_with_its_neighbour_where_only_some_of_a_change_was_decided() {
        let ins = |inner: &str| change("ins", inner);
        let line = |parts: &[&str]| parts.concat();
        let [a, b, c, x] = ["A", "B", "C", "x"].map(text);
        type Units<'a> = &'a [(Range<u32>, u32)];
        let all: Units<'_> = &[(0..2, 0)];
        let deleted: Units<'_> = &[(0..1, 0), (2..3, 1)];
        let typed: Units<'_> = &[(0..1, 0), (2..3, 2)];
        for (source, width, left, now, whole) in [
            // The first letter of an insertion accepted alone.
            (
                ins(&line(&[FIELD, &a, &b])),
                2,
                all,
                line(&[&a, &ins(&b)]),
                line(&[FIELD, &a, &ins(&b)]),
            ),
            // Beside another insertion of the same person and time.
            (
                line(&[&ins(&a), &ins(&line(&[FIELD, &b]))]),
                2,
                all,
                line(&[&ins(&a), &b]),
                line(&[&ins(&a), FIELD, &b]),
            ),
            // The letter behind it deleted: into what is left of its insertion, or ahead of what was
            // typed between.
            (
                line(&[&a, &ins(&line(&[FIELD, &b, &c]))]),
                3,
                deleted,
                line(&[&a, &ins(&c)]),
                line(&[&a, &ins(&line(&[FIELD, &c]))]),
            ),
            (
                line(&[&a, &ins(&line(&[FIELD, &b, &c]))]),
                3,
                typed,
                line(&[&text("Ax"), &ins(&c)]),
                line(&[&a, &ins(FIELD), &x, &ins(&c)]),
            ),
        ] {
            let runs: Vec<_> = (left.iter())
                .map(|(units, at)| (units.clone(), Source(0), *at))
                .collect();
            let units = left.iter().map(|(units, at)| at + units.len() as u32).max();
            let written = [(Source(0), now.as_str(), units.unwrap())];
            let put = put_back((&source, width), &runs, &written);
            assert_eq!(put[0].as_deref(), Some(whole.as_str()), "{source} -> {now}");
        }
    }

    #[test]
    fn goes_beside_the_letters_it_stood_between_never_beside_the_same_words() {
        let held = change("ins", FIELD);
        let source = format!("{}{held}{}", text("no "), text("no "));
        for (runs, now, whole) in [
            (
                vec![(3..6, Source(0), 0)],
                text("no no "),
                Some(format!("{held}{}", text("no no "))),
            ),
            (
                vec![(0..3, Source(0), 3)],
                text("no no "),
                Some(format!("{}{held}", text("no no "))),
            ),
            (
                vec![(0..3, Source(0), 0), (3..6, Source(0), 3)],
                text("no no "),
                Some(source.clone()),
            ),
            (
                vec![(0..2, Source(0), 0), (4..6, Source(0), 2)],
                text("noo no"),
                None,
            ),
            (vec![], text("no no "), None),
        ] {
            assert_eq!(
                put_back((&source, 6), &runs, &[(Source(0), &now, 6)]),
                [whole, None]
            );
        }
    }

    #[test]
    fn goes_with_the_letter_in_front_when_its_line_is_cut() {
        let held = change("ins", FIELD);
        let source = format!("{}{held}{}", text("Head "), text(" tail"));
        for (cut, first, second) in [
            (
                2,
                text("He"),
                format!("{}{held}{}", text("ad "), text(" tail")),
            ),
            (5, format!("{}{held}", text("Head ")), text(" tail")),
            (
                7,
                format!("{}{held}{}", text("Head "), text(" t")),
                text("ail"),
            ),
        ] {
            let bare = |line: &str| line.replace(&held, "");
            let lines = [
                (Source(0), bare(&first), cut),
                (Inserted(0), bare(&second), 10 - cut),
            ];
            let written: Vec<_> = (lines.iter())
                .map(|(at, xml, width)| (*at, xml.as_str(), *width))
                .collect();
            let runs = [(0..cut, Source(0), 0), (cut..10, Inserted(0), 0)];
            let expected = [&first, &second].map(|line| line.contains(&held).then(|| line.clone()));
            assert_eq!(put_back((&source, 10), &runs, &written), expected, "{cut}");
        }
    }

    #[test]
    fn stays_at_the_edge_of_its_line_while_a_letter_of_it_is_left() {
        let held = link(&change("ins", &text("new")));
        let (front, back) = (
            format!("{held}{}", text("tail")),
            format!("{}{held}", text("Head")),
        );
        for (source, runs, now, whole) in [
            (
                &front,
                vec![(1..4, Source(0), 1)],
                text("Xail"),
                Some(format!("{held}{}", text("Xail"))),
            ),
            (
                &back,
                vec![(0..3, Source(0), 0)],
                text("HeaX"),
                Some(format!("{}{held}", text("HeaX"))),
            ),
            (&front, vec![], text("Next"), None),
            (&back, vec![], text("Next"), None),
        ] {
            assert_eq!(
                put_back((source, 4), &runs, &[(Source(0), &now, 4)]),
                [whole, None]
            );
        }
    }

    #[test]
    fn stays_out_of_a_joined_line_where_what_it_stood_beside_is_gone() {
        let held = link(&change("ins", &text("new")));
        let (front, back) = (
            format!("{held}{}", text("CD")),
            format!("{}{held}", text("AB")),
        );
        let left = [(1..2, Source(0), 1)];
        let first = [(0..1, Source(0), 0)];
        let line = [(Source(0), &*text("AD"), 2)];
        for (source, runs, joined, whole) in [
            (&back, &first, [false, true], None),
            (&back, &first, [true, false], Some(text("AD") + &held)),
            (&front, &left, [true, false], None),
            (
                &front,
                &left,
                [false, true],
                Some(format!("{held}{}", text("AD"))),
            ),
        ] {
            let put = put_back_joined((source, 2), runs, &line, joined);
            assert_eq!(put, [whole, None], "{joined:?}");
        }
    }

    #[test]
    fn a_line_nests_when_each_element_ends_inside_the_one_around_it() {
        for (line, whole) in [
            ("<w:p><w:ins><w:r/></w:ins><w:del></w:del></w:p>", true),
            (
                "<w:p><w:ins><w:hyperlink></w:ins></w:hyperlink></w:p>",
                false,
            ),
            ("<w:p><w:ins></w:p>", false),
            ("<w:p></w:ins></w:p>", false),
            ("<w:p></w:p></w:p>", false),
        ] {
            assert_eq!(nests(line), whole, "{line}");
        }
    }

    #[test]
    fn stays_out_where_its_parts_would_change_places() {
        let held = change("ins", FIELD);
        let source = format!("{}{held}{}{held}", text("A"), text("B"));
        let line = [(Source(0), &*text("AB"), 2)];
        let whole = format!("{}{held}{}{held}", text("A"), text("B"));
        let runs = [(0..2, Source(0), 0)];
        assert_eq!(put_back((&source, 2), &runs, &line), [Some(whole), None]);
        let turned = [(0..1, Source(0), 1), (1..2, Source(0), 0)];
        assert_eq!(put_back((&source, 2), &turned, &line), [None, None]);
    }

    #[test]
    fn a_line_that_shows_nothing_keeps_it_as_long_as_the_line_is_there() {
        let held = link(&change("ins", &text("new")));
        for (now, width) in [(String::new(), 0), (text("X"), 1)] {
            assert_eq!(
                put_back((&held, 0), &[], &[(Source(0), &now, width)]),
                [Some(format!("{now}{held}")), None]
            );
        }
        assert_eq!(
            put_back((&held, 0), &[], &[(Inserted(0), "", 0)]),
            [None, None]
        );
        // In a change that holds a page break beside it.
        let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
        for held in [FIELD, &change("ins", &text("new"))] {
            let source = change("del", &format!("{page}{held}"));
            let put = put_back((&source, 0), &[], &[(Source(0), &text("X"), 1)]);
            assert_eq!(put, [None, None], "{source}");
        }
    }

    #[test]
    fn a_part_with_a_mark_that_may_stand_elsewhere_stays_out() {
        for mark in [
            r#"<w:r><w:br w:type="page"/></w:r>"#,
            r#"<w:r><w:commentReference w:id="3"/></w:r>"#,
            r#"<w:permEnd w:id="7"/>"#,
            r#"<w:moveToRangeEnd w:id="9"/>"#,
            "<w:r><w:footnoteRef/></w:r>",
            "<w:r><w:endnoteRef/></w:r>",
            r#"<w:bookmarkStart w:id="8" w:name="half"/>"#,
            r#"<w:bookmarkEnd w:id="8"/>"#,
        ] {
            let held = change("ins", &change("del", &format!("{}{mark}", text("x"))));
            let source = format!("{}{held}", text("Head"));
            let now = text("XHead");
            assert_eq!(
                put_back(
                    (&source, 4),
                    &[(0..4, Source(0), 1)],
                    &[(Source(0), &now, 5)]
                ),
                [None, None],
                "{mark}"
            );
        }
    }

    #[test]
    fn follows_the_decision_about_its_change() {
        let known = |inner: &str| format!("{}{inner}{}", text("see "), text(" there"));
        let all = [(0..10, Source(0), 0)];
        let shown = known("");
        for source in [
            change("ins", &known(FIELD)),
            change("del", &known(FIELD).replace("w:t", "w:delText")),
        ] {
            assert_eq!(
                put_back((&source, 10), &all, &[(Source(0), &shown, 10)]),
                [Some(known(FIELD)), None]
            );
        }
        let source = format!("{}{}", text("Head"), change("ins", &known(FIELD)));
        let head = text("Head");
        assert_eq!(
            put_back(
                (&source, 14),
                &[(0..4, Source(0), 0)],
                &[(Source(0), &head, 4)]
            ),
            [None, None]
        );
    }

    #[test]
    fn cuts_a_run_the_writer_joined_and_counts_as_the_shared_document_does() {
        let held = change("ins", FIELD);
        let source = format!("{}{held}{}", text("A&amp;\u{1F600}"), text(" tail"));
        let now = format!(
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>{}</w:t></w:r>"#,
            "A&amp;\u{1F600} tail"
        );
        let part = |value: &str| {
            format!(r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{value}</w:t></w:r>"#)
        };
        let whole = format!("{}{held}{}", part("A&amp;\u{1F600}"), part(" tail"));
        for (width, expected) in [(9, Some(whole)), (8, None)] {
            assert_eq!(
                put_back(
                    (&source, width),
                    &[(0..9, Source(0), 0)],
                    &[(Source(0), &now, 9)]
                ),
                [expected, None]
            );
        }
    }
}
