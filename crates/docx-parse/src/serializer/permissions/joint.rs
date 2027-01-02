//! The permission markers of paragraphs somebody joined.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;

use crate::paragraph_identity::{ParagraphOccurrence, Tag, attribute, tags};
use crate::serializer::context::RecordedParagraphs;
use crate::serializer::paragraph_ids::{
    S13SplicedPart, S13StayedRun, S13StayedUnits, S13WrittenParagraph,
};
use crate::serializer::splice::paragraph_span;
use crate::serializer::unread::restore::Line;

use super::MARKERS;
use super::by_letter::{Marker, cut, markers, opened_line};

struct Mark<'x> {
    range: Range<usize>,
    start: bool,
    id: &'x str,
}

/// The markers right behind a paragraph, with only other empty elements between, and where the next
/// one begins when it follows right behind them.
struct Gap<'x> {
    ahead: Range<usize>,
    marks: Vec<Mark<'x>>,
    behind: Option<usize>,
}

struct Source<'x> {
    xml: &'x str,
    occurrences: Vec<ParagraphOccurrence>,
    gaps: Vec<Gap<'x>>,
    /// The start and the end with an ID that not more than one range has.
    ranges: BTreeMap<&'x str, [Option<Mark<'x>>; 2]>,
    lines: HashMap<u32, &'x S13StayedUnits>,
    /// What is left of which paragraphs, by the written one it stands in.
    held: HashMap<S13WrittenParagraph, Vec<&'x S13StayedUnits>>,
    removed: HashSet<u32>,
}

/// A written part and one of its paragraphs, by its place among those outside any other.
struct Written<'x> {
    xml: &'x str,
    gaps: &'x [Gap<'x>],
    place: usize,
    placed: &'x Placed<'x>,
}

/// What a written part holds: the last place of each marker, by what it is and its ID.
type Placed<'x> = HashMap<(bool, &'x str), Range<usize>>;

impl Written<'_> {
    /// Where the end with the ID `id` stands behind the paragraph.
    fn end_behind<'a>(&'a self, id: &'a str) -> Option<&'a Range<usize>> {
        let end = self.placed.get(&(false, id));
        end.filter(|end| end.start >= self.gaps[self.place].ahead.end)
    }
}

/// `written`, a part that keeps what stands between the paragraphs of `source`, with the markers of
/// paragraphs somebody joined where Word has them: those that stood between two of them at the joint,
/// right ahead of the first character left of those that stood behind them, and one in a line on its
/// side of the characters it stood beside. `part` says which paragraphs were joined and where their
/// characters are, and `recorded` which of them a written one is. An end only ever moves toward the
/// front, and never ahead of a start with its ID, and a start toward the back, never behind its end. A
/// start between two paragraphs goes along with an end beside it, when its own end has a known place.
/// A marker of a joined paragraph that `written` is without comes back where its characters are, when
/// the other one of its range has a known place. A place is known where no character stands that
/// `part` does not know. In a paragraph where a range cannot come back, no other one is taken from
/// its characters: nothing moves. `None` where nothing moves at all.
pub(crate) fn marks_at_joints(
    source: &str,
    part: &S13SplicedPart,
    recorded: &RecordedParagraphs,
    written: &str,
) -> Option<String> {
    let stayed = &part.stayed[..];
    let joined = |line: &&S13StayedUnits| line.joined_ahead || line.joined_behind;
    if !stayed.iter().any(|line| joined(&line)) || !source.contains(MARKERS[1]) {
        return None;
    }
    // By its ID, each written paragraph a joined one goes on in.
    let mut names: HashMap<&str, Option<S13WrittenParagraph>> = HashMap::new();
    for run in (stayed.iter().filter(joined)).flat_map(|line| &line.runs) {
        let xml = match run.paragraph {
            S13WrittenParagraph::Source(ordinal) => recorded.written.get(&ordinal),
            S13WrittenParagraph::Inserted(index) => recorded.inserted.get(index as usize),
        };
        if let Some(id) = xml.and_then(|xml| paragraph_id(xml)) {
            let named = names.entry(id).or_insert(Some(run.paragraph));
            *named = named.filter(|named| *named == run.paragraph);
        }
    }
    let source = Source::new(source, part)?;
    let mut output = String::with_capacity(written.len() + 64);
    let mut cursor = 0;
    let written_tags = tags(written)?;
    let marks = written_tags.iter().filter_map(|tag| mark(written, tag));
    let placed: Placed<'_> = marks
        .map(|mark| ((mark.start, mark.id), mark.range))
        .collect();
    let gone = |mark: &Mark<'_>| !placed.contains_key(&(mark.start, mark.id));
    // By the written paragraph their characters are in, the ranges that lack a marker.
    let mut lost: HashMap<S13WrittenParagraph, Vec<[&Mark<'_>; 2]>> = HashMap::new();
    for range in source.ranges.values() {
        let [Some(start), Some(end)] = range else {
            continue;
        };
        let mut owners = [start, end].map(|mark| source.went_to(mark).filter(|_| gone(mark)));
        if owners[0] == owners[1] {
            owners[1] = None;
        }
        for own in owners.into_iter().flatten() {
            lost.entry(own).or_default().push([start, end]);
        }
    }
    let gaps = gaps(written, &written_tags);
    for (place, gap) in gaps.iter().enumerate() {
        let own = paragraph_id(&written[gap.ahead.clone()]).and_then(|id| *names.get(id)?);
        let moved = own.and_then(|own| {
            let lost = lost.get(&own).map_or(&[][..], Vec::as_slice);
            let written = Written {
                xml: written,
                gaps: &gaps,
                place,
                placed: &placed,
            };
            source.joined(&written, own, lost)
        });
        let Some((paragraph, moved)) = moved else {
            continue;
        };
        output.push_str(&written[cursor..gap.ahead.start]);
        output.push_str(&paragraph);
        cursor = gap.ahead.end;
        for mark in moved {
            output.push_str(&written[cursor..mark.start]);
            cursor = mark.end;
        }
    }
    output.push_str(&written[cursor..]);
    (cursor > 0).then_some(output)
}

fn mark<'x>(xml: &'x str, tag: &Tag<'_>) -> Option<Mark<'x>> {
    (!tag.end && MARKERS.contains(&tag.name)).then(|| Mark {
        range: tag.range.clone(),
        start: tag.name == MARKERS[0],
        id: attribute(tag, "w:id").map_or("", |id| &xml[id]),
    })
}

fn gaps<'x>(xml: &'x str, tags: &[Tag<'_>]) -> Vec<Gap<'x>> {
    let mut gaps: Vec<Gap<'x>> = Vec::new();
    let (mut depth, mut start) = (0usize, 0);
    let mut open = false;
    for tag in tags {
        let paragraph = tag.name == "w:p";
        if paragraph && tag.end {
            depth = depth.saturating_sub(1);
        }
        if depth > 0 {
            depth += usize::from(paragraph && !tag.end && !tag.empty);
            continue;
        }
        if paragraph && !tag.end {
            start = tag.range.start;
            if let Some(gap) = gaps.last_mut().filter(|_| open) {
                gap.behind = Some(start);
            }
            depth = usize::from(!tag.empty);
        }
        if paragraph && (tag.end || tag.empty) {
            gaps.push(Gap {
                ahead: start..tag.range.end,
                marks: Vec::new(),
                behind: None,
            });
            open = true;
        } else if !tag.empty {
            open = false;
        } else if let (true, Some(mark)) = (open, mark(xml, tag)) {
            if let Some(gap) = gaps.last_mut() {
                gap.marks.push(mark);
            }
        }
    }
    gaps
}

/// The place right behind the properties of the paragraph that `tags` are of.
fn front(tags: &[Tag<'_>]) -> Option<usize> {
    let (mut at, mut open) = (tags.first()?.range.end, 0usize);
    for tag in tags.iter().skip(1) {
        if tag.name == "w:pPr" {
            open = match tag.end {
                true => open.checked_sub(1)?,
                false => open + usize::from(!tag.empty),
            };
            at = tag.range.end;
        } else if open == 0 {
            break;
        }
    }
    Some(at)
}

/// The ID of the paragraph `xml`.
fn paragraph_id(xml: &str) -> Option<&str> {
    let tag = &xml[..=xml.find('>')?];
    let tags = tags(tag)?;
    let mut attributes = tags.first()?.attributes.iter();
    let id = attributes.find(|(name, _)| name.rsplit(':').next() == Some("paraId"))?;
    Some(&xml[id.1.clone()])
}

impl<'x> Source<'x> {
    fn new(xml: &'x str, part: &'x S13SplicedPart) -> Option<Self> {
        let stayed = &part.stayed;
        let source_tags = tags(xml)?;
        let mut ranges: BTreeMap<&str, [Option<Mark<'_>>; 2]> = BTreeMap::new();
        let mut twice = Vec::new();
        for mark in source_tags.iter().filter_map(|tag| mark(xml, tag)) {
            let range = ranges.entry(mark.id).or_default();
            if let Some(other) = range[usize::from(!mark.start)].replace(mark) {
                twice.push(other.id);
            }
        }
        for id in twice {
            ranges.remove(id);
        }
        let paragraphs = (source_tags.iter()).filter(|tag| tag.name == "w:p" && !tag.end);
        let mut held: HashMap<S13WrittenParagraph, Vec<&S13StayedUnits>> = HashMap::new();
        for line in stayed {
            for run in &line.runs {
                let lines = held.entry(run.paragraph).or_default();
                if lines.last().is_none_or(|last| last.ordinal != line.ordinal) {
                    lines.push(line);
                }
            }
        }
        Some(Self {
            xml,
            occurrences: paragraphs
                .zip(0..)
                .map(|(tag, ordinal)| ParagraphOccurrence {
                    ordinal,
                    tag: tag.range.clone(),
                    para_id: None,
                    item_id: None,
                })
                .collect(),
            gaps: gaps(xml, &source_tags),
            ranges,
            lines: stayed.iter().map(|line| (line.ordinal, line)).collect(),
            held,
            removed: part.removed.iter().copied().collect(),
        })
    }

    fn mark(&self, start: bool, id: &str) -> Option<&Mark<'x>> {
        self.ranges.get(id)?[usize::from(!start)].as_ref()
    }

    /// The paragraph of `written`, which is `own`, with the markers of the paragraphs joined in it in
    /// their places, and which of those behind it these are. `lost` are the ranges with characters in
    /// it that `written` does not have both markers of.
    fn joined(
        &self,
        written: &Written<'_>,
        own: S13WrittenParagraph,
        lost: &[[&Mark<'_>; 2]],
    ) -> Option<(String, Vec<Range<usize>>)> {
        let gap = &written.gaps[written.place];
        let mut paragraph = written.xml[gap.ahead.clone()].to_owned();
        let mut changed = false;
        // The units a range does not hold any more.
        let mut bared: Vec<Range<u32>> = Vec::new();
        let back = |paragraph: &mut String| {
            let with = self.brought_back(paragraph, written, own, lost);
            with.map(|with| *paragraph = with).is_some()
        };
        if let Some((with, units)) = self.in_line(&paragraph, own) {
            (paragraph, bared, changed) = (with, units, true);
        }
        // Ends first: a start goes to the joint only when its end has a place.
        changed |= back(&mut paragraph);
        let mut moved = Vec::new();
        // The last joint first: a range can end at the next one.
        let mut stood: Vec<usize> = (gap.marks.iter())
            .filter_map(|mark| self.gap_of(self.mark(mark.start, mark.id)?))
            .collect();
        crate::sort::sort(&mut stood);
        stood.dedup();
        for stood in stood.into_iter().rev().map(|place| &self.gaps[place]) {
            let marks = (stood.marks.iter())
                .map(|mark| {
                    gap.marks
                        .iter()
                        .find(|now| (now.start, now.id) == (mark.start, mark.id))
                })
                .collect::<Option<Vec<_>>>();
            let Some(marks) = marks.filter(|marks| marks.iter().any(|mark| !mark.start)) else {
                continue;
            };
            let Some((with, marks, units)) = self.at_joint(stood, marks, &paragraph, written, own)
            else {
                continue;
            };
            (paragraph, changed) = (with, true);
            bared.push(units);
            moved.extend(marks.iter().map(|mark| mark.range.clone()));
            // A start whose end went to the joint now.
            back(&mut paragraph);
        }
        let shut = changed && self.shuts(&paragraph, written, own, &bared)?;
        crate::sort::sort_by_key(&mut moved, &|range| range.start);
        (changed && !shut).then_some((paragraph, moved))
    }

    /// Whether characters of a range stand in the units `bared` of `paragraph` that are not between
    /// its markers now: nobody could edit them any more.
    fn shuts(
        &self,
        paragraph: &str,
        written: &Written<'_>,
        own: S13WrittenParagraph,
        bared: &[Range<u32>],
    ) -> Option<bool> {
        let paragraph_tags = tags(paragraph)?;
        let (line, _) = opened_line(paragraph, &paragraph_tags)?;
        let runs = self.runs(own, &line)?;
        let inside = markers(paragraph, &paragraph_tags, &line)?;
        // Where a marker stands: in the paragraph, ahead of all of it or behind.
        let stands = |mark: &Mark<'_>| {
            let mut inside = inside.iter();
            let here = inside.find(|one| (one.start, one.id.as_str()) == (mark.start, mark.id));
            here.map(|here| here.unit).or_else(|| {
                let now = written.placed.get(&(mark.start, mark.id))?;
                Some(match now.start < written.gaps[written.place].ahead.start {
                    true => 0,
                    false => line.width,
                })
            })
        };
        // The paragraphs joined here, and those beside them of which nothing known is left.
        let lines = self.lines_in(own)?;
        let removed = |gap: &&Gap<'_>| self.is_removed(gap.ahead.start);
        let ahead = self.gaps[..lines.start].iter().rev().take_while(removed);
        let behind = self.gaps[lines.end..].iter().take_while(removed);
        let lines = lines.start - ahead.count()..lines.end + behind.count();
        let lines = self.gaps[lines.start].ahead.start..self.gaps[lines.end - 1].ahead.end;
        for range in self.ranges.values() {
            let [Some(start), Some(end)] = range else {
                continue;
            };
            if start.range.start >= lines.end && end.range.start >= lines.end
                || end.range.start <= lines.start
            {
                continue;
            }
            let (from, _) = self.sides(&runs, start.range.start)?;
            let (_, to) = self.sides(&runs, end.range.start)?;
            let held = match (stands(start), stands(end)) {
                (Some(start), Some(end)) => start..end.max(start),
                _ => 0..0,
            };
            let stood = from..to.unwrap_or(line.width);
            for units in bared {
                let units = units.start.max(stood.start)..units.end.min(stood.end);
                if units.start < units.end && !(held.start <= units.start && units.end <= held.end)
                {
                    return Some(true);
                }
            }
        }
        Some(false)
    }

    /// `paragraph`, which is `own`, with each end in it ahead of the characters that stood behind it
    /// and each start behind those that stood ahead of it, and the units these do not hold any more.
    /// `None` where they are.
    fn in_line(
        &self,
        paragraph: &str,
        own: S13WrittenParagraph,
    ) -> Option<(String, Vec<Range<u32>>)> {
        let mut moved: Option<String> = None;
        let mut bared = Vec::new();
        let paragraph_tags = tags(paragraph)?;
        for held in paragraph_tags.iter().filter_map(|tag| mark(paragraph, tag)) {
            let Some(mark) = self.mark(held.start, held.id) else {
                continue;
            };
            let paragraph = moved.as_deref().unwrap_or(paragraph);
            let paragraph_tags = tags(paragraph)?;
            let (line, _) = opened_line(paragraph, &paragraph_tags)?;
            let inside = markers(paragraph, &paragraph_tags, &line)?;
            let Some(now) =
                (inside.iter()).find(|now| (now.start, now.id.as_str()) == (mark.start, mark.id))
            else {
                continue;
            };
            let (last, first) = self.sides(&self.runs(own, &line)?, mark.range.start)?;
            let unit = match (mark.start, first) {
                (true, _) if now.unit < last => last,
                (false, Some(first)) if now.unit > first => first,
                _ => continue,
            };
            let (front, rest) = paragraph.split_at(now.at);
            let without = [front, &rest[now.xml.len()..]].concat();
            bared.push(unit.min(now.unit)..unit.max(now.unit));
            moved = Some(with_marks(&without, now.xml, mark.start, unit, &[mark.id])?);
        }
        Some((moved?, bared))
    }

    /// `paragraph` of `written`, which is `own`, with the markers of `lost` ranges that stood in the
    /// paragraphs joined in it. Each range only where both its markers have a place, and every character
    /// known between them stood in it.
    fn brought_back(
        &self,
        paragraph: &str,
        written: &Written<'_>,
        own: S13WrittenParagraph,
        lost: &[[&Mark<'_>; 2]],
    ) -> Option<String> {
        let mut with: Option<String> = None;
        for marks in lost {
            let paragraph = with.as_deref().unwrap_or(paragraph);
            let Some(units) = self.range(paragraph, written, own, *marks) else {
                continue;
            };
            let mut moved = paragraph.to_owned();
            for (mark, unit) in marks.iter().zip(units) {
                if let Some(unit) = unit {
                    let xml = &self.xml[mark.range.clone()];
                    moved = with_marks(&moved, xml, mark.start, unit, &[mark.id])?;
                }
            }
            with = Some(moved);
        }
        with
    }

    /// The units of `paragraph` the two `marks` of a range go ahead of, each that neither `paragraph`
    /// nor the written part has. `None` when both are there, and unless both have a known place, with
    /// characters of the range between them, no other ones, and nothing the model leaves out.
    fn range(
        &self,
        paragraph: &str,
        written: &Written<'_>,
        own: S13WrittenParagraph,
        marks: [&Mark<'_>; 2],
    ) -> Option<[Option<u32>; 2]> {
        let gap = &written.gaps[written.place];
        let here = |mark: &&Mark<'_>| self.stood_in(mark, own);
        marks.iter().any(here).then_some(())?;
        let paragraph_tags = tags(paragraph)?;
        let (line, left_out) = opened_line(paragraph, &paragraph_tags)?;
        let runs = self.runs(own, &line)?;
        let inside = markers(paragraph, &paragraph_tags, &line)?;
        let (_, first) = self.sides(&runs, marks[0].range.start)?;
        let (mut units, mut back) = ([0, line.width], [None; 2]);
        for (place, mark) in marks.into_iter().enumerate() {
            let (last, first) = self.sides(&runs, mark.range.start)?;
            let same = |one: &&Marker<'_>| (one.start, one.id.as_str()) == (mark.start, mark.id);
            let known = knows(&runs, last..first.unwrap_or(line.width));
            if let Some(here) = inside.iter().find(same) {
                known.then_some(())?;
                units[place] = here.unit;
                continue;
            }
            let Some(now) = written.placed.get(&(mark.start, mark.id)) else {
                (known && here(&mark)).then_some(())?;
                units[place] = last;
                back[place] = Some(last);
                continue;
            };
            if mark.start
                && gap.marks.iter().any(|one| one.range == *now)
                && self.at_closed_gap(mark)
            {
                // It goes to the joint when its end is there.
                units[place] = first?;
                continue;
            }
            let outside = match mark.start {
                true => now.end <= gap.ahead.start && last == 0,
                false => now.start >= gap.ahead.end && first.is_none(),
            };
            (outside && self.reaches(mark, now, written, own)).then_some(())?;
        }
        let whole = !holds_between(&line, &left_out, units[0]..units[1]);
        (back != [None; 2] && first? < units[1] && whole).then_some(back)
    }

    /// The paragraph outside any other that holds the place `at`.
    fn host(&self, at: usize) -> Option<&Gap<'x>> {
        let place = self.gaps.partition_point(|gap| gap.ahead.end <= at);
        self.gaps.get(place).filter(|gap| gap.ahead.start < at)
    }

    /// Which of the gaps `mark` stood in.
    fn gap_of(&self, mark: &Mark<'_>) -> Option<usize> {
        let at = mark.range.start;
        let place = (self.gaps.partition_point(|gap| gap.ahead.end <= at)).checked_sub(1)?;
        let mut marks = self.gaps[place].marks.iter();
        marks.any(|one| one.range.start == at).then_some(place)
    }

    /// The written paragraph that has all that is left of the one `mark` stood in.
    fn went_to(&self, mark: &Mark<'_>) -> Option<S13WrittenParagraph> {
        let line = self.line(self.host(mark.range.start)?.ahead.start)?;
        let own = line.runs.first()?.paragraph;
        (line.runs.iter().all(|run| run.paragraph == own)).then_some(own)
    }

    /// Whether what is left of the paragraph `mark` stood in is in `own` alone.
    fn stood_in(&self, mark: &Mark<'_>, own: S13WrittenParagraph) -> bool {
        self.went_to(mark) == Some(own)
    }

    fn at_closed_gap(&self, mark: &Mark<'_>) -> bool {
        let gap = self.gap_of(mark).map(|place| &self.gaps[place]);
        gap.is_some_and(|gap| self.closed(gap))
    }

    fn is_removed(&self, at: usize) -> bool {
        let place = self
            .occurrences
            .binary_search_by_key(&at, |one| one.tag.start);
        place.is_ok_and(|place| self.removed.contains(&self.occurrences[place].ordinal))
    }

    /// Whether the gap `mark` stood in can have been joined: one of two joined paragraphs is always
    /// gone, also where nobody knows what became of them.
    fn can_be_closed(&self, mark: &Mark<'_>) -> bool {
        let Some(gap) = self.gap_of(mark).map(|place| &self.gaps[place]) else {
            return false;
        };
        let beside = || [Some(gap.ahead.start), gap.behind].into_iter().flatten();
        let unknown = beside().all(|at| self.line(at).is_none());
        self.closed(gap) || unknown && beside().any(|at| self.is_removed(at))
    }

    /// From the first to the last of the paragraphs outside any other that something is left of in
    /// `own`, and the one it was written from.
    fn lines_in(&self, own: S13WrittenParagraph) -> Option<Range<usize>> {
        let source = match own {
            S13WrittenParagraph::Source(ordinal) => Some(ordinal),
            S13WrittenParagraph::Inserted(_) => None,
        };
        let held = self.held.get(&own).into_iter().flatten();
        let places = held
            .map(|line| line.ordinal)
            .chain(source)
            .filter_map(|ordinal| {
                let at = self.occurrences.get(ordinal as usize)?.tag.start;
                let place = self.gaps.partition_point(|gap| gap.ahead.end <= at);
                self.gaps.get(place).map(|_| place)
            });
        places.fold(None, |lines: Option<Range<usize>>, place| {
            let lines = lines.unwrap_or(place..place);
            Some(lines.start.min(place)..lines.end.max(place + 1))
        })
    }

    /// Whether nothing but what stood there stands between `own` and `mark`, which is at `now` outside
    /// it: every paragraph as it was, and none joined where it stood.
    fn reaches(
        &self,
        mark: &Mark<'_>,
        now: &Range<usize>,
        written: &Written<'_>,
        own: S13WrittenParagraph,
    ) -> bool {
        let Some(lines) = self.lines_in(own).filter(|_| !self.can_be_closed(mark)) else {
            return false;
        };
        let (stood, stands) = match mark.start {
            true => (&self.gaps[..lines.start], &written.gaps[..written.place]),
            false => (&self.gaps[lines.end..], &written.gaps[written.place + 1..]),
        };
        let between = |gap: &&Gap<'_>, at: usize| match mark.start {
            true => gap.ahead.end > at,
            false => gap.ahead.start < at,
        };
        // Its own tag can have a new ID.
        fn content<'a>(xml: &'a str, gap: &Gap<'_>) -> Option<&'a str> {
            let xml = &xml[gap.ahead.clone()];
            xml.find('>').map(|tag| &xml[tag..])
        }
        let at = mark.range.start;
        let stood =
            (stood.iter()).filter(|gap| between(gap, at) && !self.is_removed(gap.ahead.start));
        let stands = stands.iter().filter(|gap| between(gap, now.start));
        stood
            .map(|gap| content(self.xml, gap))
            .eq(stands.map(|gap| content(written.xml, gap)))
    }

    /// Whether the two paragraphs beside `gap` were joined.
    fn closed(&self, gap: &Gap<'_>) -> bool {
        let line = |at: usize| self.line(at);
        gap.behind.is_some_and(|behind| {
            line(gap.ahead.start).is_some_and(|line| line.joined_behind)
                || line(behind).is_some_and(|line| line.joined_ahead)
        })
    }

    fn line(&self, at: usize) -> Option<&'x S13StayedUnits> {
        let place = self
            .occurrences
            .binary_search_by_key(&at, |one| one.tag.start);
        let ordinal = self.occurrences[place.ok()?].ordinal;
        self.lines.get(&ordinal).copied()
    }

    /// `paragraph` of `written`, which is `own`, with those of `marks` at the joint that stood in the gap
    /// `stood`, these, and the units their ranges do not hold any more. A start without an end behind it
    /// opens nothing and stays. `None` where the two paragraphs were not joined in it, or where the
    /// place of one or of the end of a start is not known.
    fn at_joint<'g>(
        &self,
        stood: &Gap<'_>,
        mut marks: Vec<&'g Mark<'g>>,
        paragraph: &str,
        written: &Written<'_>,
        own: S13WrittenParagraph,
    ) -> Option<(String, Vec<&'g Mark<'g>>, Range<u32>)> {
        let once = |mark: &Mark<'_>| self.ranges.contains_key(mark.id);
        (self.closed(stood) && stood.marks.iter().all(once)).then_some(())?;
        let paragraph_tags = tags(paragraph)?;
        let (line, left_out) = opened_line(paragraph, &paragraph_tags)?;
        let runs = self.runs(own, &line)?;
        let (_, unit) = self.sides(&runs, stood.behind?)?;
        let unit = unit?;
        let inside = markers(paragraph, &paragraph_tags, &line)?;
        let end_in_line = |id: &str| inside.iter().find(|mark| !mark.start && mark.id == id);
        marks.retain(|mark| {
            !mark.start || end_in_line(mark.id).is_some() || written.end_behind(mark.id).is_some()
        });
        for start in marks.iter().filter(|mark| mark.start) {
            if marks.iter().any(|mark| !mark.start && mark.id == start.id) {
                continue;
            }
            let end = self.mark(false, start.id)?;
            let (last, outside) = self.sides(&runs, end.range.start)?;
            let until = match end_in_line(start.id) {
                // What is between the last character of its range and it can be anybody's.
                Some(end) => (knows(&runs, last..end.unit)).then_some(end.unit)?,
                None => (self.reaches(end, written.end_behind(start.id)?, written, own))
                    .then_some(line.width)?,
            };
            let inside = outside.is_none_or(|outside| outside >= until);
            (inside && !holds_between(&line, &left_out, unit..until)).then_some(())?;
        }
        let xml: String = (marks.iter().map(|mark| &written.xml[mark.range.clone()])).collect();
        let ends = marks.iter().filter(|mark| !mark.start);
        let ends: Vec<&str> = ends.map(|mark| mark.id).collect();
        let with = with_marks(paragraph, &xml, false, unit, &ends)?;
        Some((with, marks, unit..line.width))
    }

    /// Where the last character of `runs` that stood ahead of the place `at` in the source ends, and
    /// where the first one that stood behind it begins. `None` where they are not in this order.
    fn sides(&self, runs: &[(usize, &S13StayedRun)], at: usize) -> Option<(u32, Option<u32>)> {
        let (mut last, mut first) = (0, None::<u32>);
        for (paragraph, run) in runs {
            let width = run.to - run.from;
            let ahead = self.ahead(*paragraph, run, at)?;
            if ahead > 0 {
                last = last.max(run.at + ahead);
            }
            if ahead < width {
                let begins = run.at + ahead;
                first = Some(first.map_or(begins, |first| first.min(begins)));
            }
        }
        first
            .is_none_or(|first| last <= first)
            .then_some((last, first))
    }

    /// The units left in the written paragraph `own`, whose line is `line`, each run with the place its
    /// paragraph begins at. `None` where one of them does not stand there.
    fn runs(
        &self,
        own: S13WrittenParagraph,
        line: &Line<'_, '_>,
    ) -> Option<Vec<(usize, &S13StayedRun)>> {
        let mut runs = Vec::new();
        for stayed in self.held.get(&own)? {
            let here = stayed.runs.iter().filter(|run| run.paragraph == own);
            let occurrence = self.occurrences.get(stayed.ordinal as usize)?;
            let xml = &self.xml[paragraph_span(self.xml, occurrence)?];
            let xml_tags = tags(xml)?;
            let (opened, _) = opened_line(xml, &xml_tags)?;
            for run in here {
                let now = run.at..run.at + (run.to - run.from);
                let same = opened.shown(run.from..run.to).eq(line.shown(now));
                (same && run.width == line.width).then_some(())?;
                runs.push((occurrence.tag.start, run));
            }
        }
        Some(runs)
    }

    /// How many units of `run`, which is of the paragraph at `paragraph`, stood ahead of the place `at`,
    /// where a paragraph or a marker begins.
    fn ahead(&self, paragraph: usize, run: &S13StayedRun, at: usize) -> Option<u32> {
        let place = self
            .occurrences
            .binary_search_by_key(&paragraph, |one| one.tag.start);
        let span = paragraph_span(self.xml, &self.occurrences[place.ok()?])?;
        if at <= span.start || span.end <= at {
            return Some(if span.end <= at { run.to - run.from } else { 0 });
        }
        let xml = &self.xml[span.clone()];
        let xml_tags = tags(xml)?;
        let (line, _) = opened_line(xml, &xml_tags)?;
        let marks = markers(xml, &xml_tags, &line)?;
        let mark = marks.iter().find(|mark| mark.at == at - span.start)?;
        Some(mark.unit.clamp(run.from, run.to) - run.from)
    }
}

/// Whether `runs` tell where each of `units` is from.
fn knows(runs: &[(usize, &S13StayedRun)], units: Range<u32>) -> bool {
    let known = runs.iter().map(|(_, run)| {
        let until = (run.at + (run.to - run.from)).min(units.end);
        until.saturating_sub(run.at.max(units.start))
    });
    known.sum::<u32>() >= units.end.saturating_sub(units.start)
}

/// Whether one of the parts `left_out` of `line` stands among `units`, or beside them with no character
/// between: nobody can tell whose it is.
fn holds_between(line: &Line<'_, '_>, left_out: &[Range<usize>], units: Range<u32>) -> bool {
    let shown = || (line.pieces.iter().zip(&line.starts)).filter(|(piece, _)| piece.width > 0);
    let ahead = shown().rfind(|(_, start)| **start < units.start);
    let behind = shown().find(|(_, start)| **start >= units.end);
    left_out.iter().any(|part| {
        ahead.is_none_or(|(piece, _)| piece.span.end <= part.start)
            && behind.is_none_or(|(piece, _)| part.end <= piece.span.start)
    })
}

/// `paragraph` with the markers `xml` ahead of `unit`: ends of the ranges `ids`, never ahead of a start
/// of one, or a start, never behind its end.
fn with_marks(paragraph: &str, xml: &str, start: bool, unit: u32, ids: &[&str]) -> Option<String> {
    let paragraph_tags = tags(paragraph)?;
    let (line, _) = opened_line(paragraph, &paragraph_tags)?;
    let marker = Marker {
        xml,
        at: 0,
        id: String::new(),
        start,
        unit,
        rank: 0,
    };
    // What the model leaves out at the front stood behind an end.
    let (at, place) = match unit {
        0 => (front(&paragraph_tags)?, None),
        _ => {
            let place = cut(&line, &marker)?;
            (place.at, Some(place))
        }
    };
    let inside = markers(paragraph, &paragraph_tags, &line)?;
    let others =
        (inside.iter()).filter(|other| other.start != start && ids.contains(&other.id.as_str()));
    let bound = match start {
        true => others.map(|end| end.at).min().filter(|end| *end <= at),
        false => others
            .map(|start| start.at + start.xml.len())
            .max()
            .filter(|start| *start >= at),
    };
    let (ahead, rest) = paragraph.split_at(bound.unwrap_or(at));
    let Some(place) = place.filter(|_| bound.is_none()) else {
        return Some([ahead, xml, rest].concat());
    };
    let ahead = match place.space {
        Some(space) => {
            let (ahead, behind) = ahead.split_at(space);
            [ahead, r#" xml:space="preserve""#, behind].concat()
        }
        None => ahead.to_owned(),
    };
    Some([&ahead, &place.close, xml, &place.open, rest].concat())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::paragraph_identity::paragraph_occurrences;

    const MARKS: [(&str, &str); 4] = [
        (r#"<w:permStart w:id="1" w:edGrp="everyone"/>"#, "["),
        (r#"<w:permEnd w:id="1"/>"#, "]"),
        (r#"<w:permStart w:id="2" w:ed="ada"/>"#, "{"),
        (r#"<w:permEnd w:id="2"/>"#, "}"),
    ];

    /// Lines, each with its ID, text, and the markers of [`MARKS`] in it and behind it.
    fn part(lines: &[(u32, &str)], front: &str) -> String {
        let mut xml = front.to_owned();
        for (id, line) in lines {
            let text = line.trim_end_matches([']', '}', '[', '{']);
            let runs = text.split_inclusive(['[', ']', '{', '}']).map(|piece| {
                let text = piece.trim_end_matches(['[', ']', '{', '}']);
                let run = format!("<w:r><w:t>{text}</w:t></w:r>");
                [
                    if text.is_empty() { "" } else { &run },
                    &piece[text.len()..],
                ]
                .concat()
            });
            let runs: String = runs.collect();
            let behind = &line[text.len()..];
            xml.push_str(&format!(
                "<w:p w14:paraId=\"0000000{id}\">{runs}</w:p>{behind}"
            ));
        }
        let marks = MARKS.iter();
        marks.fold(xml, |xml, (tag, sign)| xml.replace(sign, tag))
    }

    fn shown(xml: &str) -> String {
        let xml = MARKS
            .iter()
            .fold(xml.to_owned(), |xml, (tag, sign)| xml.replace(tag, sign));
        let mut out = String::new();
        let mut tag = false;
        for letter in xml.replace("</w:p>", "|").chars() {
            match letter {
                '<' => tag = true,
                '>' => tag = false,
                _ if !tag => out.push(letter),
                _ => {}
            }
        }
        out
    }

    /// What is left of the source paragraph `ordinal`, `from..to` at `at` of the written one `own`.
    fn left(ordinal: u32, runs: &[(u32, u32, u32)], own: u32, width: u32) -> S13StayedUnits {
        S13StayedUnits {
            ordinal,
            width: 9,
            runs: (runs.iter())
                .map(|&(from, to, at)| S13StayedRun {
                    from,
                    to,
                    at,
                    width,
                    paragraph: S13WrittenParagraph::Source(own),
                })
                .collect(),
            joined_ahead: ordinal != own,
            ..S13StayedUnits::default()
        }
    }

    fn joint(source: &str, stayed: &[S13StayedUnits], written: &str) -> Option<String> {
        joint_without(source, stayed, &[], written)
    }

    /// The same where the paragraphs `gone` were removed too.
    fn joint_without(
        source: &str,
        stayed: &[S13StayedUnits],
        gone: &[u32],
        written: &str,
    ) -> Option<String> {
        let mut recorded = RecordedParagraphs::default();
        for occurrence in paragraph_occurrences(source).unwrap() {
            let span = paragraph_span(source, &occurrence).unwrap();
            recorded
                .written
                .insert(occurrence.ordinal, source[span].to_owned());
        }
        let part = S13SplicedPart {
            stayed: stayed.to_vec(),
            removed: (stayed.iter().filter(|line| line.joined_ahead))
                .map(|line| line.ordinal)
                .chain(gone.iter().copied())
                .collect(),
            ..S13SplicedPart::default()
        };
        marks_at_joints(source, &part, &recorded, written).map(|xml| shown(&xml))
    }

    #[test]
    fn the_end_of_a_range_stays_at_the_joint() {
        let source = part(&[(1, "ab]"), (2, "cd"), (3, "ef")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        let joined = part(&[(1, "abcd]"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]cd|ef|");
        // What was typed ahead of the joint belongs to the range.
        let stayed = [left(0, &[(0, 2, 0)], 0, 5), left(1, &[(0, 2, 3)], 0, 5)];
        let typed = part(&[(1, "abXcd]"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &typed).unwrap(), "[abX]cd|ef|");
        // Nothing is left of the line that was joined.
        let stayed = [left(0, &[(0, 2, 0)], 0, 2), left(1, &[], 0, 2)];
        let gone = part(&[(1, "ab]"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &gone), None);
    }

    #[test]
    fn a_range_in_a_line_that_reads_like_the_joined_one_stays() {
        let source = part(&[(1, "ab]"), (2, ""), (3, "ab"), (4, "ef")], "[");
        // The third line went on in the second one, which was empty.
        let stayed = [left(2, &[(0, 2, 0)], 1, 2)];
        let written = part(&[(1, "ab]"), (2, "ab"), (4, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &written), None);
    }

    #[test]
    fn two_ranges_side_by_side_both_stay_at_the_joint() {
        let source = part(&[(1, "ab]{"), (2, "cd}"), (3, "ef")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        let joined = part(&[(1, "abcd]{}"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]{cd|}ef|");
        // The second one ends in its line.
        let source = part(&[(1, "ab]{"), (2, "c}d"), (3, "ef")], "[");
        let joined = part(&[(1, "abc}d]{"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]{c}d|ef|");
        // Its end stands behind a character that stood outside it: nothing moves.
        let wrong = part(&[(1, "abcd}]{"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &wrong), None);
        // Its end is lost: that comes back first.
        let lost = part(&[(1, "abcd]{"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &lost).unwrap(), "[ab]{c}d|ef|");
        // An empty range between the two.
        let source = part(&[(1, "ab]{}"), (2, "cd"), (3, "ef")], "[");
        let joined = part(&[(1, "abcd]{}"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]{}cd|ef|");
    }

    #[test]
    fn a_start_stays_where_the_place_of_its_end_is_not_known() {
        // Nothing is left of the third line, which was joined too: where the second range ends in
        // what stands there now is not known.
        let source = part(&[(1, "ab]{"), (2, "cd}"), (3, "ef"), (4, "gh")], "[");
        let stayed = [
            left(0, &[(0, 2, 0)], 0, 6),
            left(1, &[(0, 2, 2)], 0, 6),
            left(2, &[], 0, 6),
        ];
        let joined = part(&[(1, "abcdXY]{}"), (4, "gh")], "[");
        assert_eq!(joint(&source, &stayed, &joined), None);
        // Nor does one of its characters go to another range with what the model leaves out.
        let equation =
            r#"<w:ins w:id="9" w:author="Ada"><m:oMath><m:r><m:t>=</m:t></m:r></m:oMath></w:ins>"#;
        let source = part(&[(1, "ab]{"), (2, "cd}"), (3, "ef")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        let source = source.replacen("</w:p>", &format!("{equation}</w:p>"), 1);
        let joined = part(&[(1, "abcd]{}"), (3, "ef")], "[");
        let joined = joined.replace("abcd", &format!("ab</w:t></w:r>{equation}<w:r><w:t>cd"));
        assert_eq!(joint(&source, &stayed, &joined), None);
    }

    #[test]
    fn what_nobody_knows_is_in_no_range_that_comes_back() {
        // The words behind the range were deleted and brought back, whole or in part.
        let source = part(&[(1, "ab"), (2, "c[d]ef")], "");
        for (known, at) in [(2, 4), (2, 5), (3, 5)] {
            let second = match known {
                2 => left(1, &[(0, 2, 2), (at - 2, 4, at)], 0, 6),
                _ => left(1, &[(0, 2, 2)], 0, 6),
            };
            let clean = known == 2 && at == 4;
            let stayed = [left(0, &[(0, 2, 0)], 0, 6), second];
            let joined = part(&[(1, "abcdef")], "");
            let expected = clean.then(|| "abc[d]ef|".to_owned());
            assert_eq!(joint(&source, &stayed, &joined), expected);
        }
        // A start does not go along either when its end has such a character ahead of it.
        let source = part(&[(1, "ab]{"), (2, "cd}"), (3, "ef"), (4, "gh")], "[");
        let joined = part(&[(1, "abcdef]{}"), (4, "gh")], "[");
        let stayed = |third: &[(u32, u32, u32)]| {
            let first = left(0, &[(0, 2, 0)], 0, 6);
            [first, left(1, &[(0, 2, 2)], 0, 6), left(2, third, 0, 6)]
        };
        let whole = joint(&source, &stayed(&[(0, 2, 4)]), &joined);
        assert_eq!(whole.unwrap(), "[ab]{cd}ef|gh|");
        let second = joint(&source, &stayed(&[(1, 2, 5)]), &joined);
        assert_eq!(second.unwrap(), "[abcde}f|]{gh|");
    }

    #[test]
    fn the_other_marker_is_where_it_was_only_behind_paragraphs_as_they_were() {
        let source = part(&[(1, "ab"), (2, "c[d"), (3, "ef"), (4, "g]h")], "");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        let joined = part(&[(1, "abcd"), (3, "ef"), (4, "g]h")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "abc[d|ef|g]h|");
        // Another paragraph between, one that is changed, and one that has the end elsewhere.
        let others: [&[(u32, &str)]; 3] = [
            &[(1, "abcd"), (3, "ef"), (7, "X"), (4, "g]h")],
            &[(1, "abcd"), (3, "eXf"), (4, "g]h")],
            &[(1, "abcd"), (3, "ef"), (4, "gh]")],
        ];
        for other in others {
            assert_eq!(joint(&source, &stayed, &part(other, "")), None);
        }
    }

    #[test]
    fn the_other_marker_is_not_where_it_was_beside_an_unknown_line_that_is_gone() {
        // Lines that read alike, of which nobody knows which one is left: the first one can hold the
        // words of the next, which stood behind the end.
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        for alike in 2..=3u32 {
            let mut lines = vec![(1, "ab"), (2, "c[d"), (3, "xx]")];
            lines.extend((1..alike).map(|line| (3 + line, "xx")));
            lines.push((9, "gh"));
            let source = part(&lines, "");
            let mut written = vec![(1, "abcd"), (3, "xx]")];
            written.extend((1..alike - 1).map(|line| (4 + line, "xx")));
            written.push((9, "gh"));
            let joined = part(&written, "");
            assert_eq!(joint_without(&source, &stayed, &[3], &joined), None);
            // A line that is gone elsewhere is no reason.
            let other = joint_without(&source, &stayed, &[alike + 2], &joined);
            let behind = "xx|".repeat(alike as usize - 2);
            assert_eq!(other.unwrap(), format!("abc[d|xx|]{behind}gh|"));
        }
    }

    #[test]
    fn a_range_over_the_whole_line_is_not_taken_from_it() {
        // The second range began in a line that is gone: nobody could edit the joined words any more.
        let source = part(&[(1, "ab]"), (2, "x{y"), (3, "cd"), (4, "e}f")], "[");
        let second = S13StayedUnits {
            joined_behind: true,
            ..left(1, &[], 0, 4)
        };
        let stayed = [
            left(0, &[(0, 2, 0)], 0, 4),
            second,
            left(2, &[(0, 2, 2)], 0, 4),
        ];
        let joined = part(&[(1, "abcd]"), (4, "e}f")], "[");
        assert_eq!(joint(&source, &stayed, &joined), None);
    }

    #[test]
    fn nothing_moves_where_a_range_cannot_come_back() {
        // The second field was filled in: what stands in it now is not known.
        let source = part(&[(1, "ab]"), (2, "c{d}"), (3, "gh")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 5), left(1, &[(0, 1, 2)], 0, 5)];
        let joined = part(&[(1, "abcXY]"), (3, "gh")], "[");
        assert_eq!(joint(&source, &stayed, &joined), None);
        // Its markers are both there, but not around its characters.
        let wrong = part(&[(1, "abc{}XY]"), (3, "gh")], "[");
        assert_eq!(joint(&source, &stayed, &wrong), None);
        // Nothing is left of it: that is no reason.
        let stayed = [left(0, &[(0, 2, 0)], 0, 3), left(1, &[(0, 1, 2)], 0, 3)];
        let joined = part(&[(1, "abc]"), (3, "gh")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]c|gh|");
    }

    #[test]
    fn the_paragraphs_of_a_part_are_numbered_as_everywhere() {
        let inner = part(&[(5, "x")], "");
        let source = part(&[(1, "ab"), (2, "cd"), (3, "ef")], "");
        let source = source.replace(
            "cd</w:t></w:r>",
            &format!("cd</w:t></w:r><w:r><w:txbxContent>{inner}</w:txbxContent></w:r>"),
        );
        let part = S13SplicedPart::default();
        let own = Source::new(&source, &part).unwrap().occurrences;
        let own = own.iter().map(|one| (one.ordinal, one.tag.clone()));
        let every = paragraph_occurrences(&source).unwrap();
        assert!(own.eq(every.iter().map(|one| (one.ordinal, one.tag.clone()))));
    }

    #[test]
    fn two_joints_in_one_line_each_take_their_markers() {
        let source = part(&[(1, "ab]{"), (2, "cd}"), (3, "ef")], "[");
        let stayed = [
            left(0, &[(0, 2, 0)], 0, 6),
            left(1, &[(0, 2, 2)], 0, 6),
            left(2, &[(0, 2, 4)], 0, 6),
        ];
        let joined = part(&[(1, "abcdef]{}")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]{cd}ef|");
    }

    #[test]
    fn markers_of_a_joined_line_come_back_beside_their_characters() {
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        // Both are gone.
        let source = part(&[(1, "ab"), (2, "c[d]x"), (3, "ef")], "");
        let joined = part(&[(1, "abcd"), (3, "ef")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "abc[d]|ef|");
        // One stands between two paragraphs.
        let source = part(&[(1, "ab"), (2, "[cd]"), (3, "ef")], "");
        let joined = part(&[(1, "abcd]"), (3, "ef")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "ab[cd|]ef|");
        let source = part(&[(1, "ab"), (2, "c]d")], "[");
        let joined = part(&[(1, "abcd")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[abc]d|");
        // Beside a range that ends at the joint.
        let source = part(&[(1, "ab]"), (2, "{cd}"), (3, "ef")], "[");
        let joined = part(&[(1, "abcd]}"), (3, "ef")], "[");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]{cd|}ef|");
        // The other one is in a line somebody edited: its place is not known.
        let source = part(&[(1, "ab"), (2, "c[d"), (3, "e]f")], "");
        let edited = [
            stayed[0].clone(),
            stayed[1].clone(),
            left(2, &[(0, 2, 0)], 2, 2),
        ];
        let joined = part(&[(1, "abcd"), (3, "e]fx")], "");
        assert_eq!(joint(&source, &edited, &joined), None);
        let joined = part(&[(1, "abcd"), (3, "e]f")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "abc[d|e]f|");
    }

    #[test]
    fn markers_in_joined_lines_stay_beside_their_characters() {
        let in_line = |xml: String| {
            let (end, close) = (MARKS[1].0, "</w:p>");
            xml.replace(&format!("{close}{end}"), &format!("{end}{close}"))
        };
        // The range ends in the line that was joined.
        let source = part(&[(1, "ab"), (2, "c]d")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        let joined = in_line(part(&[(1, "abcd]")], "["));
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[abc]d|");
        let right = part(&[(1, "abc]d")], "[");
        assert_eq!(joint(&source, &stayed, &right), None);
        // It ends in the line the next one was joined to.
        let source = part(&[(1, "ab]x"), (2, "cd")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]cd|");
        // It begins behind characters it has now.
        let source = part(&[(1, "a[b"), (2, "cd]")], "");
        let joined = part(&[(1, "[abcd]")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "a[bcd|]");
        // Nothing of it is left: a start stays ahead of its end.
        let source = part(&[(1, "ab[x]"), (2, "cd")], "").replace("</w:p>]", "]</w:p>");
        let joined = part(&[(1, "[a]bcd")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "a[]bcd|");
    }

    #[test]
    fn what_the_model_leaves_out_at_the_joint_stays_behind_the_end() {
        let equation =
            r#"<w:ins w:id="9" w:author="Ada"><m:oMath><m:r><m:t>=</m:t></m:r></m:oMath></w:ins>"#;
        let with = |xml: String| {
            let run = "<w:r><w:t>cd";
            xml.replace("abcd", "ab</w:t></w:r><w:r><w:t>cd")
                .replace(run, &format!("{equation}{run}"))
        };
        let source = with(part(&[(1, "ab]"), (2, "cd")], "["));
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        let joined = with(part(&[(1, "abcd]")], "["));
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[ab]=cd|");
        // Nothing is left of the range.
        let stayed = [left(0, &[], 0, 2), left(1, &[(0, 2, 0)], 0, 2)];
        let joined = with(part(&[(1, "cd]")], "["));
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "[]=cd|");
    }

    #[test]
    fn nothing_moves_where_its_place_is_not_known() {
        let source = part(&[(1, "ab]"), (2, "cd")], "[");
        let joined = part(&[(1, "abcd]")], "[");
        let stayed = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 0, 4)];
        assert!(joint(&source, &stayed, &joined).is_some());
        // Other characters, another width or another paragraph than the shared document names.
        for other in [(1, "abce]"), (1, "abcde]"), (7, "abcd]")] {
            assert_eq!(joint(&source, &stayed, &part(&[other], "[")), None);
        }
        // No line was joined, two ranges have the ID, or a table stands between.
        let alone = [left(0, &[(0, 2, 0)], 0, 4), left(1, &[(0, 2, 2)], 1, 4)];
        assert_eq!(joint(&source, &alone, &joined), None);
        let twice = part(&[(1, "ab]"), (2, "cd"), (3, "ef]")], "[");
        assert_eq!(joint(&twice, &stayed, &joined), None);
        let table = joined.replace("</w:p>", "</w:p><w:tbl></w:tbl>");
        assert_eq!(joint(&source, &stayed, &table), None);
    }

    #[test]
    fn an_end_never_goes_ahead_of_its_start() {
        let source = part(&[(1, "a[b]"), (2, "cd")], "");
        let stayed = [left(0, &[(0, 1, 0)], 0, 3), left(1, &[(0, 2, 1)], 0, 3)];
        let joined = part(&[(1, "a[cd]")], "");
        assert_eq!(joint(&source, &stayed, &joined).unwrap(), "a[]cd|");
    }
}
