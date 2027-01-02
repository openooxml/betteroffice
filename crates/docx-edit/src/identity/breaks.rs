//! Which page and column breaks of the body are those its source holds, and where each belongs.
//!
//! The story holds a break behind the whole line it stands in, the source between its words. The
//! document still knows every unit it was opened with, also the deleted ones, so it tells which
//! break is which and which words stood beside it, to each session alike.

use super::{Pilcrow, SourcePart, StoryState, UnitIndex, UnitState};
use crate::page_references::units_width;
use std::cell::{Cell, RefCell};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use yrs::branch::{Branch, BranchID};
use yrs::{Any, ReadTxn};

/// The pilcrows of a document by the keys of their lines.
type Marks<'a> = HashMap<&'a str, &'a Pilcrow>;

fn nested(mark: &yrs::MapRef) -> Option<yrs::ID> {
    match AsRef::<Branch>::as_ref(mark).id() {
        BranchID::Nested(id) => Some(id),
        BranchID::Root(_) => None,
    }
}

/// What is told of the breaks of the body, which was opened as the first and is the second of the
/// `stories`. `xml` is the line of the part that starts at a place, `fill` the unit the body was
/// opened with as its first one. `None` where there are none, or where they do not fit the source.
pub(super) fn told<'a, 'b, T: ReadTxn + 'b>(
    [was, now]: [&'a StoryState; 2],
    [seeded, live]: [&UnitIndex<'a>; 2],
    part: &SourcePart,
    xml: impl Fn(usize) -> Option<&'b str>,
    marks: &Marks<'_>,
    fill: impl FnOnce() -> Option<yrs::ID>,
    positions: impl FnOnce() -> &'b crate::provenance::UnitPositions<'b, T>,
) -> Option<TellBreaks> {
    let (breaks, stand) = (story_breaks(was, seeded)?, story_breaks(now, seeded)?);
    if breaks.is_empty() && stand.is_empty() {
        return None;
    }
    let (opened, places) = (
        LinePlaces::read(was, &breaks),
        LinePlaces::read(now, &stand),
    );
    let positions = positions();
    let first = || fill().or_else(|| first_unit(&opened, &breaks, marks, positions));
    let units = if breaks.is_empty() {
        None
    } else {
        Some(OpenedUnits {
            was: &opened,
            now: &places,
            lines: places.by_key(),
            seeded,
            marks,
            first: first()?,
            positions,
            whole: RefCell::new(HashMap::new()),
            asked: RefCell::new(HashMap::new()),
        })
    };
    let origins = match &units {
        None => vec![None; stand.len()],
        Some(units) => {
            units.fit().then_some(())?;
            break_origins([&breaks, &stand], units)?
        }
    };
    let ordinals = part.backed.iter();
    let ordinals = ordinals.filter_map(|(at, keys)| Some((keys.first()?.as_str(), *at)));
    let ordinals: HashMap<&str, u32> = ordinals.collect();
    let of_line = |line: &str| {
        let Some(at) = ordinals.get(line) else {
            return Some((Vec::new(), None));
        };
        let xml = xml(part.occurrence(*at)?.tag.start)?;
        let (breaks, units) = docx_parse::serializer::breaks_of_line(xml)?;
        let same = opened.at(seeded.get(line)?.1.end) == Some((Some(line), units));
        Some((breaks, same.then_some(units)))
    };
    let lines = opened.lines.iter();
    let lines: Vec<_> = lines
        .filter_map(|(line, _)| Some((line.key.as_deref()?, opens(line))))
        .collect();
    let of = source_breaks(&lines, &breaks, of_line)?;
    let left = lines.iter().filter_map(|(key, opened)| {
        let (story, now) = live.get(key)?;
        let now = now.segments.as_ref().map_or(*opened, |_| opens(now));
        (*story == "body").then_some((*key, *ordinals.get(key)?, [*opened, now]))
    });
    let home = |of: &SourceBreak<'_>| units.as_ref()?.home(of);
    let stays = |line: &str, at: u32| {
        let source = || xml(part.occurrence(*ordinals.get(line)?)?.tag.start);
        places.width(line) == Some(at) && source().is_some_and(holds_more_than_words)
    };
    let left: Vec<_> = left.collect();
    let mut told = told_breaks(&of, &stand, &origins, &left, home, stays)?;
    let opened = |line: &UnitState| {
        // One that reads as it was opened holds no segments of its own.
        let same = || {
            seeded
                .get(line.key.as_deref()?)
                .map(|(_, line)| opens(line))
        };
        line.segments
            .as_ref()
            .map_or_else(|| same().unwrap_or_default(), |_| opens(line))
    };
    let lines = places.lines.iter().filter(|(line, _)| opened(line));
    let keys = lines.filter_map(|(line, _)| line.key.clone());
    told.places.extend(keys.map(|line| ("opens", line, [0; 3])));
    Some(told)
}

/// Whether the line `xml` holds something the model does not write again.
fn holds_more_than_words(xml: &str) -> bool {
    ["<w:smartTag", "<w:customXml", "<w14:", "<w15:", "<mc:"]
        .iter()
        .any(|tag| xml.contains(tag))
}

/// The paragraphs of the tables and controls of `part`, if one of them holds a break or held one.
pub(super) fn beside_the_body(part: &SourcePart, units: [&UnitIndex<'_>; 2]) -> Vec<u32> {
    let holds = |(story, line): &(&str, &UnitState)| {
        *story != "body" && line.segments.iter().flatten().any(is_break)
    };
    if !units.iter().any(|lines| lines.values().any(holds)) {
        return Vec::new();
    }
    let lines = part.backed.iter().filter(|(_, keys)| {
        let line = keys.first().and_then(|key| units[0].get(key.as_str()));
        line.is_some_and(|(story, _)| *story != "body")
    });
    let mut lines: Vec<u32> = lines.map(|(at, _)| *at).collect();
    lines.sort_unstable();
    lines
}

/// Whether a page break opens the words of `line`, which is a setting of its mark.
fn opens(line: &UnitState) -> bool {
    line.segments.iter().flatten().any(|segment| {
        matches!(&segment.content, crate::SegmentContent::Pilcrow(mark)
            if mark.values.get("pageBreakBeforeRun") == Some(&Any::Bool(true)))
    })
}

/// The first unit the body was opened with, told by the oldest mark that is left: where the last
/// line is a new one, its mark tells nothing.
fn first_unit<T: ReadTxn>(
    opened: &LinePlaces<'_>,
    breaks: &[Break<'_>],
    marks: &Marks<'_>,
    positions: &crate::provenance::UnitPositions<'_, T>,
) -> Option<yrs::ID> {
    let lines = opened.lines.iter().filter(|(line, _)| line.key.is_some());
    let mut places: Vec<u32> = lines.map(|(line, _)| line.end).collect();
    let end = *places.last()?;
    // Breaks that close the last line stand behind its mark.
    places.extend(
        breaks
            .last()
            .filter(|of| of.before.is_none())
            .map(|of| of.place),
    );
    let marks = marks.values().filter(|mark| mark.story == "body");
    let mut marks: Vec<_> = marks.map(|mark| (end, &mark.map)).collect();
    marks.sort_unstable_by_key(|(_, mark)| nested(mark).map(|id| id.clock));
    positions.first_unit("body", &places, &marks)
}

pub(super) fn is_break(segment: &crate::StorySegment) -> bool {
    matches!(&segment.content, crate::SegmentContent::OtherEmbed { kind, .. }
        if matches!(kind.as_str(), "pageBreak" | "columnBreak"))
}

/// The units of a line and its markers without the breaks it begins with, which are told apart.
pub(super) fn behind_breaks<'a>(
    line: &'a [crate::StorySegment],
    markers: &[(u32, String, bool)],
) -> (&'a [crate::StorySegment], Vec<(u32, String, bool)>) {
    let ahead = line.iter().take_while(|segment| is_break(segment)).count();
    let (ahead, line) = line.split_at(ahead);
    let width = units_width(ahead);
    let markers = markers.iter().cloned();
    let markers = markers.map(|(at, kind, start)| (at.saturating_sub(width), kind, start));
    (line, markers.collect())
}

/// Whether one of the `stories` holds a page or column break.
pub(super) fn holds_any(stories: [&StoryState; 2], seeded_units: &UnitIndex<'_>) -> bool {
    let held = stories.map(|story| story_breaks(story, seeded_units));
    held.iter()
        .any(|held| held.as_ref().is_none_or(|held| !held.is_empty()))
}

/// A page or column break of a story.
struct Break<'a> {
    /// Where it stands.
    place: u32,
    page: bool,
    /// The session key of the line it stands in front of, if there is one.
    before: Option<&'a str>,
}

/// The page and column breaks of a story, in order.
fn story_breaks<'a>(state: &'a StoryState, seeded_units: &UnitIndex<'a>) -> Option<Vec<Break<'a>>> {
    let mut lines: Vec<_> = state.units.iter().collect();
    lines.sort_unstable_by_key(|line| line.end);
    let (mut breaks, mut start) = (Vec::new(), 0);
    for line in lines {
        let key = line.key.as_deref();
        // One that reads as it was opened holds no segments of its own.
        let same = || seeded_units.get(key?)?.1.segments.as_deref();
        let segments = line.segments.as_deref().or_else(same)?;
        let last = segments.iter().rposition(is_break);
        let mut words = 0;
        for segment in &segments[..last.map_or(0, |last| last + 1)] {
            if is_break(segment) {
                let blocks = line.block_places.iter();
                let at = blocks.fold(words, |at, block| at + u32::from(*block <= at));
                breaks.push(Break {
                    place: start + at,
                    page: matches!(&segment.content, crate::SegmentContent::OtherEmbed { kind, .. }
                        if kind == "pageBreak"),
                    before: key,
                });
            }
            words += units_width(std::slice::from_ref(segment));
        }
        start = line.end.checked_add(1)?;
    }
    Some(breaks)
}

/// Which of the breaks a story was opened with each of those it holds now is, told by its unit. One
/// that an undo brought back stands right before the place of its own, where a new one is put too if
/// it is put there. Any other that came since is none of them.
fn break_origins<T: ReadTxn>(
    [was, now]: [&[Break<'_>]; 2],
    units: &OpenedUnits<'_, '_, T>,
) -> Option<Vec<Option<u32>>> {
    let places: HashMap<u32, usize> = (0..).zip(now).map(|(at, of)| (of.place, at)).collect();
    let mut origins = vec![None; now.len()];
    let mut gone = Vec::new();
    for (number, of) in (0u32..).zip(was) {
        let clock = units.first.clock.checked_add(of.place)?;
        if let Some(place) = units.living(clock) {
            let at = *places.get(&place).filter(|at| now[**at].page == of.page)?;
            origins[at] = Some(number);
        } else {
            gone.push((number, clock, of.page));
        }
    }
    for (number, clock, page) in gone {
        let end = units.up_to(clock);
        if let Some(place) = end.and_then(|end| end.checked_sub(1))
            && let Some(at) = places.get(&place).copied()
            && origins[at].is_none()
            && now[at].page == page
            && !units.put_between(place)?
        {
            origins[at] = Some(number);
        }
    }
    Some(origins)
}

/// The lines of a story in order, each with where it starts, and the places of its breaks.
struct LinePlaces<'a> {
    lines: Vec<(&'a UnitState, u32)>,
    breaks: Vec<u32>,
}

impl<'a> LinePlaces<'a> {
    fn read(state: &'a StoryState, breaks: &[Break<'_>]) -> Self {
        let mut lines: Vec<_> = state.units.iter().collect();
        lines.sort_unstable_by_key(|line| line.end);
        let mut start = 0;
        let lines = lines.into_iter().map(|line| {
            (
                line,
                std::mem::replace(&mut start, line.end.saturating_add(1)),
            )
        });
        Self {
            lines: lines.collect(),
            breaks: breaks.iter().map(|of| of.place).collect(),
        }
    }

    fn at(&self, place: u32) -> Option<(Option<&'a str>, u32)> {
        let (line, units) = self.line(place)?;
        Some((line.key.as_deref(), units))
    }

    fn by_key(&self) -> HashMap<&'a str, usize> {
        let keys = self.lines.iter().enumerate();
        let keys = keys.filter_map(|(at, (line, _))| Some((line.key.as_deref()?, at)));
        keys.collect()
    }

    /// How many units the line `key` has.
    fn width(&self, key: &str) -> Option<u32> {
        let mut lines = self.lines.iter();
        let (line, _) = lines.find(|(line, _)| line.key.as_deref() == Some(key))?;
        Some(self.at(line.end)?.1)
    }

    /// The line of the unit at `place`, and how many of its units stand before that one, the blocks
    /// and breaks aside.
    fn line(&self, place: u32) -> Option<(&'a UnitState, u32)> {
        let line = self.lines.partition_point(|(line, _)| line.end < place);
        let (line, start) = *self.lines.get(line)?;
        let breaks = |place| self.breaks.partition_point(|at| *at < place);
        let blocks = line.block_places.iter().filter(|at| start + **at < place);
        let aside = breaks(place) - breaks(start) + blocks.count();
        let units = (place - start).checked_sub(u32::try_from(aside).ok()?)?;
        Some((line, units))
    }
}

/// The letters of the control that stands at a place among the units of a line, as [`unit_of`]
/// counts them.
fn letters_of_control(line: &[crate::StorySegment], at: u32) -> Option<Vec<u16>> {
    let mut left = at;
    for segment in line.iter().filter(|segment| !is_break(segment)) {
        match &segment.content {
            crate::SegmentContent::OtherEmbed { kind, .. }
                if matches!(kind.as_str(), "table" | "blockSdt") => {}
            crate::SegmentContent::OtherEmbed { kind, payload } if left == 0 => {
                let content = payload.get("content").filter(|_| kind == "sdt")?;
                let mut letters = Vec::new();
                crate::inline_content::visit(content, &mut |child| {
                    if child.get("kind") == Some(&Any::from("text"))
                        && let Some(Any::String(text)) = child.get("text")
                    {
                        letters.extend(text.encode_utf16());
                    }
                });
                return Some(letters);
            }
            _ => left = left.checked_sub(units_width(std::slice::from_ref(segment)))?,
        }
    }
    None
}

/// Whether nothing is left of the letters `from` to `to` of `was` where they stood in `now`.
fn letters_gone(was: &[u16], now: &[u16], [from, to]: [usize; 2]) -> bool {
    let (Some(ahead), Some(gone), Some(behind)) =
        (was.get(..from), was.get(from..to), was.get(to..))
    else {
        return false;
    };
    let same = |(a, b): &(&u16, &u16)| a == b;
    let first = ahead.iter().zip(now).take_while(same).count();
    let now = &now[first..];
    let last = behind.iter().rev().zip(now.iter().rev());
    let now = &now[..now.len() - last.take_while(same).count()];
    !gone.is_empty() && !now.iter().any(|letter| gone.contains(letter))
}

/// What stands at a place among the units of a line, the blocks and breaks aside: a letter or an
/// embed, and whether it is struck.
fn unit_of(line: &[crate::StorySegment], at: u32) -> Option<(Option<u16>, &str, bool)> {
    let mut left = at as usize;
    for segment in line.iter().filter(|segment| !is_break(segment)) {
        let struck = segment
            .attributes
            .get("del")
            .is_some_and(|by| *by != Any::Null);
        match &segment.content {
            crate::SegmentContent::Text(text) => {
                let mut letters = text.encode_utf16();
                let width = letters.clone().count();
                if left < width {
                    return Some((letters.nth(left), "", struck));
                }
                left -= width;
            }
            crate::SegmentContent::OtherEmbed { kind, .. }
                if matches!(kind.as_str(), "table" | "blockSdt") => {}
            crate::SegmentContent::OtherEmbed { kind, .. } if left == 0 => {
                return Some((None, kind, struck));
            }
            crate::SegmentContent::OtherEmbed { .. } => left -= 1,
            crate::SegmentContent::Pilcrow(_) => return None,
        }
    }
    None
}

/// A break of a line of the source.
#[derive(Clone, Copy)]
struct SourceBreak<'a> {
    line: &'a str,
    /// Its number among those of the line.
    number: u32,
    /// Whether nothing of the line stands behind it.
    closes: bool,
    /// Whether nothing of the line but breaks stands before it.
    leads: bool,
    /// How many units of the line stand before it and behind it, if they are those of the document.
    beside: Option<[u32; 2]>,
    /// The units of the line that are in one tracked change with it.
    change: Option<[u32; 2]>,
    /// The letters in one tracked change with it in a control, and how many that one has.
    letters: Option<[u32; 3]>,
}

/// Where the words beside a break of the source are now.
enum BreakHome<'a> {
    /// The line, how many of its units stand before the break and from and to which other places it
    /// could stand as well, as somebody typed there.
    Line(&'a str, [u32; 3]),
    /// Its line stands and none of the words in one tracked change with it is left: it goes with
    /// that change.
    Gone,
}

/// The break of the source each of the breaks `was` a story was opened with is. Between two lines
/// stand first those behind the words of the one, then the column breaks the other begins with, so
/// each line tells how the next ones divide. `None` where the source does not hold them so.
fn source_breaks<'a>(
    lines: &[(&'a str, bool)],
    was: &[Break<'a>],
    of_line: impl Fn(&str) -> Option<(Vec<docx_parse::serializer::LineBreak>, Option<u32>)>,
) -> Option<Vec<SourceBreak<'a>>> {
    let mut gaps = HashMap::<Option<&str>, Vec<usize>>::new();
    for (at, of) in was.iter().enumerate() {
        gaps.entry(of.before).or_default().push(at);
    }
    let mut named = vec![None; was.len()];
    let mut behind: Vec<(SourceBreak<'a>, bool)> = Vec::new();
    let mut take = |gap: &[usize], behind: &[(SourceBreak<'a>, bool)]| {
        (gap.len() >= behind.len()).then_some(())?;
        for (at, (of, page)) in gap.iter().zip(behind) {
            (was[*at].page == *page).then_some(())?;
            named[*at] = Some(*of);
        }
        Some(())
    };
    for (index, (line, opens)) in lines.iter().enumerate() {
        let gap = gaps.get(&Some(*line)).map_or(&[][..], Vec::as_slice);
        let own = gap.len().checked_sub(behind.len())?;
        take(gap, &behind)?;
        let next = lines.get(index + 1).map(|(next, _)| *next);
        if own == 0 && !opens && !gaps.contains_key(&next) {
            behind.clear();
            continue;
        }
        let (of_line, units) = of_line(line)?;
        let of_line = of_line.into_iter().zip(0u32..).map(|(of, number)| {
            let leads = (number as usize) < own + usize::from(*opens);
            let named = SourceBreak {
                line,
                number,
                closes: of.closes,
                leads,
                beside: units.and_then(|units| Some([of.at, units.checked_sub(of.at)?])),
                change: of.change.filter(|_| units.is_some()),
                letters: of.letters.filter(|_| units.is_some()),
            };
            (named, of.page)
        });
        let of_line: Vec<_> = of_line.collect();
        let first = behind.len();
        behind = of_line
            .get(usize::from(*opens) + own..)?
            .iter()
            .map(|(of, page)| (*of, *page))
            .collect();
        take(&gap[first..], &of_line[usize::from(*opens)..][..own])?;
    }
    take(gaps.get(&None).map_or(&[][..], Vec::as_slice), &behind)?;
    (gaps.get(&None).map_or(0, Vec::len) == behind.len()).then_some(())?;
    named.into_iter().collect()
}

/// What the writer is told of the breaks of a line it keeps as its source: the numbers of those that
/// are gone, and whether each that now belongs in front of it is a page break.
type ToldBreaks = (u32, Vec<u32>, Vec<bool>);

/// What is told of the breaks of a story.
pub(super) struct TellBreaks {
    pub(super) lines: Vec<ToldBreaks>,
    /// See [`ParagraphSavePlan::break_places`](super::ParagraphSavePlan::break_places).
    pub(super) places: Vec<(&'static str, String, [u32; 3])>,
    /// The lines of the source that hold one of another line.
    pub(super) hold_others: BTreeSet<u32>,
}

/// What is told of the breaks `now`. `home` is where the words beside one of the source are, and
/// `stays` whether a line keeps its source rather than hold one of another line behind that many of
/// its units: in front of the next line it is on the same page.
fn told_breaks<'a>(
    of: &[SourceBreak<'a>],
    now: &[Break<'a>],
    origins: &[Option<u32>],
    // The lines that are left, each with whether a page break opened it and opens it now.
    lines: &[(&'a str, u32, [bool; 2])],
    home: impl Fn(&SourceBreak<'a>) -> Option<BreakHome<'a>>,
    stays: impl Fn(&str, u32) -> bool,
) -> Option<TellBreaks> {
    let mut told = BTreeMap::<u32, (Vec<u32>, Vec<bool>)>::new();
    let ordinals: HashMap<&str, u32> = lines.iter().map(|(key, at, _)| (*key, *at)).collect();
    let mut stand = vec![None; now.len()];
    let (mut left, mut hold_others) = (HashSet::new(), BTreeSet::new());
    for (at, number) in (0..now.len()).zip(origins) {
        let Some(of) = number.and_then(|number| of.get(number as usize)) else {
            continue;
        };
        stand[at] = match home(of) {
            // Behind a line put in front of its words it stays where the story holds it.
            Some(BreakHome::Line(line, place)) => {
                let stays = || line != of.line && now[at].before.is_some() && stays(line, place[0]);
                (!of.leads || now[at].before == Some(line))
                    .then_some((line, place))
                    .filter(|_| !stays())
            }
            Some(BreakHome::Gone) => Some(("", [0; 3])),
            None => None,
        };
        match stand[at] {
            Some((line, _)) if line == of.line => _ = left.insert((of.line, of.number)),
            Some((line, _)) => hold_others.extend(ordinals.get(line)),
            None => {}
        }
    }
    for of in of {
        if let Some(line) = ordinals.get(of.line)
            && !left.contains(&(of.line, of.number))
        {
            told.entry(*line).or_default().0.push(of.number);
        }
    }
    for (_, ordinal, [opened, opens]) in lines {
        match (opened, opens) {
            (true, false) => told.entry(*ordinal).or_default().0.push(0),
            (false, true) => return None,
            _ => {}
        }
    }
    for (of, _) in now.iter().zip(&stand).filter(|(_, line)| line.is_none()) {
        // In front of a new line the document holds it.
        if let Some(line) = ordinals.get(of.before?) {
            told.entry(*line).or_default().1.push(of.page);
        }
    }
    let told = told.into_iter();
    let told = told.map(|(at, (gone, ahead))| (at, gone, ahead));
    let places = now.iter().zip(stand).map(|(of, line)| {
        let kind = if of.page { "page" } else { "column" };
        // One without a place of its own stands in front of the line behind it.
        let (line, place) = line.or_else(|| Some((of.before?, [0; 3])))?;
        Some((kind, line.to_owned(), place))
    });
    Some(TellBreaks {
        lines: told.collect(),
        places: places.collect::<Option<_>>()?,
        hold_others,
    })
}

/// How many deleted units on one side of a break are asked whether an undo brought them back.
const BROUGHT_BACK: u32 = 64;

/// Where the units the body was opened with are now.
struct OpenedUnits<'a, 'b, T: ReadTxn> {
    was: &'b LinePlaces<'a>,
    now: &'b LinePlaces<'a>,
    /// The lines there are now by their keys.
    lines: HashMap<&'a str, usize>,
    seeded: &'b UnitIndex<'a>,
    marks: &'b Marks<'b>,
    /// The unit the story was opened with as its first one.
    first: yrs::ID,
    positions: &'b crate::provenance::UnitPositions<'b, T>,
    /// Where each line of the opening starts now that holds all of its units and no other.
    whole: RefCell<HashMap<usize, Option<u32>>>,
    /// What [`Self::up_to`] found for deleted units.
    asked: RefCell<HashMap<u32, Option<u32>>>,
}

impl<'a, T: ReadTxn> OpenedUnits<'a, '_, T> {
    fn unit(&self, clock: u32) -> yrs::ID {
        yrs::ID::new(self.first.client, clock)
    }

    /// Whether the lines the document was filled with are those of this file: who opened another
    /// version of it counts other units. Where the mark of a line was, a unit that is left is still
    /// that mark, unless another line has it now: one joined to it, whose own one is gone then, or
    /// a new one, when the line was divided and got a new mark.
    fn fit(&self) -> bool {
        let lines = self.was.lines.iter();
        let lines = lines.filter_map(|(line, _)| Some((line.key.as_deref()?, line.end)));
        let own = |end: u32| Some(self.unit(self.first.clock.checked_add(end)?));
        let own: HashMap<&str, yrs::ID> = lines
            .filter_map(|(key, end)| Some((key, own(end)?)))
            .collect();
        let filled: HashSet<&yrs::ID> = own.values().collect();
        let marks = self.marks.iter().filter(|(_, mark)| mark.story == "body");
        let marks = marks.filter_map(|(key, mark)| Some((*key, nested(&mark.map)?)));
        let now: HashMap<&str, yrs::ID> = marks.collect();
        let holders: HashMap<&yrs::ID, &str> = now.iter().map(|(key, id)| (id, *key)).collect();
        let left = |id: &yrs::ID| self.positions.lives(*id);
        own.iter().filter(|(_, id)| left(id)).all(|(line, id)| {
            let Some(holder) = holders.get(id) else {
                return false;
            };
            match own.get(holder) {
                Some(its) => holder == line || !left(its),
                None => now.get(line).is_none_or(|id| !filled.contains(id)),
            }
        })
    }

    /// Where the line `at` of the opening starts now, if it holds all of its units and no other.
    fn whole(&self, at: usize) -> Option<u32> {
        let (line, start) = self.was.lines.get(at)?;
        let key = line.key.as_deref()?;
        let (now, begins) = self.now.lines.get(*self.lines.get(key)?)?;
        let from = self.first.clock.checked_add(*start)?;
        let mark = self.first.clock.checked_add(line.end)?;
        let whole = nested(&self.marks.get(key)?.map) == Some(self.unit(mark))
            && now.end - begins == line.end - start
            && self
                .positions
                .untouched(self.first.client, from, mark.checked_add(1)?);
        whole.then_some(*begins)
    }

    /// Where the unit `clock` stands, if nobody deleted it. To look for one walks through the story,
    /// but the units of a whole line stand side by side.
    fn living(&self, clock: u32) -> Option<u32> {
        let place = clock.checked_sub(self.first.clock)?;
        let at = self.was.lines.partition_point(|(line, _)| line.end < place);
        let mut whole = self.whole.borrow_mut();
        if let Some(begins) = *whole.entry(at).or_insert_with(|| self.whole(at)) {
            return Some(begins + (place - self.was.lines[at].1));
        }
        self.positions.stands("body", self.unit(clock), false)
    }

    /// [`UnitPositions::up_to`](crate::provenance::UnitPositions::up_to) for a unit of the opening.
    /// To look for a deleted one walks through the story, but those of the opening stand in their
    /// order: where nothing stands between the first and the last of a stretch that was deleted, all
    /// of it had the one place.
    fn up_to(&self, clock: u32) -> Option<u32> {
        let Some((from, to)) = self.positions.gone_with(self.unit(clock)) else {
            return self.living(clock)?.checked_add(1);
        };
        let first = self.first.clock;
        let end = first.checked_add(self.was.lines.last()?.0.end)?.max(clock);
        let (from, last) = (from.max(first), (to - 1).min(end));
        let ahead = (from > first).then(|| self.living(from - 1)).flatten();
        let ahead = ahead.map(|place| place + 1);
        let behind = (last < end).then(|| self.living(last + 1)).flatten();
        if ahead.is_some() && ahead == behind {
            return ahead;
        }
        let ask = |clock| {
            let mut asked = self.asked.borrow_mut();
            let ask = || self.positions.up_to("body", self.unit(clock));
            *asked.entry(clock).or_insert_with(ask)
        };
        let place = ask(from)?;
        if clock == from || Some(place) == behind || ask(last)? == place {
            return Some(place);
        }
        ask(clock)
    }

    /// Whether somebody put a line in front of the break at `place` before it came: then it is one
    /// that was put in front of the next line.
    fn put_between(&self, place: u32) -> Option<bool> {
        let id = self.positions.unit_at("body", place)?;
        let old = |mark: &yrs::ID| {
            let place = mark.clock.checked_sub(self.first.clock);
            let mut lines = self.was.lines.iter();
            mark.client == self.first.client && lines.any(|(line, _)| Some(line.end) == place)
        };
        let before = self.now.lines.iter().rev();
        let before = before.filter(|(line, _)| line.end < place);
        let marks = before.map(|(line, _)| nested(&self.marks.get(line.key.as_deref()?)?.map));
        let mut new = marks.take_while(|mark| !mark.as_ref().is_some_and(old));
        // Of two sessions nobody knows which one was first.
        Some(
            new.any(|mark| {
                mark.is_none_or(|mark| mark.client != id.client || mark.clock < id.clock)
            }),
        )
    }

    /// Where the unit `clock` of the opening stands, or the one an undo brought back for it, which
    /// stands right before its place.
    fn stands(&self, clock: u32, asks: &Cell<u32>) -> Option<u32> {
        if self.positions.lives(self.unit(clock)) {
            return self.living(clock);
        }
        asks.set(asks.get() + 1);
        let asked = asks.get() <= BROUGHT_BACK;
        let end = asked.then(|| self.up_to(clock));
        let back = end.flatten()?.checked_sub(1)?;
        let unit = self.positions.unit_at("body", back)?;
        let last = self.was.lines.last()?.0.end;
        let place =
            (unit.client == self.first.client).then(|| unit.clock.checked_sub(self.first.clock));
        (!place.flatten().is_some_and(|place| place <= last)).then_some(back)
    }

    fn segments(&self, line: &'a UnitState) -> Option<&'a [crate::StorySegment]> {
        // One that reads as it was opened holds no segments of its own.
        let same = || self.seeded.get(line.key.as_deref()?)?.1.segments.as_deref();
        line.segments.as_deref().or_else(same)
    }

    /// Where the words that stood beside the break `of` are.
    fn home(&self, of: &SourceBreak<'_>) -> Option<BreakHome<'a>> {
        let source = self.seeded.get(of.line)?.1;
        let end = self.first.clock.checked_add(source.end)?;
        let start = end.checked_sub(self.was.at(source.end)?.1)?;
        let at = end.checked_sub(of.beside.map_or(0, |[_, behind]| behind))?;
        // The line of a unit, its place there and whether it is struck.
        let found = |clock: u32, asks: &Cell<u32>| {
            let stands = self.stands(clock, asks)?;
            let (line, units) = self.now.line(stands)?;
            let now = unit_of(self.segments(line)?, units)?;
            let was = unit_of(self.segments(source)?, clock - start)?;
            ((was.0, was.1) == (now.0, now.1)).then_some((line.key.as_deref()?, units, now.2))
        };
        let asks = || Cell::new(0);
        let (before, behind) = (asks(), asks());
        let mut units = (start..at).rev();
        let left = units.find_map(|clock| Some((clock, found(clock, &before)?)));
        let mut units = at..end;
        let right = units.find_map(|clock| Some((clock, found(clock, &behind)?)));
        let mark = || {
            let mark = self.stands(end, &asks())?;
            let (line, units) = self.now.line(mark)?;
            (line.end == mark).then_some((line, units))
        };
        if let Some([from, to]) = of.change
            && from < to
            && mark().is_some()
            && {
                let asks = asks();
                (start + from..start + to).all(|clock| found(clock, &asks).is_none())
            }
        {
            return Some(BreakHome::Gone);
        }
        if let Some([from, to, all]) = of.letters
            && let Some((line, units, _)) = found(at, &asks())
            && let Some(was) = letters_of_control(self.segments(source)?, at - start)
            && was.len() == all as usize
            && let Some(now) = self.lines.get(line).and_then(|at| {
                let (line, _) = self.now.lines.get(*at)?;
                letters_of_control(self.segments(line)?, units)
            })
            && letters_gone(&was, &now, [from as usize, to as usize])
        {
            return Some(BreakHome::Gone);
        }
        let found_line = left.or(right).map(|(_, (line, ..))| line);
        if found_line.is_none() && mark().is_none() {
            return None;
        }
        if right.is_none() && !of.leads && (of.beside.is_some() || of.closes) {
            // With no word behind it, it stands where the mark of its line does or did: Enter in
            // front of it takes that mark into the new line, a line put behind leaves it.
            let (line, units) = match mark() {
                Some((line, units)) => (line.key.as_deref()?, units),
                None => {
                    let (line, units) = self.now.at(self.up_to(end)?)?;
                    (line?, units)
                }
            };
            return Some(BreakHome::Line(line, [units; 3]));
        }
        let Some(line) = found_line else {
            return Some(BreakHome::Line(mark()?.0.key.as_deref()?, [0; 3]));
        };
        if of.beside.is_none() {
            return Some(BreakHome::Line(line, [u32::MAX, 0, u32::MAX]));
        }
        let in_line = |(_, (of, units, _)): (u32, (&str, u32, bool))| (of == line).then_some(units);
        // A line joined to another begins behind the words of that one.
        let begins = || {
            let before = start
                .checked_sub(1)
                .filter(|clock| *clock >= self.first.clock)?;
            let place = self.up_to(before)?;
            let (of, units) = self.now.at(place)?;
            (of == Some(line)).then_some(units)
        };
        let from = match left {
            Some((_, (_, units, _))) => units + 1,
            None => begins().unwrap_or(0),
        };
        let to = right.and_then(in_line).or_else(|| self.now.width(line))?;
        let next_to = |clock| right.is_some_and(|(right, _)| right == clock);
        let place = match left {
            _ if of.leads => return Some(BreakHome::Line(line, [from; 3])),
            // What is typed at a break stands behind it, or is for the letter before that went.
            Some((clock, (_, _, struck))) if clock + 1 == at && !struck => from,
            None if at == start => from,
            _ if next_to(at) => to,
            _ => {
                let place = self.up_to(at.checked_sub(1)?)?;
                let (of, units) = self.now.at(place)?;
                if of == Some(line) {
                    units.clamp(from, to.max(from))
                } else {
                    to
                }
            }
        };
        Some(BreakHome::Line(line, [place, from, to]))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use docx_parse::serializer::LineBreak;

    /// The breaks of a story: for each line its key and, as `#` and `%`, those in front of it.
    fn gaps<'a>(lines: &[(Option<&'a str>, &str)]) -> Vec<Break<'a>> {
        let held = lines.iter().flat_map(|(before, held)| {
            held.chars().map(|sign| Break {
                place: 0,
                page: sign == '#',
                before: *before,
            })
        });
        held.collect()
    }

    #[test]
    fn each_break_between_two_lines_is_of_the_one_that_holds_it() {
        let of_line = |line: &str| {
            let breaks: &[(bool, u32)] = match line {
                "a" => &[(true, 1), (true, 2)],
                "b" => &[(false, 0), (true, 1)],
                "c" => &[(true, 0), (true, 2)],
                _ => &[],
            };
            let breaks = breaks.iter().map(|(page, at)| LineBreak {
                page: *page,
                closes: *at == 2,
                at: *at,
                change: None,
                letters: None,
            });
            Some((breaks.collect(), Some(2)))
        };
        let lines = [("a", false), ("b", false), ("c", true)];
        let was = gaps(&[
            (Some("a"), ""),
            (Some("b"), "##%"),
            (Some("c"), "#"),
            (None, "#"),
        ]);
        let of = source_breaks(&lines, &was, of_line).unwrap();
        let named: Vec<_> = of.iter().map(|of| (of.line, of.number, of.leads)).collect();
        assert_eq!(
            named,
            [
                ("a", 0, false),
                ("a", 1, false),
                ("b", 0, true),
                ("b", 1, false),
                ("c", 1, false)
            ]
        );
        // One too few, and one of another kind than the source holds.
        let fewer = gaps(&[(Some("b"), "#"), (Some("c"), "#"), (None, "#")]);
        assert!(source_breaks(&lines, &fewer, of_line).is_none());
        let other = gaps(&[(Some("b"), "%#%"), (Some("c"), "#"), (None, "#")]);
        assert!(source_breaks(&lines, &other, of_line).is_none());
    }

    #[test]
    fn a_change_in_a_control_is_gone_when_none_of_its_letters_is_left() {
        let letters = |text: &str| text.encode_utf16().collect::<Vec<_>>();
        let gone = |now: &str| letters_gone(&letters("In12end"), &letters(now), [2, 4]);
        for now in ["Inend", "IXnend", "InXend", "Inen", "end", ""] {
            assert!(gone(now), "{now}");
        }
        for now in ["In12end", "In2end", "X1end", "nX12e"] {
            assert!(!gone(now), "{now}");
        }
        assert!(!letters_gone(&letters("In"), &letters("In"), [2, 2]));
        assert!(!letters_gone(&letters("In"), &letters("In"), [2, 4]));
    }

    #[test]
    fn a_line_keeps_its_own_breaks_and_gets_the_new_ones_in_front() {
        let of = |line, number, at| SourceBreak {
            line,
            number,
            closes: at == 2,
            leads: at == 0,
            beside: Some([at, 2 - at]),
            change: None,
            letters: None,
        };
        let opened = [of("a", 0, 1), of("a", 1, 2), of("b", 0, 0)];
        let home = |of: &SourceBreak<'static>| Some(BreakHome::Line(of.line, [of.beside?[0]; 3]));
        let lines = [("a", 0, [false; 2]), ("b", 1, [false; 2])];
        let tell = |now: &[(Option<&'static str>, &str)], origins: &[Option<u32>]| {
            let told =
                told_breaks(&opened, &gaps(now), origins, &lines, home, |_, _| false).unwrap();
            (told.lines, told.places)
        };
        let own = |kind, line: &str, at| (kind, line.to_owned(), [at; 3]);
        let all = [Some(0), Some(1), Some(2)];
        let same = tell(&[(Some("a"), ""), (Some("b"), "##%")], &all);
        let all_own = [
            own("page", "a", 1),
            own("page", "a", 2),
            own("column", "b", 0),
        ];
        assert_eq!(same, (vec![], all_own.to_vec()));
        let gone = tell(&[(Some("a"), ""), (Some("b"), "#%")], &[Some(1), Some(2)]);
        assert_eq!(gone.0, [(0, vec![0], vec![])]);
        assert_eq!(gone.1, all_own[1..]);
        let new = tell(
            &[(Some("a"), "#"), (Some("b"), "##%")],
            &[None, Some(0), Some(1), Some(2)],
        );
        assert_eq!(new.0, [(0, vec![], vec![true])]);
        // Behind a line put in front of its words, the one that opened `b` stands in front of both.
        let between = tell(
            &[(Some("a"), ""), (Some("new"), "##%"), (Some("b"), "")],
            &all,
        );
        assert_eq!(between.0, [(1, vec![0], vec![])]);
        assert_eq!(between.1[..2], all_own[..2]);
        assert_eq!(between.1[2], own("column", "new", 0));
    }
}
