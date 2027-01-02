//! The permission markers of a paragraph that somebody edited and that took nothing from another, as
//! [`super::carry`] places them, put right by the characters they stood between: the shared document
//! says which of these are left.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::{Range, RangeInclusive};

use crate::paragraph_identity::{Tag, attribute, tags, unescaped};
use crate::serializer::paragraph_ids::{S13StayedUnits, S13WrittenParagraph};
use crate::serializer::unread::restore::{Cut, Line, Paragraph};

use super::MARKERS;

/// The paragraph as the model writes it and as its patch has it, each where a marker moves in it.
pub(super) struct Marked {
    pub(super) written: Option<String>,
    pub(super) patch: Option<String>,
}

pub(super) struct Marker<'x> {
    pub(super) xml: &'x str,
    /// Where `xml` begins in the paragraph it was read from.
    pub(super) at: usize,
    pub(super) id: String,
    pub(super) start: bool,
    /// The unit it stands ahead of, and how many pieces without a unit, such as page breaks, stand
    /// between the unit before and it.
    pub(super) unit: u32,
    pub(super) rank: usize,
}

/// The markers of the paragraph `source` in `carried`, the same one as the model writes it with them
/// as [`super::carry`] places them, and in `patch`, its source with the edits in it. `None` where text
/// came from another paragraph or went to one, or where the place of a marker is not known.
pub(super) fn marked(
    source: &str,
    carried: &str,
    patch: Option<&str>,
    stayed: &S13StayedUnits,
) -> Option<Marked> {
    stayed.alone().then_some(())?;
    let source_tags = tags(source)?;
    let (opened, left_out) = opened_line(source, &source_tags)?;
    (opened.width == stayed.width).then_some(())?;
    let stood = markers(source, &source_tags, &opened)?;
    let opened = (!left_out.is_empty()).then_some(&opened);
    let carried = expanded(carried);
    let carried_tags = tags(&carried)?;
    let line = Line::new(&carried, &carried_tags, &[])?;
    let written = put_right(&carried, &line, &[], opened, &stood, stayed)?;
    let patch = match patch {
        Some(patch) => {
            let patch = expanded(patch);
            let patch_tags = tags(&patch)?;
            let (line, left_out) = opened_line(&patch, &patch_tags)?;
            put_right(&patch, &line, &left_out, opened, &stood, stayed)?
        }
        None => None,
    };
    Some(Marked { written, patch })
}

/// `xml`, the paragraph `line` with markers, with each of them between the characters left of those it
/// `stood` between, or nothing when they are there. `opened` is the paragraph as the file has it, where
/// the model leaves something out of it. `None` where that cannot be told.
fn put_right(
    xml: &str,
    line: &Line<'_, '_>,
    left_out: &[Range<usize>],
    opened: Option<&Line<'_, '_>>,
    stood: &[Marker<'_>],
    stayed: &S13StayedUnits,
) -> Option<Option<String>> {
    let whole = stayed.runs.iter().all(|run| run.width == line.width);
    whole.then_some(())?;
    let xml_tags = tags(xml)?;
    let own = markers(xml, &xml_tags, line)?;
    (own.len() == stood.len()).then_some(())?;
    let mut wanted: Vec<Marker<'_>> = Vec::with_capacity(own.len());
    let mut starts: BTreeMap<&str, (usize, RangeInclusive<u32>)> = BTreeMap::new();
    let mut ended: BTreeSet<&str> = BTreeSet::new();
    for marker in stood {
        let at = |start: bool| {
            let mut own = own.iter();
            own.find(|own| own.id == marker.id && own.start == start)
                .map(|own| own.unit)
        };
        at(marker.start)?;
        let range = at(true).unwrap_or(0)..at(false).unwrap_or(line.width);
        let (mut unit, between) = place(line, opened, stayed, marker, &range)?;
        if marker.start {
            // An end ahead of its start, or two ranges with one ID.
            (!ended.contains(marker.id.as_str())).then_some(())?;
            starts.insert(&marker.id, (wanted.len(), between));
        } else {
            ended.insert(&marker.id);
            // Nothing of the range is left: it stays where it is, unless that is somewhere else.
            if let Some((start, _)) = starts
                .get(marker.id.as_str())
                .filter(|(_, at)| *at == between)
            {
                let inside = between.contains(&range.start) && between.contains(&range.end);
                if inside || unit < wanted[*start].unit {
                    wanted[*start].unit = range.start.clamp(*between.start(), *between.end());
                    unit = range.end.clamp(*between.start(), *between.end());
                }
            }
        }
        wanted.push(Marker {
            unit,
            id: marker.id.clone(),
            ..*marker
        });
    }
    let mut ended_at: Option<(u32, u32)> = None;
    for (marker, wanted) in stood.iter().zip(&mut wanted) {
        let ahead = ended_at.filter(|(at, _)| *at == marker.unit);
        if !marker.start {
            ended_at = Some((marker.unit, wanted.unit));
        } else if let Some((_, ahead)) = ahead {
            // What is typed between two ranges belongs to the one ahead.
            wanted.unit = wanted.unit.max(ahead);
        }
    }
    let same = |(one, other): (&Marker<'_>, &Marker<'_>)| {
        (&one.id, one.start, one.unit) == (&other.id, other.start, other.unit)
    };
    if own.iter().zip(&wanted).all(same) {
        return Some(None);
    }
    Some(Some(replaced(xml, left_out, &own, &wanted)?))
}

/// `xml` with the markers `wanted` instead of its `own`.
fn replaced(
    xml: &str,
    left_out: &[Range<usize>],
    own: &[Marker<'_>],
    wanted: &[Marker<'_>],
) -> Option<String> {
    let mut bare = String::with_capacity(xml.len());
    let mut cursor = 0;
    for marker in own {
        bare.push_str(&xml[cursor..marker.at]);
        cursor = marker.at + marker.xml.len();
    }
    bare.push_str(&xml[cursor..]);
    let bare_tags = tags(&bare)?;
    let puts = match left_out.is_empty() {
        true => put(&Line::new(&bare, &bare_tags, &[])?, wanted)?,
        false => put(&opened_line(&bare, &bare_tags)?.0, wanted)?,
    };
    Some(with(&bare, puts))
}

/// The lines `written` that `source` was split into, with its markers as [`super::carry`] places them
/// in `carried`, each between the two characters it stood between. `None` where nothing moves, and
/// where a character of `source` is gone, came into another order or stands beside one of another
/// paragraph.
pub(super) fn split(
    source: &str,
    written: &[(S13WrittenParagraph, &str)],
    carried: &[Option<String>],
    stayed: &S13StayedUnits,
) -> Option<Vec<Option<String>>> {
    let left: u32 = stayed.runs.iter().map(|run| run.to - run.from).sum();
    let own_text = !stayed.joined_ahead && !stayed.joined_behind;
    (written.len() > 1 && left == stayed.width && own_text).then_some(())?;
    let source_tags = tags(source)?;
    let (opened, left_out) = opened_line(source, &source_tags)?;
    (opened.width == stayed.width).then_some(())?;
    let texts = written.iter().zip(carried);
    let texts: Vec<Cow<'_, str>> = texts
        .map(|((_, text), line)| expanded(line.as_deref().unwrap_or(text)))
        .collect();
    let all_tags: Vec<_> = texts.iter().map(|xml| tags(xml)).collect::<Option<_>>()?;
    let pairs = texts.iter().zip(&all_tags);
    let lines = pairs.map(|(xml, tags)| Line::new(xml, tags, &[]));
    let lines: Vec<Line<'_, '_>> = lines.collect::<Option<_>>()?;
    // Where each character of the source stands now: its line and its unit there.
    let mut places: Vec<(usize, u32)> = Vec::with_capacity(stayed.width as usize);
    for run in &stayed.runs {
        let at = (written.iter()).position(|(paragraph, _)| *paragraph == run.paragraph)?;
        (lines[at].width == run.width).then_some(())?;
        places.extend((0..run.to - run.from).map(|unit| (at, run.at + unit)));
    }
    places.is_sorted().then_some(())?;
    let pairs = texts.iter().zip(&all_tags).zip(&lines);
    let own = pairs.map(|((xml, tags), line)| markers(xml, tags, line));
    let own: Vec<Vec<Marker<'_>>> = own.collect::<Option<_>>()?;
    let mut wanted: Vec<Vec<Marker<'_>>> = lines.iter().map(|_| Vec::new()).collect();
    let (mut ahead, mut moved) = ((0, 0), false);
    let stood = markers(source, &source_tags, &opened)?;
    (own.iter().map(Vec::len).sum::<usize>() == stood.len()).then_some(())?;
    for marker in stood {
        let all = own.iter().enumerate();
        let all = all.flat_map(|(at, own)| own.iter().map(move |own| (at, own)));
        let mut same = all.filter(|(_, own)| (own.start, &own.id) == (marker.start, &marker.id));
        let (Some((at, now)), None) = (same.next(), same.next()) else {
            return None;
        };
        let before = marker.unit.checked_sub(1);
        let low = before.map_or((0, 0), |unit| {
            let (at, unit) = places[unit as usize];
            (at, unit + 1)
        });
        let last = lines.len() - 1;
        let behind = places.get(marker.unit as usize).copied();
        let high = behind.unwrap_or((last, lines[last].width));
        // What the model leaves out comes back behind the character it stood behind, or ahead of the
        // first one: a marker between the two stays in the line of that character.
        let from = opened.starts.partition_point(|start| *start < marker.unit);
        let next = opened.pieces[from..].iter().find(|piece| piece.width > 0);
        let next = next.map_or(source.len(), |piece| piece.span.start);
        let holds = |span: Range<usize>| left_out.iter().any(|gone| span.contains(&gone.start));
        let (low, high) = match before {
            Some(_) if holds(marker.at..next) => (low, high.min((low.0, lines[low.0].width))),
            None if behind.is_some() && holds(0..marker.at) => ((high.0, 0), high),
            _ => (low, high),
        };
        let now = (at, now.unit);
        // What was typed there goes into the range.
        let place = match marker.start {
            _ if low <= now && now <= high => now,
            true => low,
            false => high,
        };
        let place = place.max(ahead);
        (ahead, moved) = (place, moved || place != now);
        wanted[place.0].push(Marker {
            unit: place.1,
            ..marker
        });
    }
    moved.then_some(())?;
    let key = |marker: &Marker<'_>| (marker.start, marker.id.clone(), marker.unit);
    let lines = own.iter().zip(&wanted).zip(texts.iter().zip(carried));
    lines
        .map(|((own, wanted), (xml, carried))| {
            match own.iter().map(key).eq(wanted.iter().map(key)) {
                true => Some(carried.clone()),
                false => Some(Some(replaced(xml, &[], own, wanted)?)),
            }
        })
        .collect()
}

/// Whether the permission `id`, which opened the paragraph `source` or has its ends in it, opens in
/// `written`, which an edit made of it, no character that was shut, and what was put in only where
/// all it took the place of was open. `None` where that is not known.
pub(super) fn stays_shut(
    source: &str,
    written: &str,
    id: &str,
    stayed: &S13StayedUnits,
) -> Option<bool> {
    let (source, written) = (expanded(source), expanded(written));
    let (source_tags, written_tags) = (tags(&source)?, tags(&written)?);
    let (was, _) = opened_line(&source, &source_tags)?;
    let whole = |now: &Line<'_, '_>| stayed.runs.iter().all(|run| run.width == now.width);
    let now = match Line::new(&written, &written_tags, &[]).filter(whole) {
        Some(now) => now,
        None => opened_line(&written, &written_tags)
            .map(|(now, _)| now)
            .filter(whole)?,
    };
    (stayed.alone() && was.width == stayed.width).then_some(())?;
    let open = |markers: Vec<Marker<'_>>, width| {
        let end = |start| (markers.iter()).find(|at| at.start == start && at.id == id);
        end(true).map_or(0, |at| at.unit)..end(false).map_or(width, |at| at.unit)
    };
    let had = open(markers(&source, &source_tags, &was)?, was.width);
    let has = open(markers(&written, &written_tags, &now)?, now.width);
    let opens = |units: Range<u32>| units.start.max(has.start) < units.end.min(has.end);
    let held = |units: Range<u32>| had.start <= units.start && units.end <= had.end;
    let (mut from, mut at) = (0, 0);
    for run in &stayed.runs {
        (from <= run.from && at <= run.at).then_some(())?;
        let end = run.at + run.to - run.from;
        let source = |unit: u32| run.from + unit.clamp(run.at, end) - run.at;
        if opens(at..run.at) && !held(from..run.from)
            || opens(run.at..end) && !held(source(has.start)..source(has.end))
        {
            return Some(false);
        }
        (from, at) = (run.to, end);
    }
    Some(!opens(at..now.width) || held(from..was.width))
}

/// Whether [`stays_shut`] holds for every permission with a marker in `written`.
pub(super) fn all_stay_shut(source: &str, written: &str, stayed: &S13StayedUnits) -> bool {
    super::read(written).is_some_and(|line| {
        (line.markers.iter()).all(|at| stays_shut(source, written, &at.id, stayed) == Some(true))
    })
}

/// A paragraph as the file has it, and the parts of it the model leaves out.
pub(super) fn opened_line<'t, 'a>(
    xml: &'a str,
    tags: &'t [Tag<'a>],
) -> Option<(Line<'t, 'a>, Vec<Range<usize>>)> {
    let paragraph = Paragraph::new(xml, tags)?;
    let left_out = match crate::xml::reads_fields_in_changes() {
        // Where that cannot be told it may be nothing: the width of the line says so.
        true => paragraph.left_out_spans(true).unwrap_or_default(),
        false => paragraph.left_out_spans(false)?,
    };
    Some((Line::new(xml, tags, &left_out)?, left_out))
}

/// `xml` with an empty paragraph as a start and an end tag.
fn expanded(xml: &str) -> Cow<'_, str> {
    match xml.strip_suffix("/>") {
        Some(open) if !open.contains('>') => Cow::Owned(format!("{}></w:p>", open.trim_end())),
        _ => Cow::Borrowed(xml),
    }
}

/// The markers of `xml`, one in a part the model leaves out at the unit that part stands ahead of.
/// `None` where one stands in something the model reads as one object.
pub(super) fn markers<'x>(
    xml: &'x str,
    tags: &[Tag<'_>],
    line: &Line<'_, '_>,
) -> Option<Vec<Marker<'x>>> {
    let inside = |at: usize| {
        let holds = |span: &Range<usize>| span.start < at && at < span.end;
        line.pieces.iter().any(|piece| holds(&piece.span))
    };
    let mut markers = Vec::new();
    for (index, tag) in tags.iter().enumerate() {
        if tag.end || !MARKERS.contains(&tag.name) {
            continue;
        }
        (!inside(tag.range.start)).then_some(())?;
        let closes = |end: &&Tag<'_>| end.end && end.name == tag.name;
        let end = match tag.empty {
            true => tag,
            false => tags[index + 1..].iter().find(closes)?,
        };
        let next = (line.pieces).partition_point(|piece| piece.span.start < tag.range.start);
        let id = attribute(tag, "w:id").and_then(|range| unescaped(xml, range));
        markers.push(Marker {
            xml: &xml[tag.range.start..end.range.end],
            at: tag.range.start,
            id: id.unwrap_or_default(),
            start: tag.name == "w:permStart",
            unit: line.starts.get(next).copied().unwrap_or(line.width),
            rank: (line.pieces[..next].iter().rev())
                .take_while(|piece| piece.width == 0)
                .count(),
        });
    }
    Some(markers)
}

/// The unit of `line` that `marker` goes ahead of, by where it stood, and the units it can go ahead of:
/// those between the nearest character left ahead of it and the nearest one left behind it. What is new
/// there is in the range where `range`, the one the line has, holds it. Where that is not next to the
/// characters left, it goes to the side of the text that went from there, and where none did, what is
/// typed at the edge of the range goes into it, up to the end of its run. Where the characters there
/// are the ones of `opened`, deleted and brought back, it goes between the two it stood between.
fn place(
    line: &Line<'_, '_>,
    opened: Option<&Line<'_, '_>>,
    stayed: &S13StayedUnits,
    marker: &Marker<'_>,
    range: &Range<u32>,
) -> Option<(u32, RangeInclusive<u32>)> {
    let unit = marker.unit;
    let left = stayed.runs.iter().rfind(|run| run.from < unit);
    let (left, low) = left.map_or((0, 0), |run| {
        let left = unit.min(run.to);
        (left, run.at + left - run.from)
    });
    let right = stayed.runs.iter().find(|run| run.to > unit);
    let (right, high) = right.map_or((stayed.width, line.width), |run| {
        let right = unit.max(run.from);
        (right, run.at + right - run.from)
    });
    (low <= high).then_some(())?;
    let held = low.max(range.start)..high.min(range.end);
    let (own, inner, outer) = match marker.start {
        true => (range.start, held.start, high),
        false => (range.end, held.end, low),
    };
    let between = (low..=high).contains(&own);
    let same = |opened: &Line<'_, '_>| opened.shown(left..right).eq(line.shown(low..high));
    let back = || opened.is_some_and(same);
    let place = match (left < unit, unit < right) {
        _ if !between && left < right && back() => low + unit - left,
        _ if own == outer || between && !held.is_empty() => own,
        (true, true) if held.is_empty() => outer,
        (true, true) => inner,
        (true, false) => high,
        (false, true) => low,
        (false, false) => {
            let mut edges = (low..=high).filter(|unit| runs_meet(line, *unit));
            match marker.start {
                true => edges.next().unwrap_or(low),
                false => edges.next_back().unwrap_or(high),
            }
        }
    };
    Some((place, low..=high))
}

/// Whether two runs meet ahead of `unit`, or the paragraph begins or ends there.
fn runs_meet(line: &Line<'_, '_>, unit: u32) -> bool {
    let from = line.starts.partition_point(|start| *start < unit);
    let shown = |piece: &&crate::serializer::unread::restore::Piece| piece.width > 0;
    let ahead = line.pieces[..from].iter().rfind(shown);
    let behind = line.pieces[from..].iter().find(shown);
    match (ahead.map(|piece| piece.run), behind.map(|piece| piece.run)) {
        (Some(Some(ahead)), Some(Some(behind))) => ahead != behind,
        _ => true,
    }
}

/// Where each of `markers` is written, by the place in the XML of `line`. An end never comes ahead of
/// its start.
fn put(line: &Line<'_, '_>, markers: &[Marker<'_>]) -> Option<BTreeMap<usize, (Cut, String)>> {
    let mut puts: BTreeMap<usize, (Cut, String)> = BTreeMap::new();
    let mut starts: HashMap<&str, usize> = HashMap::new();
    for marker in markers {
        let cut = cut(line, marker)?;
        let mut at = cut.at;
        if marker.start {
            starts.insert(&marker.id, at);
        } else if let Some(start) = starts.get(marker.id.as_str()) {
            at = at.max(*start);
        }
        let (_, xml) = puts.entry(at).or_insert((cut, String::new()));
        xml.push_str(marker.xml);
    }
    Some(puts)
}

/// The place in the XML of `line` for `marker`: beside the piece its range holds, and beside a link or
/// change that begins or ends there. A second run may not have the id of a tracked change in its
/// properties: the range gets smaller, up to the next run.
pub(super) fn cut(line: &Line<'_, '_>, marker: &Marker<'_>) -> Option<Cut> {
    let (mut unit, mut rank) = (marker.unit, marker.rank);
    loop {
        let from = line.starts.partition_point(|start| *start < unit);
        let without = line.pieces[from..]
            .iter()
            .take_while(|piece| piece.width == 0);
        let behind = from + rank.min(without.count());
        let cut = match behind.checked_sub(1) {
            _ if marker.start && behind < line.pieces.len() => line.cut_beside(behind, false),
            Some(ahead) => line.cut_beside(ahead, true),
            None if behind < line.pieces.len() => line.cut_beside(behind, false),
            None => line.content_end(),
        };
        if !cut.splits || !cut.open.contains("w:id=") {
            return Some(cut);
        }
        unit = if marker.start {
            unit + 1
        } else {
            unit.checked_sub(1)?
        };
        rank = 0;
    }
}

/// `xml` with `puts`, each at its place.
fn with(xml: &str, puts: BTreeMap<usize, (Cut, String)>) -> String {
    let mut edits: BTreeMap<usize, String> = (puts.values())
        .filter_map(|(cut, _)| Some((cut.space?, r#" xml:space="preserve""#.to_owned())))
        .collect();
    for (at, (cut, markers)) in puts {
        edits.insert(at, [cut.close, markers, cut.open].concat());
    }
    let mut output = String::with_capacity(xml.len() + 256);
    let mut cursor = 0;
    for (at, edit) in edits {
        output.push_str(&xml[cursor..at]);
        output.push_str(&edit);
        cursor = at;
    }
    output.push_str(&xml[cursor..]);
    output
}
