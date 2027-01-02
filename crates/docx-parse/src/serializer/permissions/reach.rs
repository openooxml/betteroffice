//! Which permissions of a written part would let somebody edit what its source keeps locked.

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use crate::paragraph_identity::{attribute, paragraph_occurrences, tags, unescaped};

use crate::serializer::context::RecordedParagraphs;
use crate::serializer::paragraph_ids::S13StayedUnits;
use crate::serializer::splice::{paragraph_span, recorded_entries};

struct Reach {
    span: Range<usize>,
    /// The columns it opens of the table it starts in, when it names some.
    columns: Option<(usize, Range<usize>)>,
}

/// The cells around a line, outermost first: the number of each one's table and its own in its row.
type Cells = Vec<(usize, usize)>;

/// What each permission opens: all from its start to its end, whatever cells lie between. One
/// that lacks either opens nothing.
fn reaches(xml: &str) -> Option<BTreeMap<String, Vec<Reach>>> {
    let mut starts = BTreeMap::new();
    let mut reaches: BTreeMap<String, Vec<Reach>> = BTreeMap::new();
    let mut tables = (0usize, Vec::new());
    for tag in tags(xml)? {
        if tag.name == "w:tbl" {
            if tag.end {
                tables.1.pop()?;
            } else {
                tables.1.push(tables.0);
                tables.0 += 1;
            }
        }
        if tag.end || !super::MARKERS.contains(&tag.name) {
            continue;
        }
        let id = unescaped(xml, attribute(&tag, "w:id")?)?;
        if tag.name == super::MARKERS[0] {
            let column = |name| {
                unescaped(xml, attribute(&tag, name)?)?
                    .parse::<usize>()
                    .ok()
            };
            let columns = match (attribute(&tag, "w:colFirst"), tables.1.last()) {
                (Some(_), Some(&table)) => {
                    let last = column("w:colLast")?;
                    Some((table, column("w:colFirst")?..last.checked_add(1)?))
                }
                _ => None,
            };
            starts.entry(id).or_insert((tag.range.end, columns));
        } else if let Some((start, columns)) = starts.remove(&id) {
            let span = start..tag.range.start;
            reaches.entry(id).or_default().push(Reach { span, columns });
        }
    }
    Some(reaches)
}

/// The cells around each paragraph of `xml`, by where it starts. Word counts the cells of a row,
/// whatever columns of the grid they cover.
fn cells(xml: &str) -> Option<BTreeMap<usize, Cells>> {
    let mut lines = BTreeMap::new();
    let mut tables = 0;
    let mut open: Vec<(usize, usize)> = Vec::new();
    for tag in tags(xml)? {
        match (tag.name, tag.end) {
            ("w:tbl", false) => {
                open.push((tables, 0));
                tables += 1;
            }
            ("w:tbl", true) => drop(open.pop()?),
            ("w:tr", false) => open.last_mut()?.1 = 0,
            ("w:tc", true) => open.last_mut()?.1 += 1,
            ("w:p", false) => drop(lines.insert(tag.range.start, open.clone())),
            _ => {}
        }
    }
    Some(lines)
}

/// Whether the line in `cells` stands in one of `columns`.
fn in_columns(columns: &Option<(usize, Range<usize>)>, cells: Option<&Cells>) -> bool {
    columns.as_ref().is_none_or(|(table, columns)| {
        cells.is_some_and(|cells| {
            (cells.iter()).any(|(at, cell)| at == table && columns.contains(cell))
        })
    })
}

/// Where `reach` opens the line `line`, counted from the start of the line.
fn within(reach: &Range<usize>, line: &Range<usize>) -> Option<Range<usize>> {
    let part = reach.start.max(line.start)..reach.end.min(line.end);
    (part.start < part.end).then(|| part.start - line.start..part.end - line.start)
}

/// The text of the line `xml`, and the part of it the permission `id` opens, which reaches it and
/// whose ends may stand in it.
fn open_part(xml: &str, id: &str, reached: bool) -> Option<(Vec<char>, Range<usize>)> {
    let line = super::read(xml)?;
    let end = |start| (line.markers.iter()).find(|at| at.start == start && at.id == id);
    let start = end(true).map_or(0, |at| at.offset);
    let stop = end(false).map_or(line.text.len(), |at| at.offset);
    let part = if reached { start..stop } else { 0..0 };
    Some((line.text, part))
}

/// Whether the line `xml` holds an end of the permission `id`.
fn holds_end(xml: &str, id: &str) -> bool {
    super::read(xml).is_some_and(|line| line.markers.iter().any(|at| at.id == id))
}

/// Whether the text that stayed in front of an edit of a line and behind it is open only where it
/// was.
fn keeps_shut(
    (was, had): (Vec<char>, Range<usize>),
    (now, has): (Vec<char>, Range<usize>),
) -> bool {
    let same = |(was, now): &(&char, &char)| was == now;
    let front = was.iter().zip(&now).take_while(same).count();
    let back = (was[front..].iter().rev().zip(now[front..].iter().rev()))
        .take_while(same)
        .count();
    let behind = |at| (was.len() - 1 - at, now.len() - 1 - at);
    ((0..front).map(|at| (at, at)))
        .chain((0..back).map(behind))
        .all(|(was, now)| !has.contains(&now) || had.contains(&was))
}

/// The permissions of `output` that open more than in `source`. Each line one reaches has to
/// stand as it did there, open at least as far, or be new and empty. Where the marks were
/// `placed` with a changed line, only the text that stayed in it is asked; where a permission
/// reached one of its `own`, which hold nothing of another line, each character of it. That does
/// not go for a passage for some columns in the `merged` rows, where it may reach what another cell
/// held, nor for the `lost` ones, which that text does not hold.
pub(crate) fn opened(
    source: &str,
    output: &str,
    recorded: &RecordedParagraphs,
    placed: bool,
    own: &BTreeMap<u32, &S13StayedUnits>,
    merged: &[Range<usize>],
    lost: &BTreeSet<String>,
) -> Option<BTreeSet<String>> {
    let has = reaches(output)?;
    if has.is_empty() {
        return Some(BTreeSet::new());
    }
    let had = reaches(source)?;
    let mut lines = BTreeMap::new();
    for line in paragraph_occurrences(source)? {
        lines.insert(line.ordinal, paragraph_span(source, &line)?);
    }
    let mut written: Vec<(Range<usize>, Option<u32>)> = Vec::new();
    for (line, entry) in paragraph_occurrences(output)?
        .iter()
        .zip(recorded_entries(output, recorded)?)
    {
        // A line inside another one, in a text box, is compared with that one.
        if (written.last()).is_none_or(|(outer, _)| line.tag.start >= outer.end) {
            let ordinal = entry.and_then(|entry| recorded.order[entry]);
            written.push((paragraph_span(output, line)?, ordinal));
        }
    }
    let named = |reaches: &BTreeMap<String, Vec<Reach>>| {
        (reaches.values().flatten()).any(|reach| reach.columns.is_some())
    };
    let [source_cells, output_cells] = if named(&has) || named(&had) {
        [cells(source)?, cells(output)?]
    } else {
        Default::default()
    };
    let mut opened = BTreeSet::new();
    for (id, reaches) in &has {
        let had = had.get(id).map_or(&[][..], Vec::as_slice);
        // Where the source opened the line `was`.
        let before = |was: &Range<usize>| {
            (had.iter())
                .filter(|reach| in_columns(&reach.columns, source_cells.get(&was.start)))
                .find_map(|reach| within(&reach.span, was))
        };
        let stays = !lost.contains(id);
        let placed = placed && stays;
        for Reach { span, columns } in reaches {
            let may_reach =
                |row: &dyn Fn(&Range<usize>) -> bool| columns.is_some() && merged.iter().any(row);
            let as_before = |(line, ordinal): &(Range<usize>, Option<u32>)| {
                let open = within(span, line)
                    .filter(|_| in_columns(columns, output_cells.get(&line.start)));
                let Some(open) = open else {
                    return Some(true);
                };
                let xml = &output[line.clone()];
                let Some(ordinal) = ordinal else {
                    let empty = tags(xml)?.iter().all(|tag| tag.name != "w:r");
                    return Some(placed && !may_reach(&|_| true) || empty);
                };
                let was = lines.get(ordinal)?;
                if source[was.clone()] == *xml {
                    let was = before(was)?;
                    return Some(was.start <= open.start && open.end <= was.end);
                }
                if may_reach(&|row| row.contains(&was.start)) {
                    return Some(false);
                }
                let line = &source[was.clone()];
                let reached = before(was).is_some();
                if placed {
                    let edit = open_part(line, id, reached).zip(open_part(xml, id, true));
                    return Some(edit.is_none_or(|(was, now)| keeps_shut(was, now)));
                }
                let held = reached || columns.is_none() && holds_end(line, id);
                let units = own.get(ordinal).filter(|_| stays && held)?;
                super::by_letter::stays_shut(line, xml, id, units)
            };
            let first = written.partition_point(|(line, _)| line.end <= span.start);
            let mut reached =
                (written[first..].iter()).take_while(|(line, _)| line.start < span.end);
            if !reached.all(|line| as_before(line) == Some(true)) {
                opened.insert(id.clone());
            }
        }
    }
    Some(opened)
}

/// The permissions of `xml` for some columns of a table.
pub(crate) fn for_columns(xml: &str) -> Option<BTreeSet<String>> {
    (tags(xml)?.iter())
        .filter(|tag| tag.name == super::MARKERS[0] && attribute(tag, "w:colFirst").is_some())
        .map(|tag| unescaped(xml, attribute(tag, "w:id")?))
        .collect()
}

/// The permissions with an end that stands in none of the `lines` of `xml`.
pub(crate) fn outside(xml: &str, lines: &BTreeMap<u32, Range<usize>>) -> Option<BTreeSet<String>> {
    (tags(xml)?.iter())
        .filter(|tag| !tag.end && super::MARKERS.contains(&tag.name))
        .filter(|tag| !lines.values().any(|line| line.contains(&tag.range.start)))
        .map(|tag| unescaped(xml, attribute(tag, "w:id")?))
        .collect()
}

/// The permissions with an end that stands in no line of `xml`.
pub(crate) fn beside_lines(xml: &str) -> Option<BTreeSet<String>> {
    let mut beside = BTreeSet::new();
    let mut lines = 0usize;
    for tag in tags(xml)? {
        if tag.name == "w:p" && !tag.empty {
            lines = if tag.end {
                lines.checked_sub(1)?
            } else {
                lines + 1
            };
        } else if lines == 0 && !tag.end && super::MARKERS.contains(&tag.name) {
            beside.insert(unescaped(xml, attribute(&tag, "w:id")?)?);
        }
    }
    Some(beside)
}

/// `xml` without both ends of the permissions `ids`.
pub(crate) fn without(xml: &str, ids: &BTreeSet<String>) -> Option<String> {
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for tag in tags(xml)? {
        if super::MARKERS.contains(&tag.name)
            && !tag.end
            && ids.contains(&unescaped(xml, attribute(&tag, "w:id")?)?)
        {
            tag.empty.then_some(())?;
            output.push_str(&xml[cursor..tag.range.start]);
            cursor = tag.range.end;
        }
    }
    output.push_str(&xml[cursor..]);
    Some(output)
}
