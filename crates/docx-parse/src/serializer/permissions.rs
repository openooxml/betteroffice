//! Permission range markers, which the model does not keep, carried from a story part's source
//! paragraphs into the paragraphs a save writes for them.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::Range;

use crate::paragraph_identity::{attribute, paragraph_occurrences, tags, unescaped};

use super::context::RecordedParagraphs;
use super::paragraph_ids::{S13SplicedPart, S13StayedUnits, S13WrittenParagraph};
use super::splice::{POSITIONED, holds_whole_permissions, paragraph_span};

mod by_letter;
mod joint;
mod reach;

pub(crate) use joint::marks_at_joints;
pub(crate) use reach::{beside_lines, for_columns, opened, outside, without};

const MARKERS: [&str; 2] = ["w:permStart", "w:permEnd"];

/// The text that stands between two paragraphs read as one.
const SEPARATOR: char = '\u{2029}';

/// The most insertions and deletions [`edits`] looks for before it takes everything between
/// the common prefix and suffix as one edit.
const EDIT_LIMIT: usize = 256;

pub(crate) fn has_markers(xml: &str) -> bool {
    MARKERS.iter().any(|marker| xml.contains(marker))
}

/// A recorded paragraph: written from the source paragraph with this ordinal, or the one at
/// this index of those written without one.
#[derive(Clone, Copy)]
enum Slot {
    Written(u32),
    Inserted(usize),
}

impl Slot {
    fn paragraph(self) -> S13WrittenParagraph {
        match self {
            Self::Written(ordinal) => S13WrittenParagraph::Source(ordinal),
            Self::Inserted(index) => S13WrittenParagraph::Inserted(index as u32),
        }
    }
}

pub(crate) fn token_prefix(source: &str) -> String {
    let mut prefix = "<!--bo-paragraph ".to_owned();
    while source.contains(&prefix) {
        prefix.push('_');
    }
    prefix
}

/// The comment before the paragraph recorded at `position` in writing order.
pub(crate) fn token(prefix: &str, position: usize) -> String {
    format!("{prefix}{position}-->")
}

/// Carries the permission markers of the paragraphs of `source` into those `recorded` holds
/// for `part` (see [`placements`]), and into `serialized`, which holds each right after its
/// [`token`] when `source` holds a marker, and drops the tokens. A paragraph of `patched` keeps its
/// own, or has them where [`by_letter`] tells their place.
pub(crate) fn keep(
    source: &str,
    part: &S13SplicedPart,
    recorded: &mut RecordedParagraphs,
    serialized: &mut String,
    patched: &mut BTreeMap<u32, String>,
) {
    let Some(prefix) = recorded.token_prefix.as_deref() else {
        return;
    };
    let replacements = placements(source, part, recorded, serialized, patched).unwrap_or_default();
    let mut output = String::with_capacity(serialized.len() + 256);
    let mut cursor = 0;
    let mut inserted = 0;
    let mut updates = Vec::new();
    for (position, entry) in recorded.order.iter().enumerate() {
        let (slot, old) = match *entry {
            Some(ordinal) => (Slot::Written(ordinal), recorded.written.get(&ordinal)),
            None => {
                inserted += 1;
                (
                    Slot::Inserted(inserted - 1),
                    recorded.inserted.get(inserted - 1),
                )
            }
        };
        let token = token(prefix, position);
        let Some(found) = serialized[cursor..].find(&token) else {
            continue;
        };
        output.push_str(&serialized[cursor..cursor + found]);
        cursor += found + token.len();
        if let Some(new) = replacements.get(&position) {
            if let Some(old) = old.filter(|old| serialized[cursor..].starts_with(old.as_str())) {
                output.push_str(new);
                cursor += old.len();
            }
            updates.push((slot, new.clone()));
        }
    }
    output.push_str(&serialized[cursor..]);
    *serialized = output;
    for (slot, new) in updates {
        match slot {
            Slot::Written(ordinal) => {
                recorded.written.insert(ordinal, new);
            }
            Slot::Inserted(index) => recorded.inserted[index] = new,
        }
    }
}

/// The cell each paragraph of `recorded` stands in, in writing order, as a number of its own, 0
/// outside all. `serialized` holds each right after its [`token`].
fn cells(serialized: &str, recorded: &RecordedParagraphs) -> Vec<usize> {
    let prefix = recorded.token_prefix.as_deref().unwrap_or_default();
    let mut cells = Vec::with_capacity(recorded.order.len());
    let mut open = Vec::new();
    let (mut cursor, mut inserted, mut last) = (0, 0, 0);
    for (position, entry) in recorded.order.iter().enumerate() {
        let xml = match entry {
            Some(ordinal) => recorded.written.get(ordinal),
            None => {
                inserted += 1;
                recorded.inserted.get(inserted - 1)
            }
        };
        let token = token(prefix, position);
        if let Some(at) = serialized[cursor..].find(&token) {
            for (tag, _) in serialized[cursor..cursor + at].match_indices("w:tc>") {
                let ahead = &serialized[..cursor + tag];
                if ahead.ends_with("</") {
                    open.pop();
                } else if ahead.ends_with('<') {
                    last += 1;
                    open.push(last);
                }
            }
            cursor += at + token.len();
            if let Some(xml) = xml.filter(|xml| serialized[cursor..].starts_with(xml.as_str())) {
                cursor += xml.len();
            }
        }
        cells.push(open.last().copied().unwrap_or_default());
    }
    cells
}

/// The XML with permission markers of each paragraph `recorded` holds for `part` that takes
/// one, by its position in writing order; `None` when none does. Each paragraph written from a
/// source paragraph takes, as one text, that paragraph and the removed ones whose nearest
/// written paragraph it is (the one before them, else after), and places their markers in
/// itself and the paragraphs written without a source paragraph that follow it, before the
/// next one written from one. Paragraphs of groups without markers are not read. A range that
/// lies whole in the removed cells of one table goes with them, and a deleted table leaves the
/// other markers in its place.
fn placements(
    source: &str,
    part: &S13SplicedPart,
    recorded: &RecordedParagraphs,
    serialized: &str,
    patched: &mut BTreeMap<u32, String>,
) -> Option<BTreeMap<usize, String>> {
    let occurrences = paragraph_occurrences(source)?;
    let xml = |ordinal: u32| {
        occurrences
            .get(ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == ordinal)
            .and_then(|occurrence| paragraph_span(source, occurrence))
            .map(|span| &source[span])
    };
    let written: BTreeSet<u32> = recorded.written.keys().copied().collect();
    let mut taken: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
    let tables = super::table_splice::patched_paragraphs(source, &part.table_patches)?;
    let gone: Vec<_> = tables
        .into_iter()
        .filter(|(table, deleted)| {
            let removed = part
                .removed
                .iter()
                .filter(|ordinal| table.contains(ordinal));
            *deleted
                || holds_whole_permissions(
                    &removed
                        .filter_map(|&ordinal| xml(ordinal))
                        .collect::<String>(),
                )
        })
        .collect();
    for &ordinal in &part.removed {
        if gone.iter().any(|(table, _)| table.contains(&ordinal)) {
            continue;
        }
        let taker = written
            .range(..ordinal)
            .next_back()
            .or_else(|| written.range(ordinal..).next());
        if let Some(&taker) = taker {
            taken.entry(taker).or_default().push(ordinal);
        }
    }
    let mut sources: BTreeMap<u32, Vec<&str>> = BTreeMap::new();
    for &ordinal in &written {
        let mut ordinals = taken.remove(&ordinal).unwrap_or_default();
        ordinals.push(ordinal);
        crate::sort::sort(&mut ordinals);
        let paragraphs: Vec<&str> = ordinals.into_iter().filter_map(&xml).collect();
        if paragraphs.iter().any(|paragraph| has_markers(paragraph)) {
            sources.insert(ordinal, paragraphs);
        }
    }
    if sources.is_empty() {
        return None;
    }
    let mut slots = Vec::with_capacity(recorded.order.len());
    let mut groups: BTreeMap<u32, Vec<usize>> = BTreeMap::new();
    let mut leading = Vec::new();
    let mut current = None;
    let mut inserted = 0;
    for entry in &recorded.order {
        let position = slots.len();
        match *entry {
            Some(ordinal) => {
                slots.push(Slot::Written(ordinal));
                current = Some(ordinal);
                if sources.contains_key(&ordinal) {
                    let group = groups.entry(ordinal).or_default();
                    group.append(&mut leading);
                    group.push(position);
                }
                leading.clear();
            }
            None => {
                slots.push(Slot::Inserted(inserted));
                inserted += 1;
                match current {
                    Some(ordinal) => {
                        if let Some(group) = groups.get_mut(&ordinal) {
                            group.push(position);
                        }
                    }
                    None => leading.push(position),
                }
            }
        }
    }
    let text = |slot: Slot| match slot {
        Slot::Written(ordinal) => recorded.written.get(&ordinal).map(String::as_str),
        Slot::Inserted(index) => recorded.inserted.get(index).map(String::as_str),
    };
    let stayed: HashMap<u32, &S13StayedUnits> = (part.stayed.iter())
        .map(|stayed| (stayed.ordinal, stayed))
        .collect();
    let place = |ordinal: u32, positions: &[usize], patched: &BTreeMap<u32, String>| {
        let written = positions
            .iter()
            .map(|&position| text(slots[position]))
            .collect::<Option<Vec<&str>>>()?;
        let (sources, stayed) = (&sources[&ordinal][..], stayed.get(&ordinal));
        let mut carried = carry(sources, &written);
        let mut patch = None;
        if let ([source], [Some(carried)], Some(stayed)) = (sources, &mut carried[..], stayed) {
            let own = patched.get(&ordinal).map(String::as_str);
            if let Some(marked) = by_letter::marked(source, carried, own, stayed) {
                if let Some(written) = marked.written {
                    *carried = written;
                }
                patch = marked.patch;
            }
        } else if let ([source], Some(stayed)) = (sources, stayed) {
            let lines = positions.iter().map(|&at| slots[at].paragraph());
            let lines: Vec<_> = lines.zip(written).collect();
            carried = by_letter::split(source, &lines, &carried, stayed).unwrap_or(carried);
        }
        Some((carried, patch))
    };
    let cells = cells(serialized, recorded);
    let mut replacements: BTreeMap<usize, String> = BTreeMap::new();
    for (ordinal, mut positions) in groups {
        let Some((mut carried, mut patch)) = place(ordinal, &positions, patched) else {
            continue;
        };
        // Markers of a line that took no other one stay in its cell, where that opens nothing.
        let own = (positions.iter()).find(|&&at| matches!(slots[at], Slot::Written(_)));
        let home = own.map_or(0, |&at| cells[at]);
        let left = |(&at, line): (&usize, &Option<String>)| {
            cells[at] != home && line.as_deref().is_some_and(has_markers)
        };
        if let [source] = sources[&ordinal][..]
            && positions.iter().zip(&carried).any(left)
        {
            let in_cell = positions.iter().copied().filter(|&at| cells[at] == home);
            let in_cell: Vec<usize> = in_cell.collect();
            if let Some(again) = place(ordinal, &in_cell, patched)
                && let ([Some(line)], Some(stayed)) = (&again.0[..], stayed.get(&ordinal))
                && by_letter::all_stay_shut(source, line, stayed)
            {
                positions = in_cell;
                (carried, patch) = again;
            }
        }
        patched.extend(patch.map(|xml| (ordinal, xml)));
        for (position, carried) in positions.iter().zip(carried) {
            if let Some(carried) = carried {
                replacements.insert(*position, carried);
            }
        }
    }
    Some(replacements)
}

/// A permission marker: the offset in its paragraph's text it sits at, how many empty siblings
/// precede it there, its kind and decoded ID, and its markup.
struct Marker<'x> {
    offset: usize,
    rank: usize,
    start: bool,
    id: String,
    xml: &'x str,
}

/// A paragraph read once: its text, positioned run content each as one character; its
/// permission markers at any depth; and the gaps between its children after its properties,
/// each as the byte it starts at and the text offset it holds, in order.
#[derive(Default)]
struct Reading<'x> {
    text: Vec<char>,
    markers: Vec<Marker<'x>>,
    gaps: Vec<(usize, usize)>,
}

fn read(xml: &str) -> Option<Reading<'_>> {
    let mut reading = Reading::default();
    let mut depth = 0usize;
    let mut in_text = 0usize;
    let mut in_properties = 0usize;
    let mut previous = 0;
    let mut child = None;
    let mut open_marker: Option<(usize, usize)> = None;
    let mut empty_run = (0, 0);
    for tag in tags(xml)? {
        if in_text > 0 {
            reading
                .text
                .extend(unescaped(xml, previous..tag.range.start)?.chars());
        }
        previous = tag.range.end;
        let text = matches!(tag.name, "w:t" | "w:delText");
        let properties = tag.name.ends_with("Pr");
        let offset = reading.text.len();
        if tag.end {
            depth = depth.checked_sub(1)?;
            if text {
                in_text = in_text.saturating_sub(1);
            } else if properties {
                in_properties = in_properties.saturating_sub(1);
            }
            if let Some((index, start)) = open_marker.take() {
                reading.markers.get_mut(index)?.xml = &xml[start..tag.range.end];
            }
        } else if depth == 0 {
            if !reading.gaps.is_empty() || tag.name != "w:p" || tag.empty {
                return None;
            }
            reading.gaps.push((tag.range.end, 0));
            depth = 1;
            continue;
        } else {
            if depth == 1 {
                child = Some((tag.name, offset));
            }
            if MARKERS.contains(&tag.name) {
                if !tag.empty {
                    open_marker = Some((reading.markers.len(), tag.range.start));
                }
                reading.markers.push(Marker {
                    offset,
                    rank: if empty_run.0 == offset {
                        empty_run.1
                    } else {
                        0
                    },
                    start: tag.name == "w:permStart",
                    id: attribute(&tag, "w:id")
                        .and_then(|range| unescaped(xml, range))
                        .unwrap_or_default(),
                    xml: &xml[tag.range.clone()],
                });
            }
            if properties {
                in_properties += usize::from(!tag.empty);
            } else if text {
                in_text += usize::from(!tag.empty);
            } else if in_properties == 0
                && let Some(index) = POSITIONED.iter().position(|name| *name == tag.name)
            {
                reading.text.push(char::from_u32(0xE000 + index as u32)?);
            }
            if !tag.empty {
                depth += 1;
                continue;
            }
        }
        if depth != 1 {
            continue;
        }
        let Some((name, start)) = child.take() else {
            continue;
        };
        let end = reading.text.len();
        if name == "w:pPr" && reading.gaps.len() == 1 {
            reading.gaps[0] = (tag.range.end, end);
            continue;
        }
        reading.gaps.push((tag.range.end, end));
        if start != end {
            empty_run = (end, 0);
        } else if !MARKERS.contains(&name) && name != "w:proofErr" {
            empty_run = if empty_run.0 == end {
                (end, empty_run.1 + 1)
            } else {
                (end, 1)
            };
        }
    }
    (depth == 0 && !reading.gaps.is_empty()).then_some(reading)
}

/// The edits that turn `old` into `new`, in order, each as the range of `old` it replaces and
/// the range of `new` it writes: one for each run of changes in a shortest edit script, two
/// joined when the text they leave between them is shorter than each, or one for everything
/// between the common prefix and suffix when that script needs more than [`EDIT_LIMIT`]
/// insertions and deletions.
fn edits(old: &[char], new: &[char]) -> Vec<(Range<usize>, Range<usize>)> {
    let prefix = old.iter().zip(new).take_while(|(a, b)| a == b).count();
    let suffix = old[prefix..]
        .iter()
        .rev()
        .zip(new[prefix..].iter().rev())
        .take_while(|(a, b)| a == b)
        .count();
    let (cut, kept) = (old.len() - suffix, new.len() - suffix);
    if prefix == cut && prefix == kept {
        return Vec::new();
    }
    let whole = vec![(prefix..cut, prefix..kept)];
    if prefix == cut || prefix == kept {
        return whole;
    }
    let (a, b) = (&old[prefix..cut], &new[prefix..kept]);
    let Some(snakes) = snakes(a, b) else {
        return whole;
    };
    let size = |(old, new): &(Range<usize>, Range<usize>)| old.len().max(new.len());
    let mut edits: Vec<(Range<usize>, Range<usize>)> = Vec::new();
    let (mut x, mut y) = (0, 0);
    for (sx, sy, length) in snakes.into_iter().chain([(a.len(), b.len(), 0)]) {
        if (sx, sy) != (x, y) {
            let edit = (prefix + x..prefix + sx, prefix + y..prefix + sy);
            match edits.last_mut() {
                Some(last)
                    if edit.0.start - last.0.end < size(last)
                        && edit.0.start - last.0.end < size(&edit) =>
                {
                    *last = (last.0.start..edit.0.end, last.1.start..edit.1.end);
                }
                _ => edits.push(edit),
            }
        }
        (x, y) = (sx + length, sy + length);
    }
    edits
}

/// The runs `a` and `b` share in a shortest edit script between them, each as where it starts
/// in both and its length, in order; `None` when that script needs more than [`EDIT_LIMIT`]
/// insertions and deletions.
fn snakes(a: &[char], b: &[char]) -> Option<Vec<(usize, usize, usize)>> {
    let (n, m) = (a.len() as isize, b.len() as isize);
    let limit = EDIT_LIMIT.min(a.len() + b.len()) as isize;
    let index = |k: isize| (k + limit + 1) as usize;
    let mut v = vec![0isize; 2 * limit as usize + 3];
    let mut trace = Vec::new();
    for d in 0..=limit {
        trace.push(v.clone());
        for k in (-d..=d).step_by(2) {
            let down = k == -d || (k != d && v[index(k - 1)] < v[index(k + 1)]);
            let mut x = if down {
                v[index(k + 1)]
            } else {
                v[index(k - 1)] + 1
            };
            let mut y = x - k;
            while x < n && y < m && a[x as usize] == b[y as usize] {
                x += 1;
                y += 1;
            }
            v[index(k)] = x;
            if x < n || y < m {
                continue;
            }
            let mut snakes = Vec::new();
            let (mut x, mut y) = (n, m);
            for d in (1..=d).rev() {
                let v = &trace[d as usize];
                let k = x - y;
                let down = k == -d || (k != d && v[index(k - 1)] < v[index(k + 1)]);
                let previous = if down { k + 1 } else { k - 1 };
                let (px, py) = (v[index(previous)], v[index(previous)] - previous);
                let (mx, my) = if down { (px, py + 1) } else { (px + 1, py) };
                if x > mx {
                    snakes.push((mx as usize, my as usize, (x - mx) as usize));
                }
                (x, y) = (px, py);
            }
            if x > 0 {
                snakes.push((0, 0, x as usize));
            }
            snakes.reverse();
            return Some(snakes);
        }
    }
    None
}

/// The written text offsets a marker at `at` in the source text may take, and whether it moves
/// left, toward lower offsets, when no gap lies there. A marker in kept text keeps its place,
/// moving toward the kept text beside it; one at either end of a deletion stays with the kept
/// text on its other side; one in replaced text, or where text was inserted, spans the new
/// text and moves to its start when `start`, else its end.
fn mapped(edits: &[(Range<usize>, Range<usize>)], at: usize, start: bool) -> (usize, usize, bool) {
    let next = edits.partition_point(|(old, _)| old.end < at);
    match edits.get(next) {
        Some((old, new)) if old.start <= at => {
            if old.is_empty() || (old.start < at && at < old.end) {
                (new.start, new.end, start)
            } else if at == old.start {
                (new.start, new.start, true)
            } else {
                (new.end, new.end, false)
            }
        }
        _ => {
            let offset = match next.checked_sub(1).map(|before| &edits[before]) {
                Some((old, new)) => at - old.end + new.end,
                None => at,
            };
            (offset, offset, next == 0 || next < edits.len())
        }
    }
}

/// The XML of each of `written`, the paragraphs a save writes for `sources`, the source
/// paragraphs they take, with the permission markers of `sources` they lack by kind and ID, or
/// `None` for one that takes none. Both are read as one text. Each marker goes between written
/// children where the text it stood at went (see [`mapped`]), after as many of the empty
/// children there as preceded it in the source, and never before a marker that precedes it in
/// the source, copied byte for byte.
fn carry(sources: &[&str], written: &[&str]) -> Vec<Option<String>> {
    let mut carried = vec![None; written.len()];
    let mut text = Vec::new();
    let mut markers = Vec::new();
    for source in sources {
        let Some(reading) = read(source) else {
            continue;
        };
        let shift = text.len();
        markers.extend(reading.markers.into_iter().map(|marker| Marker {
            offset: marker.offset + shift,
            ..marker
        }));
        text.extend(reading.text);
        text.push(SEPARATOR);
    }
    if markers.is_empty() {
        return carried;
    }
    let expanded: Vec<Cow<str>> = written
        .iter()
        .map(|xml| match xml.strip_suffix("/>") {
            Some(open) if xml.matches('<').count() == 1 => Cow::Owned(format!("{open}></w:p>")),
            _ => Cow::Borrowed(*xml),
        })
        .collect();
    let mut new_text = Vec::new();
    let mut gaps = Vec::new();
    let mut present: HashMap<(bool, String), usize> = HashMap::new();
    for (paragraph, xml) in expanded.iter().enumerate() {
        let Some(reading) = read(xml) else {
            continue;
        };
        let shift = new_text.len();
        for marker in reading.markers {
            *present.entry((marker.start, marker.id)).or_default() += 1;
        }
        gaps.extend(
            reading
                .gaps
                .into_iter()
                .map(|(byte, offset)| (paragraph, byte, offset + shift)),
        );
        new_text.extend(reading.text);
        new_text.push(SEPARATOR);
    }
    if gaps.is_empty() {
        return carried;
    }
    let edits = edits(&text, &new_text);
    let mut placed: Vec<Vec<(usize, &str)>> = vec![Vec::new(); written.len()];
    let mut floor = 0;
    for marker in &markers {
        if let Some(count) = present
            .get_mut(&(marker.start, marker.id.clone()))
            .filter(|count| **count > 0)
        {
            *count -= 1;
            continue;
        }
        let (low, high, left) = mapped(&edits, marker.offset, marker.start);
        let after = gaps.partition_point(|(_, _, offset)| *offset < low);
        let until = gaps.partition_point(|(_, _, offset)| *offset <= high);
        let chosen = match (after < until, left) {
            (true, true) => gaps.get(after),
            (true, false) => gaps.get(until - 1),
            (false, true) => after.checked_sub(1).and_then(|index| gaps.get(index)),
            (false, false) => gaps.get(until),
        };
        let offset = chosen.or(gaps.last()).map_or(0, |(_, _, offset)| *offset);
        let first = gaps.partition_point(|(_, _, other)| *other < offset);
        let last = gaps
            .partition_point(|(_, _, other)| *other <= offset)
            .saturating_sub(1);
        floor = (first + marker.rank).min(last).max(floor);
        let (paragraph, byte, _) = gaps[floor];
        placed[paragraph].push((byte, marker.xml));
    }
    for ((slot, xml), insertions) in carried.iter_mut().zip(&expanded).zip(placed) {
        if insertions.is_empty() {
            continue;
        }
        let mut output = String::with_capacity(xml.len() + 64);
        let mut cursor = 0;
        for (byte, marker) in insertions {
            output.push_str(&xml[cursor..byte]);
            output.push_str(marker);
            cursor = byte;
        }
        output.push_str(&xml[cursor..]);
        *slot = Some(output);
    }
    carried
}

#[cfg(test)]
mod tests {
    use super::by_letter::stays_shut;
    use super::{carry, edits};
    use crate::serializer::paragraph_ids::{S13StayedRun, S13StayedUnits, S13WrittenParagraph};

    const START: &str = r#"<w:permStart w:id="1" w:edGrp="everyone"/>"#;
    const END: &str = r#"<w:permEnd w:id="1"/>"#;

    fn run(text: &str) -> String {
        format!("<w:r><w:t>{text}</w:t></w:r>")
    }

    fn paragraph(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    fn carried(source: &str, written: &str) -> String {
        carry(&[source], &[written])
            .pop()
            .flatten()
            .unwrap_or_else(|| written.to_owned())
    }

    /// Whether a line with the marks `[` and `]` stays shut as another one, which holds the
    /// characters `from..to` of the first at `at`.
    fn shut(source: &str, written: &str, runs: &[(u32, u32, u32)]) -> Option<bool> {
        let xml = |line: &str| {
            let pieces = line.split_inclusive(['[', ']']).map(|piece| {
                let text = piece.trim_end_matches(['[', ']']);
                let mark = match &piece[text.len()..] {
                    "[" => START,
                    "]" => END,
                    _ => "",
                };
                let text = (!text.is_empty()).then(|| run(text));
                text.unwrap_or_default() + mark
            });
            paragraph(&pieces.collect::<String>())
        };
        let width = |line: &str| line.replace(['[', ']'], "").len() as u32;
        let stayed = S13StayedUnits {
            width: width(source),
            runs: (runs.iter())
                .map(|&(from, to, at)| S13StayedRun {
                    from,
                    to,
                    at,
                    width: width(written),
                    paragraph: S13WrittenParagraph::Source(0),
                })
                .collect(),
            ..Default::default()
        };
        stays_shut(&xml(source), &xml(written), "1", &stayed)
    }

    #[test]
    fn a_line_stays_shut_where_only_open_characters_are_open() {
        assert_eq!(shut("[A]A", "[A]", &[(1, 2, 0)]), Some(false));
        assert_eq!(shut("[A]A", "[A]A", &[(1, 2, 1)]), Some(true));
        assert_eq!(shut("N:[A]", "T:[B]", &[(1, 2, 1)]), Some(true));
        assert_eq!(shut("N:[A]", "[Top]", &[]), Some(false));
        assert_eq!(shut("[]", "[Top]", &[]), Some(true));
        assert_eq!(shut("[AB]", "[BA]", &[(1, 2, 0), (0, 1, 1)]), None);
    }

    #[test]
    fn text_typed_into_a_run_beside_a_marker_stays_on_that_runs_side() {
        let source = paragraph(&format!("{}{START}{}{END}", run("Hi"), run("X")));
        let joined = format!("{}{}", run("Hi there"), run("X"));
        assert_eq!(
            carried(&source, &paragraph(&joined)),
            paragraph(&format!("{}{START}{}{END}", run("Hi there"), run("X")))
        );
        let extended = format!("{}{}", run("Hi"), run("X and Y"));
        assert_eq!(
            carried(&source, &paragraph(&extended)),
            paragraph(&format!("{}{START}{}{END}", run("Hi"), run("X and Y")))
        );
    }

    #[test]
    fn text_typed_at_a_marker_in_a_run_of_its_own_goes_inside_the_range() {
        let source = paragraph(&format!("{}{START}{}{END}", run("Hi"), run("X")));
        let bold = "<w:r><w:rPr><w:b/></w:rPr><w:t>new</w:t></w:r>";
        assert_eq!(
            carried(
                &source,
                &paragraph(&format!("{}{bold}{}", run("Hi"), run("X")))
            ),
            paragraph(&format!("{}{START}{bold}{}{END}", run("Hi"), run("X")))
        );
    }

    #[test]
    fn a_marker_a_written_run_spans_moves_toward_its_kept_text() {
        let source = paragraph(&format!("{}{START}{}{END}", run("A"), run("B")));
        assert_eq!(
            carried(&source, &paragraph(&run("AB"))),
            paragraph(&format!("{START}{}{END}", run("AB")))
        );
    }

    #[test]
    fn markers_keep_their_place_among_empty_siblings() {
        let source = paragraph(&format!(
            r#"<w:pPr><w:jc w:val="center"/></w:pPr><w:bookmarkStart w:id="0" w:name="a"/>{START}{}{END}<w:bookmarkEnd w:id="0"/>"#,
            run("A")
        ));
        let written = paragraph(&format!(
            r#"<w:pPr><w:jc w:val="left"/></w:pPr><w:bookmarkStart w:id="0" w:name="a"/>{}<w:bookmarkEnd w:id="0"/>"#,
            run("A")
        ));
        assert_eq!(carried(&source, &written), source.replace("center", "left"));
    }

    #[test]
    fn an_empty_written_paragraph_takes_the_markers_of_its_deleted_text() {
        let source = paragraph(&format!("{START}{}{END}", run("A")));
        assert_eq!(
            carried(&source, "<w:p/>"),
            paragraph(&format!("{START}{END}"))
        );
    }

    #[test]
    fn a_marker_nested_in_a_child_the_written_xml_drops_moves_beside_it() {
        let link = |content: &str| format!(r#"<w:hyperlink w:anchor="a">{content}</w:hyperlink>"#);
        let source = paragraph(&link(&format!("{START}{}{END}", run("A"))));
        assert_eq!(
            carried(&source, &paragraph(&link(&run("A")))),
            paragraph(&format!("{START}{}{END}", link(&run("A"))))
        );
        let respelled = source.replace('"', "'");
        assert_eq!(carry(&[source.as_str()], &[respelled.as_str()]), [None]);
    }

    #[test]
    fn markers_of_merged_paragraphs_land_where_their_text_went() {
        let sources = [
            paragraph(&run("One")),
            paragraph(&run("Two")),
            paragraph(&format!("{START}{}{END}", run("Three"))),
        ];
        let sources: Vec<&str> = sources.iter().map(String::as_str).collect();
        let written = paragraph(&format!("{}{}{}", run("One"), run("Two"), run("Three")));
        assert_eq!(
            carry(&sources, &[written.as_str()]),
            [Some(paragraph(&format!(
                "{}{}{START}{}{END}",
                run("One"),
                run("Two"),
                run("Three")
            )))]
        );
    }

    #[test]
    fn a_split_paragraph_gives_each_marker_to_the_paragraph_holding_its_text() {
        let source = paragraph(&format!("{START}{}{END}", run("AB")));
        let (first, second) = (paragraph(&run("A")), paragraph(&run("B")));
        assert_eq!(
            carry(&[source.as_str()], &[first.as_str(), second.as_str()]),
            [
                Some(paragraph(&format!("{START}{}", run("A")))),
                Some(paragraph(&format!("{}{END}", run("B"))))
            ]
        );
    }

    #[test]
    fn edits_keep_unchanged_text_between_separate_changes() {
        let chars = |text: &str| text.chars().collect::<Vec<_>>();
        assert_eq!(
            edits(&chars("AMZ"), &chars("BMY")),
            [(0..1, 0..1), (2..3, 2..3)]
        );
        assert!(edits(&chars("abc"), &chars("abc")).is_empty());
        assert_eq!(edits(&chars("ab"), &chars("axb")), [(1..1, 1..2)]);
    }
}
