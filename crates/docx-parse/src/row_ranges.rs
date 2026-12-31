//! Ranges that start in one table row and end in another, which reordering their rows would break.

use std::collections::{BTreeSet, HashMap};

use crate::paragraph_identity::{attribute, tags, unescaped};

const RANGES: [&str; 5] = [
    "bookmark",
    "commentRange",
    "perm",
    "moveFromRange",
    "moveToRange",
];

/// The rows, each given by the ordinals in `xml` of the paragraphs its cells hold, that a range
/// with an end in one of them covers beyond that row, from its first to its last; all of them
/// when an end sits between two rows or in a row that is none of `rows`. A range around the whole
/// table covers none, and a marker without a counterpart in `xml` is no range. `None` when `xml`
/// cannot be scanned.
pub fn rows_sharing_ranges(xml: &str, rows: &[BTreeSet<u32>]) -> Option<BTreeSet<usize>> {
    let row_of: HashMap<u32, usize> = (rows.iter().enumerate())
        .flat_map(|(row, paragraphs)| paragraphs.iter().map(move |ordinal| (*ordinal, row)))
        .collect();
    let mut ordinals = 0..;
    // The open `w:tbl` and `w:tr` elements, each as whether it is a row and where it starts.
    let mut open: Vec<(bool, usize)> = Vec::new();
    let mut table = None;
    let mut source_rows: HashMap<usize, usize> = HashMap::new();
    let mut starts: HashMap<(&str, String), Vec<Vec<(bool, usize)>>> = HashMap::new();
    let mut ranges = Vec::new();
    for tag in tags(xml)? {
        if tag.name == "w:p"
            && !tag.end
            && let Some(row) = ordinals.next().and_then(|ordinal| row_of.get(&ordinal))
            && let [.., (false, tbl), (true, tr)] = open[..]
        {
            table.get_or_insert(tbl);
            source_rows.insert(tr, *row);
        }
        let name = tag.name.strip_prefix("w:").unwrap_or_default();
        if matches!(name, "tbl" | "tr") {
            if tag.end {
                open.pop();
            } else if !tag.empty {
                open.push((name == "tr", tag.range.start));
            }
            continue;
        }
        if tag.end {
            continue;
        }
        let value = |name| attribute(&tag, name).and_then(|range| unescaped(xml, range));
        let (key, starting) = if name == "fldChar" {
            match value("w:fldCharType").as_deref() {
                Some("begin") => (("field", String::new()), true),
                Some("end") => (("field", String::new()), false),
                _ => continue,
            }
        } else {
            let Some((kind, starting)) = (name.strip_suffix("Start").map(|kind| (kind, true)))
                .or_else(|| Some((name.strip_suffix("End")?, false)))
                .filter(|(kind, _)| RANGES.contains(kind))
            else {
                continue;
            };
            ((kind, value("w:id").unwrap_or_default()), starting)
        };
        if starting {
            starts.entry(key).or_default().push(open.clone());
        } else if let Some(start) = starts.get_mut(&key).and_then(Vec::pop) {
            ranges.push([start, open.clone()]);
        }
    }
    let between =
        |at: &Vec<(bool, usize)>| table.is_some_and(|table| at.last() == Some(&(false, table)));
    let mut spans = Vec::new();
    for ends in &ranges {
        if ends.iter().any(between) {
            return Some((0..rows.len()).collect());
        }
        let [start, end] = ends.each_ref().map(|at| {
            let inside = table.and_then(|table| at.iter().position(|open| *open == (false, table)));
            inside.map(|at_table| at[at_table + 1].1)
        });
        if start == end {
            continue;
        }
        let row = |row: Option<usize>, outside| match row {
            Some(row) => source_rows.get(&row).copied(),
            None => Some(outside),
        };
        let (Some(start), Some(end)) = (row(start, 0), row(end, rows.len() - 1)) else {
            return Some((0..rows.len()).collect());
        };
        spans.push((start.min(end), start.max(end)));
    }
    spans.sort_unstable();
    let mut shared = BTreeSet::new();
    let mut next = 0;
    for (start, end) in spans {
        shared.extend(start.max(next)..=end);
        next = next.max(end + 1);
    }
    Some(shared)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn shared(rows: [&str; 3], between: &str) -> Vec<usize> {
        let [a, b, c] = rows.map(|p| format!("<w:tr><w:tc><w:p>{p}</w:p></w:tc></w:tr>"));
        let xml = format!(
            "<w:body><w:bookmarkStart w:id=\"90\"/><w:p/><w:tbl>{a}{between}{b}{c}</w:tbl><w:p/><w:bookmarkEnd w:id=\"90\"/></w:body>"
        );
        let rows = [[1], [2], [3]].map(BTreeSet::from);
        let found = rows_sharing_ranges(&xml, &rows).unwrap();
        found.into_iter().collect()
    }

    #[test]
    fn only_ranges_that_leave_their_row_are_shared() {
        for kind in RANGES {
            let start = format!("<w:{kind}Start w:id=\"1\"/>");
            let end = format!("<w:{kind}End w:id=\"1\"/>");
            let whole = format!("{start}{end}");
            assert_eq!(shared([&whole, "", ""], ""), [0; 0], "{kind}");
            assert_eq!(shared([&start, "", &end], ""), [0, 1, 2], "{kind}");
            assert_eq!(shared(["", &start, &end], ""), [1, 2], "{kind}");
            assert_eq!(shared(["", &end, ""], &start), [0, 1, 2], "{kind}");
            assert_eq!(shared(["", &start, ""], ""), [0; 0], "{kind}");
        }
    }

    #[test]
    fn a_range_over_an_edge_of_the_table_covers_the_rows_on_its_side() {
        let start = "<w:bookmarkStart w:id=\"1\"/>";
        let end = "<w:bookmarkEnd w:id=\"1\"/>";
        let rows = [[1], [2], [3]].map(BTreeSet::from);
        let found = |before: &str, inside: &str, after: &str| {
            let xml = format!(
                "<w:p>{before}</w:p><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p>{inside}</w:p></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p>{after}</w:p>"
            );
            rows_sharing_ranges(&xml, &rows).unwrap()
        };
        assert_eq!(found(start, end, ""), BTreeSet::from([0, 1]));
        assert_eq!(found("", start, end), BTreeSet::from([1, 2]));
        assert_eq!(found(start, "", end), BTreeSet::new());
    }

    #[test]
    fn many_overlapping_ranges_cover_each_row_once() {
        // Each range lies within the one before it; the last two rows share one more.
        let nested = 10_000;
        let mut cells = vec![String::new(); nested + 3];
        let pairs = (0..nested / 2).map(|row| (row, nested - 1 - row));
        for (id, (from, to)) in pairs.chain([(nested + 1, nested + 2)]).enumerate() {
            cells[from] += &format!("<w:bookmarkStart w:id=\"{id}\"/>");
            cells[to] += &format!("<w:bookmarkEnd w:id=\"{id}\"/>");
        }
        let rows: Vec<_> = (0..cells.len() as u32)
            .map(|row| BTreeSet::from([row]))
            .collect();
        let cells: String = (cells.iter())
            .map(|cell| format!("<w:tr><w:tc><w:p>{cell}</w:p></w:tc></w:tr>"))
            .collect();
        let found = rows_sharing_ranges(&format!("<w:tbl>{cells}</w:tbl>"), &rows).unwrap();
        assert!(
            found
                .into_iter()
                .eq((0..nested).chain([nested + 1, nested + 2]))
        );
    }

    #[test]
    fn a_field_over_two_rows_is_shared_and_one_nested_in_a_row_is_not() {
        let begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";
        let end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        let nested = format!("{begin}{begin}{end}{end}");
        assert_eq!(shared([&nested, "", ""], ""), [0; 0]);
        assert_eq!(shared(["", &format!("{begin}{nested}"), end], ""), [1, 2]);
    }

    #[test]
    fn a_range_with_an_end_in_an_unknown_row_covers_all_and_one_within_that_row_none() {
        let start = "<w:bookmarkStart w:id=\"1\"/>";
        let end = "<w:bookmarkEnd w:id=\"1\"/>";
        let whole = format!("{start}{end}");
        let known = [BTreeSet::new(), BTreeSet::new(), BTreeSet::from([2])];
        let found = |rows: [&str; 3]| {
            let rows = rows.map(|p| format!("<w:tr><w:tc><w:p>{p}</w:p></w:tc></w:tr>"));
            rows_sharing_ranges(&format!("<w:tbl>{}</w:tbl>", rows.concat()), &known).unwrap()
        };
        assert_eq!(found([start, end, ""]), BTreeSet::from([0, 1, 2]));
        assert_eq!(found(["", start, end]), BTreeSet::from([0, 1, 2]));
        assert_eq!(found(["", &whole, ""]), BTreeSet::new());
    }

    #[test]
    fn a_range_over_the_rows_of_a_nested_table_stays_in_its_row() {
        let nested = "<w:r/></w:p><w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:id=\"1\"/></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:bookmarkEnd w:id=\"1\"/></w:p></w:tc></w:tr></w:tbl><w:p>";
        let xml = format!(
            "<w:tbl><w:tr><w:tc><w:p>{nested}</w:p></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"
        );
        let outer = [BTreeSet::from([0, 3]), BTreeSet::from([4])];
        assert_eq!(rows_sharing_ranges(&xml, &outer), Some(BTreeSet::new()));
        let inner = [BTreeSet::from([1]), BTreeSet::from([2])];
        assert_eq!(
            rows_sharing_ranges(&xml, &inner),
            Some(BTreeSet::from([0, 1]))
        );
    }
}
