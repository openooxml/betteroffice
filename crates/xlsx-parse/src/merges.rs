//! Drops merged ranges that overlap an earlier one, in file order.

use xlsx_model::CellRange;
use xlsx_model::addr::MAX_COLS;

/// Lists this short are settled by comparing pairs, which is faster there.
const PAIRWISE: usize = 32;

/// Keeps each range that overlaps none of the ranges kept before it.
pub(crate) fn normalize_merges(merges: &mut Vec<CellRange>) {
    if merges.len() <= PAIRWISE {
        keep_pairwise(merges);
    } else {
        *merges = keep_earliest(std::mem::take(merges), &mut ColumnEnds::new());
    }
}

/// Settles the earlier half, drops what it overlaps from the later half, then
/// settles what is left of that: a dropped range never blocks another one.
fn keep_earliest(mut merges: Vec<CellRange>, ends: &mut ColumnEnds) -> Vec<CellRange> {
    if merges.len() <= PAIRWISE {
        keep_pairwise(&mut merges);
        return merges;
    }
    let mut later = merges.split_off(merges.len() / 2);
    let mut kept = keep_earliest(merges, ends);
    drop_overlapping(&kept, &mut later, ends);
    kept.extend(keep_earliest(later, ends));
    kept
}

fn keep_pairwise(merges: &mut Vec<CellRange>) {
    let mut kept = 0;
    for index in 0..merges.len() {
        let range = merges[index];
        if !merges[..kept]
            .iter()
            .any(|earlier| earlier.overlaps(&range))
        {
            merges[kept] = range;
            kept += 1;
        }
    }
    merges.truncate(kept);
}

/// Removes every range of `later` that overlaps one of `kept`.
///
/// Visits `later` by last row with every kept range that starts by then
/// entered, so a range overlaps one exactly when a kept range in its columns
/// ends at or below its first row.
fn drop_overlapping(kept: &[CellRange], later: &mut Vec<CellRange>, ends: &mut ColumnEnds) {
    let mut by_start: Vec<&CellRange> = kept.iter().collect();
    by_start.sort_unstable_by_key(|range| range.start.row);
    let mut by_end: Vec<usize> = (0..later.len()).collect();
    by_end.sort_unstable_by_key(|&index| later[index].end.row);

    let mut free = vec![true; later.len()];
    let mut entered = 0;
    for index in by_end {
        let range = &later[index];
        while let Some(earlier) = by_start.get(entered)
            && earlier.start.row <= range.end.row
        {
            ends.enter(earlier, ColumnStrip::SHEET);
            entered += 1;
        }
        free[index] = ends.last_end(range, ColumnStrip::SHEET) <= range.start.row;
    }
    for earlier in &by_start[..entered] {
        ends.clear(earlier, ColumnStrip::SHEET);
    }
    let mut free = free.into_iter();
    later.retain(|_| free.next() == Some(true));
}

/// A node of the binary tree that halves the sheet's columns.
#[derive(Clone, Copy)]
struct ColumnStrip {
    node: u32,
    first: u32,
    last: u32,
}

impl ColumnStrip {
    const SHEET: Self = Self {
        node: 1,
        first: 0,
        last: MAX_COLS - 1,
    };

    fn halves(self) -> [Self; 2] {
        let middle = self.first + (self.last - self.first) / 2;
        [
            Self {
                node: self.node * 2,
                first: self.first,
                last: middle,
            },
            Self {
                node: self.node * 2 + 1,
                first: middle + 1,
                last: self.last,
            },
        ]
    }

    fn touches(self, range: &CellRange) -> bool {
        range.start.col <= self.last && range.end.col >= self.first
    }

    fn inside(self, range: &CellRange) -> bool {
        range.start.col <= self.first && range.end.col >= self.last
    }
}

/// The furthest row end, one past the last row, entered for each column strip;
/// zero where none was. Its size is fixed by the sheet's width.
struct ColumnEnds {
    /// Over the ranges that cover the whole strip.
    covered: Vec<u32>,
    /// Over the ranges that cover any column of the strip.
    touched: Vec<u32>,
}

impl ColumnEnds {
    fn new() -> Self {
        let nodes = 2 * MAX_COLS as usize;
        Self {
            covered: vec![0; nodes],
            touched: vec![0; nodes],
        }
    }

    fn enter(&mut self, range: &CellRange, strip: ColumnStrip) {
        let end = range.end.row + 1;
        self.visit(range, strip, &mut |ends| *ends = end.max(*ends));
    }

    fn clear(&mut self, range: &CellRange, strip: ColumnStrip) {
        self.visit(range, strip, &mut |ends| *ends = 0);
    }

    fn visit(&mut self, range: &CellRange, strip: ColumnStrip, write: &mut impl FnMut(&mut u32)) {
        if !strip.touches(range) {
            return;
        }
        write(&mut self.touched[strip.node as usize]);
        if strip.inside(range) {
            write(&mut self.covered[strip.node as usize]);
            return;
        }
        for half in strip.halves() {
            self.visit(range, half, write);
        }
    }

    /// The furthest end over the columns of `range`.
    fn last_end(&self, range: &CellRange, strip: ColumnStrip) -> u32 {
        if !strip.touches(range) {
            return 0;
        }
        if strip.inside(range) {
            return self.touched[strip.node as usize];
        }
        let [left, right] = strip.halves();
        self.covered[strip.node as usize]
            .max(self.last_end(range, left))
            .max(self.last_end(range, right))
    }
}

#[cfg(test)]
mod tests {
    use xlsx_model::CellRef;
    use xlsx_model::addr::MAX_ROWS;

    use super::*;

    fn pairwise(merges: &[CellRange]) -> Vec<CellRange> {
        let mut kept: Vec<CellRange> = Vec::new();
        for range in merges {
            if !kept.iter().any(|earlier| earlier.overlaps(range)) {
                kept.push(*range);
            }
        }
        kept
    }

    fn assert_matches_pairwise(merges: Vec<CellRange>) -> usize {
        let expected = pairwise(&merges);
        let mut actual = merges.clone();
        normalize_merges(&mut actual);
        assert_eq!(actual, expected, "input {merges:?}");
        merges.len() - expected.len()
    }

    fn ranges(refs: &[&str]) -> Vec<CellRange> {
        refs.iter()
            .map(|at| CellRange::parse_a1(at).unwrap())
            .collect()
    }

    #[test]
    fn the_earlier_merge_wins_and_a_dropped_one_blocks_nothing() {
        let mut merges = ranges(&["B2:C3", "C3:E5", "D4:E5", "B2:C3", "A1:XFD1048576", "D3:E3"]);
        normalize_merges(&mut merges);
        assert_eq!(merges, ranges(&["B2:C3", "D4:E5", "D3:E3"]));
    }

    #[test]
    fn normalized_merges_match_the_pairwise_scan() {
        for refs in [
            &["A1:XFD1048576", "A1", "XFD1048576"][..],
            &["A1", "XFD1048576", "A1:XFD1048576"],
            &["A1:B2", "C1:D2", "A3:B4", "C3:D4", "B2:C3"],
            &["A1:A1048576", "B1:B1048576", "A5:B5", "C5:XFD5"],
            &["B2:E5", "C3:D4", "A1:F6", "B2:E5"],
            &["H1:I1", "A1:XFD1", "H2", "I2", "H2:I2"],
        ] {
            assert_matches_pairwise(ranges(refs));
            let apart = (0..2 * PAIRWISE as u32).map(|index| {
                let at = CellRef::new(100 + 2 * index, 100);
                CellRange::new(at, at)
            });
            let refs = ranges(refs);
            assert_matches_pairwise(refs.iter().copied().chain(apart.clone()).collect());
            assert_matches_pairwise(apart.chain(refs).collect());
        }
        let mut state = 0x9e37_79b9_7f4a_7c15_u64;
        let mut below = |limit: u32| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            (state >> 32) as u32 % limit
        };
        let (mut dropped, mut kept) = (0, 0);
        for round in 0..4_000 {
            let (rows, cols) = [(6, 6), (40, 40), (MAX_ROWS, 12), (12, MAX_COLS)][round % 4];
            let (tall, wide) = [(2, 2), (rows, 2), (2, cols), (rows, cols)][round / 4 % 4];
            let count = 1 + below(200);
            let merges: Vec<CellRange> = (0..count)
                .map(|_| {
                    let start = CellRef::new(below(rows), below(cols));
                    let end = CellRef::new(
                        (start.row + below(tall)).min(rows - 1),
                        (start.col + below(wide)).min(cols - 1),
                    );
                    CellRange::new(start, end)
                })
                .collect();
            let total = merges.len();
            let removed = assert_matches_pairwise(merges);
            dropped += removed;
            kept += total - removed;
        }
        assert!(dropped > 1_000 && kept > 1_000, "{dropped} / {kept}");
    }
}
