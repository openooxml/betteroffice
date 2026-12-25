//! Source-to-current row and column addresses for a preserved sheet.

use std::ops::Range;

use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::{CellRange, CellRef};

/// A monotone partial map from source index to current index on one axis.
#[derive(Clone, Debug, Eq)]
pub struct AxisMap {
    segments: Vec<Segment>,
    limit: u32,
    evicted: Vec<Range<u32>>,
}

/// `len` consecutive source indices from `source` that now start at `current`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Segment {
    source: u32,
    len: u32,
    current: u32,
}

impl PartialEq for AxisMap {
    /// Compares the coordinate projection stored in recovery checkpoints.
    fn eq(&self, other: &Self) -> bool {
        self.limit == other.limit && self.segments == other.segments
    }
}

impl AxisMap {
    pub fn identity(limit: u32) -> Self {
        Self {
            segments: vec![Segment {
                source: 0,
                len: limit,
                current: 0,
            }],
            limit,
            evicted: Vec::new(),
        }
    }

    pub fn is_identity(&self) -> bool {
        self.segments
            == [Segment {
                source: 0,
                len: self.limit,
                current: 0,
            }]
    }

    /// Whether source order survives: only inserts and deletes, no track move.
    pub(crate) fn is_monotone(&self) -> bool {
        self.segments
            .windows(2)
            .all(|pair| pair[0].current + pair[0].len <= pair[1].current)
    }

    /// Whether an insert pushed any of these source tracks off the sheet.
    pub(crate) fn has_evicted(&self, source: Range<u32>) -> bool {
        let first = self
            .evicted
            .partition_point(|range| range.end <= source.start);
        self.evicted
            .get(first)
            .is_some_and(|range| range.start < source.end)
    }

    /// Current index of a source index; `None` when deleted or past the limit.
    pub fn current(&self, source: u32) -> Option<u32> {
        let index = self
            .segments
            .partition_point(|segment| segment.source + segment.len <= source);
        let segment = self.segments.get(index)?;
        (source >= segment.source).then(|| segment.current + (source - segment.source))
    }

    /// Current index of a source index, or of the first source index after it that survives
    /// when it was deleted: where a deleted row or column's neighbour now sits. `None` when no
    /// later index survives.
    pub fn current_at_or_after(&self, source: u32) -> Option<u32> {
        let index = self
            .segments
            .partition_point(|segment| segment.source + segment.len <= source);
        let segment = self.segments.get(index)?;
        Some(segment.current + source.saturating_sub(segment.source))
    }

    /// The source index of a current index; `None` for an inserted one.
    pub fn source(&self, current: u32) -> Option<u32> {
        // a move keeps the segments ordered by source, not by current, so the
        // current index is searched rather than binary-partitioned
        self.segments.iter().find_map(|segment| {
            (current >= segment.current && current < segment.current + segment.len)
                .then(|| segment.source + (current - segment.current))
        })
    }

    /// Current spans of a source span, in order; gaps stay split.
    pub fn current_ranges(&self, source: Range<u32>) -> Vec<Range<u32>> {
        Self::ranges(&self.segments, source)
    }

    pub(crate) fn current_ranges_bounded(&self, source: Range<u32>) -> Vec<Range<u32>> {
        let first = self
            .segments
            .partition_point(|segment| segment.source + segment.len <= source.start);
        let count = self.segments[first..].partition_point(|segment| segment.source < source.end);
        Self::ranges(&self.segments[first..first + count], source)
    }

    /// The current tracks from the first to the last of a source span, empty when it was deleted;
    /// `None` when a source track of another span lies between them, or when an edge of the span
    /// is gone and a track without a source lies next to it, which may belong to the span or not.
    /// The whole axis stays whole.
    pub(crate) fn hull(&self, source: Range<u32>) -> Option<Range<u32>> {
        if source == (0..self.limit) {
            return Some(source);
        }
        let pieces = self.current_ranges_bounded(source.clone());
        let start = pieces.iter().map(|piece| piece.start).min().unwrap_or(0);
        let end = pieces.iter().map(|piece| piece.end).max().unwrap_or(0);
        let kept: u32 = pieces.iter().map(|piece| piece.end - piece.start).sum();
        let foreign = kept < end - start
            && self.segments.iter().any(|segment| {
                let first = segment.current.max(start);
                let last = (segment.current + segment.len).min(end);
                let from = segment.source + first.saturating_sub(segment.current);
                first < last && (from < source.start || from + (last - first) > source.end)
            });
        let lost = |track: u32| self.current(track).is_none();
        let inserted = |track: u32| track < self.limit && self.source(track).is_none();
        let open = if kept == 0 {
            let next = self.current_at_or_after(source.end).unwrap_or(self.limit);
            next > 0 && inserted(next - 1)
        } else {
            (lost(source.start) && start > 0 && inserted(start - 1))
                || (lost(source.end - 1) && inserted(end))
        };
        (!foreign && !open).then_some(start..end)
    }

    fn ranges(segments: &[Segment], source: Range<u32>) -> Vec<Range<u32>> {
        let mut ranges: Vec<Range<u32>> = Vec::new();
        let mut cursor = source.start;
        for segment in segments {
            let start = segment.source.max(source.start);
            let end = (segment.source + segment.len).min(source.end);
            if start >= end {
                continue;
            }
            let current = segment.current + (start - segment.source);
            let range = current..current + (end - start);
            match ranges.last_mut() {
                Some(last) if last.end == range.start && cursor == start => {
                    last.end = range.end;
                }
                _ => ranges.push(range),
            }
            cursor = end;
        }
        ranges
    }

    /// Records `count` indices inserted at current index `at`.
    pub fn insert(&mut self, at: u32, count: u32) {
        let mut segments = Vec::with_capacity(self.segments.len() + 1);
        let mut evicted = std::mem::take(&mut self.evicted);
        let mut push = |segment: Segment| {
            let kept = segment.len.min(self.limit.saturating_sub(segment.current));
            if kept < segment.len {
                Self::record_eviction(
                    &mut evicted,
                    segment.source + kept..segment.source + segment.len,
                );
            }
            self.push(&mut segments, segment);
        };
        for segment in &self.segments {
            if segment.current + segment.len <= at {
                push(*segment);
            } else if segment.current >= at {
                push(Segment {
                    current: segment.current.saturating_add(count),
                    ..*segment
                });
            } else {
                let head = at - segment.current;
                push(Segment {
                    len: head,
                    ..*segment
                });
                push(Segment {
                    source: segment.source + head,
                    len: segment.len - head,
                    current: at.saturating_add(count),
                });
            }
        }
        self.segments = segments;
        self.evicted = evicted;
    }

    fn record_eviction(evicted: &mut Vec<Range<u32>>, mut source: Range<u32>) {
        let first = evicted.partition_point(|range| range.end < source.start);
        let count = evicted[first..].partition_point(|range| range.start <= source.end);
        if count > 0 {
            source.start = source.start.min(evicted[first].start);
            source.end = source.end.max(evicted[first + count - 1].end);
        }
        evicted.splice(first..first + count, [source]);
    }

    /// Records `count` indices deleted from current index `at`.
    pub fn delete(&mut self, at: u32, count: u32) {
        let end = at.saturating_add(count);
        let mut segments = Vec::with_capacity(self.segments.len() + 1);
        for segment in &self.segments {
            let segment_end = segment.current + segment.len;
            if segment_end <= at {
                self.push(&mut segments, *segment);
                continue;
            }
            if segment.current >= end {
                self.push(
                    &mut segments,
                    Segment {
                        current: segment.current - count,
                        ..*segment
                    },
                );
                continue;
            }
            if segment.current < at {
                let head = at - segment.current;
                self.push(
                    &mut segments,
                    Segment {
                        len: head,
                        ..*segment
                    },
                );
            }
            if segment_end > end {
                let skipped = end - segment.current;
                self.push(
                    &mut segments,
                    Segment {
                        source: segment.source + skipped,
                        len: segment.len - skipped,
                        current: at,
                    },
                );
            }
        }
        self.segments = segments;
    }

    /// Records `count` indices moved from current index `at` to the gap at
    /// `before` (a permutation, not a shift, so the map is no longer monotone).
    /// Both indices are current coordinates, as every other edit takes them.
    pub fn move_block(&mut self, at: u32, count: u32, before: u32) {
        let end = at.saturating_add(count);
        if count == 0 || (before >= at && before <= end) {
            return;
        }
        let target = if before > end { before - count } else { before };
        let permuted = |current: u32| {
            if current >= at && current < end {
                target + (current - at)
            } else if before > end && current >= end && current < before {
                current - count
            } else if before < at && current >= before && current < at {
                current + count
            } else {
                current
            }
        };
        // split every segment against the three current intervals the move
        // distinguishes, then reorder the pieces by source: the map stays
        // searchable by source and every lookup finds its permuted position
        let bounds = [at, end, before];
        let mut pieces: Vec<(u32, u32, u32)> = Vec::new();
        for segment in &self.segments {
            let segment_start = segment.current;
            let segment_end = segment.current + segment.len;
            let mut cuts = vec![segment_start, segment_end];
            cuts.extend(
                bounds
                    .into_iter()
                    .filter(|b| *b > segment_start && *b < segment_end),
            );
            cuts.sort_unstable();
            cuts.dedup();
            for window in cuts.windows(2) {
                let (start, stop) = (window[0], window[1]);
                if start >= stop {
                    continue;
                }
                let source = segment.source + (start - segment.current);
                let current = permuted(start);
                let len = stop - start;
                if current < self.limit {
                    pieces.push((source, len.min(self.limit - current), current));
                }
            }
        }
        pieces.sort_unstable_by_key(|(source, _, _)| *source);
        let mut segments = Vec::with_capacity(pieces.len());
        for (source, len, current) in pieces {
            self.push(
                &mut segments,
                Segment {
                    source,
                    len,
                    current,
                },
            );
        }
        self.segments = segments;
    }

    /// Appends a segment clipped to the limit, merging gapless neighbors.
    fn push(&self, segments: &mut Vec<Segment>, mut segment: Segment) {
        if segment.current >= self.limit {
            return;
        }
        segment.len = segment.len.min(self.limit - segment.current);
        if segment.len == 0 {
            return;
        }
        if let Some(last) = segments.last_mut()
            && last.source + last.len == segment.source
            && last.current + last.len == segment.current
        {
            last.len += segment.len;
            return;
        }
        segments.push(segment);
    }
}

/// Both axes of one preserved sheet.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SheetAxes {
    pub rows: AxisMap,
    pub cols: AxisMap,
}

impl Default for SheetAxes {
    fn default() -> Self {
        Self {
            rows: AxisMap::identity(MAX_ROWS),
            cols: AxisMap::identity(MAX_COLS),
        }
    }
}

impl SheetAxes {
    pub fn is_identity(&self) -> bool {
        self.rows.is_identity() && self.cols.is_identity()
    }

    /// Where the source `ranges` sit now, each widened over tracks inserted inside it. A whole row
    /// or column stays whole and a deleted range is left out; `None` when the edits leave open
    /// where one of them ends.
    #[doc(hidden)]
    pub fn follow_ranges(&self, ranges: &[CellRange]) -> Option<Vec<CellRange>> {
        if self.is_identity() {
            return Some(ranges.to_vec());
        }
        let mut followed = Vec::with_capacity(ranges.len());
        for range in ranges {
            let rows = self.rows.hull(range.start.row..range.end.row + 1)?;
            let cols = self.cols.hull(range.start.col..range.end.col + 1)?;
            if !rows.is_empty() && !cols.is_empty() {
                followed.push(CellRange::new(
                    CellRef::new(rows.start, cols.start),
                    CellRef::new(rows.end - 1, cols.end - 1),
                ));
            }
        }
        Some(followed)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ranges_follow_inserted_deleted_and_moved_rows() {
        let follow = |ranges: &str, edit: fn(&mut AxisMap)| {
            let mut axes = SheetAxes::default();
            edit(&mut axes.rows);
            let ranges: Vec<_> = ranges
                .split(' ')
                .map(|range| CellRange::parse_a1(range).unwrap())
                .collect();
            axes.follow_ranges(&ranges)
                .map(|ranges| ranges.iter().map(CellRange::to_a1).collect::<Vec<_>>())
        };
        let at = |ranges: &[&str]| Some(ranges.iter().map(|&range| range.to_owned()).collect());
        assert_eq!(follow("A2:B4", |rows| rows.insert(0, 2)), at(&["A4:B6"]));
        assert_eq!(follow("A2:B4", |rows| rows.insert(2, 1)), at(&["A2:B5"]));
        assert_eq!(follow("A2:B4", |rows| rows.insert(4, 1)), at(&["A2:B4"]));
        assert_eq!(follow("A2:B4", |rows| rows.delete(0, 2)), at(&["A1:B2"]));
        assert_eq!(follow("A2:B4 D9", |rows| rows.delete(1, 3)), at(&["D6"]));
        assert_eq!(
            follow("A1:A1048576", |rows| rows.insert(0, 1)),
            at(&["A1:A1048576"])
        );
        let inside = follow("A2:B4", |rows| rows.move_block(1, 1, 4));
        assert_eq!(inside, at(&["A2:B4"]));
        let above = follow("A2:B4", |rows| rows.move_block(8, 1, 0));
        assert_eq!(above, at(&["A3:B5"]));
        let out = follow("A2:B4", |rows| rows.move_block(2, 1, 9));
        assert_eq!(out, None);
        let widened = follow("A2:B4", |rows| {
            rows.insert(2, 1);
            rows.move_block(50, 1, 60);
        });
        assert_eq!(widened, at(&["A2:B5"]));
        let mixed = follow("A2:B4", |rows| {
            rows.insert(2, 1);
            rows.move_block(50, 1, 3);
        });
        assert_eq!(mixed, None);
        let edge = |at: u32| {
            let mut axes = SheetAxes::default();
            axes.rows.insert(2, 1);
            axes.rows.delete(at, 2);
            axes.follow_ranges(&[CellRange::parse_a1("A2:B4").unwrap()])
        };
        assert_eq!(edge(3), None);
        assert_eq!(edge(0), None);
        assert_eq!(edge(4), Some(vec![CellRange::parse_a1("A2:B4").unwrap()]));
        let replaced = follow("A2:B4", |rows| {
            rows.insert(2, 1);
            rows.delete(3, 2);
            rows.delete(1, 1);
        });
        assert_eq!(replaced, None);
        let to_the_end = follow("A2:A1048576", |rows| rows.insert(0, 1));
        assert_eq!(to_the_end, at(&["A3:A1048576"]));
        let cut = follow("A2:A1048576", |rows| {
            rows.insert(3, 1);
            rows.delete(4, 1_048_572);
        });
        assert_eq!(cut, None);
    }

    /// Every run of three inserts and deletes on a sheet of six tracks, against ranges whose edges
    /// each edit moves in turn.
    #[test]
    fn a_followed_span_is_where_the_edits_leave_it_or_unknown() {
        type Spans = Vec<(Range<u32>, Range<u32>)>;
        const LIMIT: u32 = 6;
        fn check(map: &AxisMap, spans: &Spans, edits: u32) {
            for (source, now) in spans {
                if let Some(hull) = map.hull(source.clone()) {
                    let gone = hull.is_empty() && now.is_empty();
                    assert!(gone || hull == *now, "{source:?} {now:?} {map:?}");
                }
            }
            if edits == 0 {
                return;
            }
            let moved = |start: &dyn Fn(u32) -> u32, end: &dyn Fn(u32) -> u32| -> Spans {
                let spans = spans.iter().cloned();
                spans
                    .map(|(source, now)| (source, start(now.start)..end(now.end)))
                    .collect()
            };
            for (at, count) in (0..LIMIT).flat_map(|at| [(at, 1), (at, 2)]) {
                let mut longer = map.clone();
                longer.insert(at, count);
                let pushed = |edge: u32| LIMIT.min(edge + count);
                let start = |edge| if at <= edge { pushed(edge) } else { edge };
                let end = |edge| if at < edge { pushed(edge) } else { edge };
                check(&longer, &moved(&start, &end), edits - 1);
                if at + count <= LIMIT {
                    let mut shorter = map.clone();
                    shorter.delete(at, count);
                    let pulled = |edge: u32| edge - edge.saturating_sub(at).min(count);
                    check(&shorter, &moved(&pulled, &pulled), edits - 1);
                }
            }
        }
        let spans = (0..LIMIT).flat_map(|start| (start + 1..=LIMIT).map(move |end| start..end));
        let spans = spans.filter(|span| *span != (0..LIMIT));
        let spans = spans.map(|span| (span.clone(), span)).collect();
        check(&AxisMap::identity(LIMIT), &spans, 3);
    }

    #[test]
    fn insert_shifts_everything_at_and_after_the_point() {
        let mut map = AxisMap::identity(100);
        map.insert(3, 2);
        assert_eq!(map.current(2), Some(2));
        assert_eq!(map.current(3), Some(5));
        assert_eq!(map.current(99), None);
        assert_eq!(map.source(3), None);
        assert_eq!(map.source(4), None);
        assert_eq!(map.source(5), Some(3));
        assert!(!map.is_identity());
        assert!(map.is_monotone());
    }

    #[test]
    fn a_moved_block_permutes_both_axes_and_round_trips() {
        let mut map = AxisMap::identity(10);
        map.move_block(1, 2, 5);
        // 1,2 step over nothing: they land in the gap before 5, and 3,4 close up
        assert_eq!(map.current(0), Some(0));
        assert_eq!(map.current(1), Some(3));
        assert_eq!(map.current(2), Some(4));
        assert_eq!(map.current(3), Some(1));
        assert_eq!(map.current(4), Some(2));
        assert_eq!(map.current(5), Some(5));
        assert_eq!(map.source(3), Some(1));
        assert_eq!(map.source(1), Some(3));
        assert!(!map.is_identity());
        assert!(!map.is_monotone());
    }

    #[test]
    fn a_block_moved_earlier_lands_before_the_tracks_it_passed() {
        let mut map = AxisMap::identity(10);
        map.move_block(6, 2, 1);
        assert_eq!(map.current(1), Some(3));
        assert_eq!(map.current(5), Some(7));
        assert_eq!(map.current(6), Some(1));
        assert_eq!(map.current(7), Some(2));
        assert_eq!(map.current(8), Some(8));
        assert_eq!(map.source(1), Some(6));
        assert_eq!(map.source(7), Some(5));
    }

    #[test]
    fn a_move_after_an_insert_permutes_current_positions_not_source_ones() {
        let mut map = AxisMap::identity(10);
        map.insert(1, 1);
        // B moved to column C by the insert; moving A after D puts it on D and
        // closes the columns between, so B lands back on B
        assert_eq!(map.current(1), Some(2));
        map.move_block(0, 1, 4);
        assert_eq!(map.current(0), Some(3));
        assert_eq!(map.current(1), Some(1));
        assert_eq!(map.current(2), Some(2));
        assert_eq!(map.source(3), Some(0));
        assert_eq!(map.source(1), Some(1));
    }

    #[test]
    fn a_deleted_index_resolves_to_the_next_survivor() {
        let mut map = AxisMap::identity(100);
        map.delete(3, 2);
        assert_eq!(map.current_at_or_after(2), Some(2));
        assert_eq!(map.current_at_or_after(3), Some(3));
        assert_eq!(map.current_at_or_after(4), Some(3));
        assert_eq!(map.current_at_or_after(5), Some(3));
        map.insert(3, 2);
        assert_eq!(map.current_at_or_after(4), Some(5));
        map.delete(90, 10);
        assert_eq!(map.current_at_or_after(97), None);
    }

    #[test]
    fn delete_drops_the_span_and_pulls_later_indices_back() {
        let mut map = AxisMap::identity(100);
        map.delete(3, 2);
        assert_eq!(map.current(2), Some(2));
        assert_eq!(map.current(3), None);
        assert_eq!(map.current(4), None);
        assert_eq!(map.current(5), Some(3));
        assert_eq!(map.source(3), Some(5));
        assert_eq!(map.current_ranges(0..10), vec![0..3, 3..8]);
    }

    #[test]
    fn inverse_edits_restore_identity() {
        let mut map = AxisMap::identity(100);
        map.insert(3, 2);
        map.delete(3, 2);
        for index in 0..98 {
            assert_eq!(map.current(index), Some(index));
            assert_eq!(map.source(index), Some(index));
        }
        assert_eq!(map.current(98), None);
        assert_eq!(map.current(99), None);
        map.delete(10, 4);
        map.insert(10, 4);
        assert_eq!(map.current(9), Some(9));
        assert_eq!(map.current(10), None);
        assert_eq!(map.current(14), Some(14));
        assert_eq!(map.source(12), None);
    }

    #[test]
    fn current_ranges_split_around_inserted_indices() {
        let mut map = AxisMap::identity(100);
        map.insert(4, 3);
        assert_eq!(map.current_ranges(0..10), vec![0..4, 7..13]);
        assert_eq!(map.current_ranges(20..20), Vec::<Range<u32>>::new());
    }

    #[test]
    fn bounded_current_ranges_match_full_scan_after_axis_edits() {
        let mut map = AxisMap::identity(100);
        let mut maps = vec![map.clone()];
        map.insert(4, 3);
        maps.push(map.clone());
        map.delete(20, 2);
        maps.push(map.clone());
        map.insert(20, 2);
        maps.push(map.clone());
        map.delete(4, 3);
        maps.push(map.clone());
        for map in maps {
            for start in 0..=105 {
                for end in 0..=105 {
                    assert_eq!(
                        map.current_ranges_bounded(start..end),
                        map.current_ranges(start..end),
                        "{start}..{end}, {map:?}"
                    );
                }
            }
        }
    }
}
