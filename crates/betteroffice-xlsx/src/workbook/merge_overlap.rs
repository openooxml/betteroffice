use std::collections::BTreeMap;

use xlsx_model::CellRange;

/// Whether any two valid ranges share a cell.
///
/// Sweeps down the rows with the ranges still open keyed by first column.
/// Those are disjoint, so a new range only has to look left until it passes
/// one that ends before it.
pub(super) fn any_overlap(ranges: &[CellRange]) -> bool {
    let mut order: Vec<&CellRange> = ranges.iter().collect();
    order.sort_unstable_by_key(|range| range.start.row);
    let mut open: BTreeMap<u32, &CellRange> = BTreeMap::new();
    for range in order {
        while let Some((&first, left)) = open.range(..=range.end.col).next_back() {
            if left.end.row < range.start.row {
                open.remove(&first);
            } else if left.end.col >= range.start.col {
                return true;
            } else {
                break;
            }
        }
        open.insert(range.start.col, range);
    }
    false
}

#[cfg(test)]
mod tests {
    use proptest::prelude::*;
    use xlsx_model::CellRef;

    use super::*;

    fn pairwise(ranges: &[CellRange]) -> bool {
        ranges.iter().enumerate().any(|(index, range)| {
            ranges[index + 1..]
                .iter()
                .any(|other| range.overlaps(other))
        })
    }

    fn grid_ranges(size: u32, span: u32) -> impl Strategy<Value = Vec<CellRange>> {
        let range = (0..size, 0..size, 0..span, 0..span).prop_map(|(row, col, down, right)| {
            CellRange::new(
                CellRef::new(row, col),
                CellRef::new(row + down, col + right),
            )
        });
        prop::collection::vec(range, 0..12)
    }

    proptest! {
        #![proptest_config(ProptestConfig::with_cases(4_000))]

        #[test]
        fn the_sweep_matches_the_pairwise_scan(
            ranges in prop_oneof![grid_ranges(6, 3), grid_ranges(16, 4), grid_ranges(30, 12)],
        ) {
            prop_assert_eq!(any_overlap(&ranges), pairwise(&ranges));
        }
    }
}
