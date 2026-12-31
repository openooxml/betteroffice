use std::collections::{HashMap, HashSet};
use std::hash::Hash;

/// The ids in both lists that have to move to turn the order of `before` into that of `after`:
/// all but a longest run that already stands in order.
pub(crate) fn moved<T: Copy + Eq + Hash>(
    before: impl Iterator<Item = T>,
    after: impl Iterator<Item = T>,
) -> HashSet<T> {
    let places: HashMap<_, _> = before.enumerate().map(|(place, id)| (id, place)).collect();
    let kept: Vec<(usize, T)> = after
        .filter_map(|id| Some((*places.get(&id)?, id)))
        .collect();
    let mut ends: Vec<usize> = Vec::new();
    let mut previous = vec![None; kept.len()];
    for (index, (place, _)) in kept.iter().enumerate() {
        let length = ends.partition_point(|&end| kept[end].0 < *place);
        previous[index] = length.checked_sub(1).map(|shorter| ends[shorter]);
        match ends.get_mut(length) {
            Some(end) => *end = index,
            None => ends.push(index),
        }
    }
    let mut moved: HashSet<_> = kept.iter().map(|(_, id)| *id).collect();
    let mut next = ends.last().copied();
    while let Some(index) = next {
        moved.remove(&kept[index].1);
        next = previous[index];
    }
    moved
}

#[cfg(test)]
mod tests {
    use super::*;

    fn check(before: &[&str], after: &[&str], expected: &[&str]) {
        let mut found: Vec<_> = moved(before.iter().copied(), after.iter().copied())
            .into_iter()
            .collect();
        found.sort_unstable();
        assert_eq!(found, expected, "{before:?} -> {after:?}");
    }

    #[test]
    fn only_what_left_its_run_has_moved() {
        let five = ["a", "b", "c", "d", "e"];
        check(&five, &five, &[]);
        check(&five, &["b", "c", "d", "e", "a"], &["a"]);
        check(&five, &["e", "a", "b", "c", "d"], &["e"]);
        check(&five, &["x", "a", "y", "d", "e"], &[]);
        check(&["a", "b", "c"], &["c", "b", "a"], &["b", "c"]);
        check(&[], &["a"], &[]);
    }
}
