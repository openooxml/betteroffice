use std::collections::VecDeque;
use std::hash::{BuildHasher, Hasher, RandomState};
use std::sync::{Mutex, PoisonError};

const MAX_HANDLES: usize = 1024;

/// The places that reading named last, for the edits that name them.
pub(crate) struct Handles<T> {
    name: String,
    /// How many were given, and the last of them.
    held: Mutex<(usize, VecDeque<T>)>,
}

/// What names of `kind` begin with in one opened document, and in no other.
pub(crate) fn names(kind: &str) -> String {
    let document = RandomState::new().build_hasher().finish() as u32;
    format!("{document:08x}:{kind}")
}

impl<T: Clone> Handles<T> {
    pub fn of_one_document(kind: &str) -> Self {
        Self {
            name: names(kind),
            held: Mutex::default(),
        }
    }

    pub fn hold(&self, place: T) -> String {
        let mut held = self.held.lock().unwrap_or_else(PoisonError::into_inner);
        let (given, last) = &mut *held;
        if last.len() == MAX_HANDLES {
            last.pop_front();
        }
        last.push_back(place);
        *given += 1;
        format!("{}{given}", self.name)
    }

    pub fn get(&self, handle: &str) -> Option<T> {
        let number: usize = handle.strip_prefix(&self.name)?.parse().ok()?;
        let held = self.held.lock().unwrap_or_else(PoisonError::into_inner);
        let (given, last) = &*held;
        let since = given.checked_sub(number)?;
        last.iter().rev().nth(since).cloned()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_handle_names_its_place_until_a_thousand_others_were_given() {
        let handles = Handles::of_one_document("match");
        let name = |place: &str| format!("{}{place}", handles.name);
        for place in 1..=1100 {
            assert_eq!(handles.hold(place), name(&place.to_string()));
        }
        for (handle, place) in [("1100", Some(1100)), ("77", Some(77)), ("76", None)] {
            assert_eq!(handles.get(&name(handle)), place);
        }
        for handle in ["0", "1101", "", "-1"] {
            assert_eq!(handles.get(&name(handle)), None);
        }
        for handle in ["m77", "match77", "77", ""] {
            assert_eq!(handles.get(handle), None);
        }
        let one = Handles::of_one_document("match");
        let other = Handles::<i32>::of_one_document("match");
        assert_eq!(other.get(&one.hold(1)), None);
    }
}
