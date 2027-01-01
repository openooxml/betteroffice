//! The left-to-right mark that keeps a number of a mixed list label where Word puts it.

use crate::display_list::{is_rtl_strong, texts_base_is_rtl};
use crate::types::{ParagraphBlock, Run};

const MARK: char = '\u{200e}';
pub(crate) const MARK_LEN: u32 = MARK.len_utf8() as u32;

/// Each character of `label` and whether it starts a number that follows right-to-left letters
/// with no mark between them.
fn numbers_after_rtl(label: &str) -> impl Iterator<Item = (char, bool)> {
    let mut rtl = false;
    label.chars().map(move |ch| {
        let number = rtl && ch.is_ascii_digit();
        if number || ch == MARK || ch.is_alphabetic() {
            rtl = is_rtl_strong(ch);
        }
        (ch, number)
    })
}

/// Gives the list label of a left-to-right paragraph the form layout measures and draws, with a
/// mark before each number that follows right-to-left letters: Word reads it with the paragraph,
/// the bidi algorithm with the letters before it. The label itself stays as the file writes it.
#[doc(hidden)]
pub fn mark_label(paragraph: &mut ParagraphBlock) {
    let Some(attrs) = paragraph.attrs.as_mut() else {
        return;
    };
    attrs.list_marker_drawn = attrs
        .list_marker
        .as_deref()
        .filter(|label| {
            !label.is_ascii()
                && numbers_after_rtl(label).any(|(_, number)| number)
                && attrs.bidi != Some(true)
                && !runs_base_is_rtl(&paragraph.runs)
        })
        .map(|label| {
            numbers_after_rtl(label)
                .flat_map(|(ch, number)| number.then_some(MARK).into_iter().chain([ch]))
                .collect()
        });
}

/// Whether text without `w:bidi` reads from right to left.
#[doc(hidden)]
pub fn runs_base_is_rtl(runs: &[Run]) -> bool {
    texts_base_is_rtl(runs.iter().filter_map(|run| match run {
        Run::Text(text) => Some((text.text.as_str(), text.fmt.rtl == Some(true))),
        _ => None,
    }))
}

/// Whether each character of `drawn` is a mark that [`mark_label`] put into `label`, or `None`
/// where `drawn` is not `label` with such marks. `drawn` may hold another character in place of a
/// nonbreaking hyphen the font lacks.
pub(crate) fn marks(label: &str, drawn: &str) -> Option<Vec<bool>> {
    let mut label = label.chars().peekable();
    let marks: Vec<_> = drawn
        .chars()
        .map(
            |ch| match label.next_if(|&next| next == ch || (next == '\u{2011}' && ch != MARK)) {
                Some(_) => Some(false),
                None => (ch == MARK).then_some(true),
            },
        )
        .collect::<Option<_>>()?;
    (label.next().is_none() && marks.contains(&true)).then_some(marks)
}

/// The pieces of the drawn `label` without its marks, with the byte offsets of the marks left out
/// of each.
pub(crate) fn plain_label_runs<'a>(
    label: &str,
    runs: impl Iterator<Item = &'a str> + Clone,
) -> Vec<(String, Vec<u32>)> {
    let drawn: String = runs.clone().collect();
    let Some(marks) = marks(label, &drawn) else {
        return runs.map(|run| (run.to_owned(), Vec::new())).collect();
    };
    let mut marks = marks.into_iter();
    runs.map(|run| {
        let (mut text, mut at) = (String::with_capacity(run.len()), Vec::new());
        for ((offset, ch), mark) in run.char_indices().zip(&mut marks) {
            if mark {
                at.push(offset as u32);
            } else {
                text.push(ch);
            }
        }
        (text, at)
    })
    .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The label and its drawn form.
    fn marked(label: &str, bidi: Option<bool>, text: &str, rtl: bool) -> (String, Option<String>) {
        let mut paragraph = serde_json::from_value(serde_json::json!({
            "id": 0,
            "runs": [{ "kind": "text", "text": text, "rtl": rtl }],
            "attrs": { "listMarker": label, "listMarkerDrawn": "old", "bidi": bidi }
        }))
        .unwrap();
        mark_label(&mut paragraph);
        let attrs = paragraph.attrs.unwrap();
        (attrs.list_marker.unwrap(), attrs.list_marker_drawn)
    }

    #[test]
    fn a_number_after_right_to_left_letters_is_drawn_with_a_mark() {
        for (label, expected) in [
            ("אבג1", "אבג\u{200e}1"),
            ("אבג 1.2)", "אבג \u{200e}1.2)"),
            ("ابج(12)", "ابج(\u{200e}12)"),
            ("1.א.2", "1.א.\u{200e}2"),
            ("1 אבג 2 ב3", "1 אבג \u{200e}2 ב\u{200e}3"),
            ("א\u{200e}1 ב2", "א\u{200e}1 ב\u{200e}2"),
        ] {
            let (kept, drawn) = marked(label, None, "Item", false);
            assert_eq!(kept, label);
            assert_eq!(drawn.as_deref(), Some(expected));
            let marks = marks(label, expected).unwrap();
            let plain = expected.chars().zip(&marks).filter(|(_, mark)| !**mark);
            assert_eq!(plain.map(|(ch, _)| ch).collect::<String>(), label);
            let halves = expected.split_at(expected.char_indices().nth(2).unwrap().0);
            let pieces = plain_label_runs(label, [halves.0, halves.1].into_iter());
            assert_eq!(
                pieces
                    .iter()
                    .map(|(text, _)| text.as_str())
                    .collect::<String>(),
                label
            );
            let left_out = pieces.iter().map(|(_, at)| at.len()).sum::<usize>();
            assert_eq!(left_out, marks.iter().filter(|mark| **mark).count());
        }
    }

    #[test]
    fn every_other_label_is_drawn_as_it_is() {
        for label in [
            "1.",
            "a1",
            "•",
            "א.",
            "1.אבג",
            "אבג a1",
            "אבג\u{200e} 1",
            "א\u{200e}1",
            "é1",
            "",
        ] {
            assert_eq!(marked(label, None, "Item", false), (label.to_owned(), None));
            assert_eq!(marks(label, label), None);
        }
        assert_eq!(marks("א1", "ב\u{200e}1"), None);
        let hyphen = marks("א\u{2011}1", "א\u{2010}\u{200e}1");
        assert_eq!(hyphen, Some(vec![false, false, true, false]));
    }

    #[test]
    fn a_label_of_a_right_to_left_paragraph_is_drawn_as_it_is() {
        for (bidi, text, rtl, drawn) in [
            (Some(true), "Item", false, None),
            (None, "שלום", true, None),
            (None, "Item", true, Some("א\u{200e}1 1".to_owned())),
        ] {
            assert_eq!(marked("א1 1", bidi, text, rtl), ("א1 1".to_owned(), drawn));
        }
    }
}
