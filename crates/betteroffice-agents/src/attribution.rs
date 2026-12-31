//! The words of the comments that say who changed what.

/// Both texts, from shortly before the place where they part.
pub(crate) fn changed(old: &str, new: &str) -> String {
    let prefix = old
        .chars()
        .zip(new.chars())
        .take_while(|(a, b)| a == b)
        .count();
    let length = old.chars().count().max(new.chars().count());
    let start = prefix
        .saturating_sub(QUOTE / 2)
        .min(length.saturating_sub(QUOTE));
    let (old, new) = (cut(old, start), cut(new, start));
    format!("Changed \"{old}\" to \"{new}\"")
}

const QUOTE: usize = 120;

/// A part of `text` from `start` on, with an ellipsis where something is left out.
pub(crate) fn cut(text: &str, start: usize) -> String {
    let mut chars = text.chars().skip(start);
    let mut short = String::new();
    if start > 0 {
        short.push('…');
    }
    short.extend(chars.by_ref().take(QUOTE));
    if chars.next().is_some() {
        short.push('…');
    }
    short
}
