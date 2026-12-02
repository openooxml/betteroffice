use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

/// Most items a summary holds, whatever `SummaryOptions::max_items` asks for.
pub const MAX_SUMMARY_ITEMS: usize = 10_000;
/// Most distinct locations a summary counts.
pub const MAX_SUMMARY_LOCATIONS: usize = 1024;

/// What happened at a place.
#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ChangeItemKind {
    Added,
    Removed,
    Modified,
}

/// Bounds of a summary.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", default)]
pub struct SummaryOptions {
    /// Most items to return; the rest are counted and `truncated` is set.
    pub max_items: usize,
    /// Most characters of a `before` or `after` text.
    pub max_text_chars: usize,
}

impl Default for SummaryOptions {
    fn default() -> Self {
        Self {
            max_items: 200,
            max_text_chars: 240,
        }
    }
}

/// One readable change. `anchor` is the format's machine address, `location` a label for a person.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChangeItem<Anchor> {
    pub kind: ChangeItemKind,
    pub anchor: Anchor,
    pub location: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after: Option<String>,
    /// The tracked-change author, when the change is tracked.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub author: Option<String>,
    /// The Yrs client that made the change, when known.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub client_id: Option<u64>,
    pub tracked: bool,
}

/// Counts over every change found, including those past the item cap.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChangeCounts {
    pub total: usize,
    pub added: usize,
    pub removed: usize,
    pub modified: usize,
    pub tracked: usize,
    /// Results that changed only because what they depend on did; they are not items.
    pub derived: usize,
    pub by_location: BTreeMap<String, usize>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChangeSummary<Anchor> {
    pub items: Vec<ChangeItem<Anchor>>,
    pub counts: ChangeCounts,
    /// Whether items or location counts were dropped for the caps.
    pub truncated: bool,
}

/// Collects items under the caps of `SummaryOptions`.
pub struct SummaryBuilder<Anchor> {
    items: Vec<ChangeItem<Anchor>>,
    counts: ChangeCounts,
    truncated: bool,
    max_items: usize,
    max_text_chars: usize,
}

impl<Anchor> SummaryBuilder<Anchor> {
    pub fn new(options: &SummaryOptions) -> Self {
        Self {
            items: Vec::new(),
            counts: ChangeCounts::default(),
            truncated: false,
            max_items: options.max_items.min(MAX_SUMMARY_ITEMS),
            max_text_chars: options.max_text_chars,
        }
    }

    pub fn push(&mut self, mut item: ChangeItem<Anchor>) {
        let counts = &mut self.counts;
        counts.total += 1;
        match item.kind {
            ChangeItemKind::Added => counts.added += 1,
            ChangeItemKind::Removed => counts.removed += 1,
            ChangeItemKind::Modified => counts.modified += 1,
        }
        counts.tracked += usize::from(item.tracked);
        if let Some(count) = counts.by_location.get_mut(&item.location) {
            *count += 1;
        } else if counts.by_location.len() < MAX_SUMMARY_LOCATIONS {
            counts.by_location.insert(item.location.clone(), 1);
        } else {
            self.truncated = true;
        }
        if self.items.len() >= self.max_items {
            self.truncated = true;
            return;
        }
        let max = self.max_text_chars;
        for text in [&mut item.before, &mut item.after].into_iter().flatten() {
            if text.chars().nth(max).is_some() {
                self.truncated = true;
                *text = clip(text, max);
            }
        }
        self.items.push(item);
    }

    /// Counts `count` recalculated results that are not items.
    pub fn derived(&mut self, count: usize) {
        self.counts.derived += count;
    }

    pub fn finish(self) -> ChangeSummary<Anchor> {
        ChangeSummary {
            items: self.items,
            counts: self.counts,
            truncated: self.truncated,
        }
    }
}

/// `text` cut to `max` characters, ending in an ellipsis when cut.
pub fn clip(text: &str, max: usize) -> String {
    match text.char_indices().nth(max) {
        Some((end, _)) => format!("{}…", &text[..end]),
        None => text.to_owned(),
    }
}

/// What differs between `before` and `after`: their texts without the common prefix and suffix,
/// widened to whole words.
pub fn changed_span<'a>(before: &'a str, after: &'a str) -> (&'a str, &'a str) {
    if before == after {
        return ("", "");
    }
    let word = |ch: Option<char>| ch.is_some_and(|ch| !ch.is_whitespace());
    let mut prefix = before
        .char_indices()
        .zip(after.chars())
        .take_while(|((_, left), right)| left == right)
        .last()
        .map_or(0, |((at, ch), _)| at + ch.len_utf8());
    while prefix > 0
        && word(before[..prefix].chars().next_back())
        && (word(before[prefix..].chars().next()) || word(after[prefix..].chars().next()))
    {
        prefix = before[..prefix]
            .char_indices()
            .next_back()
            .map_or(0, |(at, _)| at);
    }
    let (rest_before, rest_after) = (&before[prefix..], &after[prefix..]);
    let mut suffix = rest_before
        .chars()
        .rev()
        .zip(rest_after.chars().rev())
        .take_while(|(left, right)| left == right)
        .map(|(ch, _)| ch.len_utf8())
        .sum::<usize>();
    while suffix > 0 {
        let (head_before, head_after) = (
            &rest_before[..rest_before.len() - suffix],
            &rest_after[..rest_after.len() - suffix],
        );
        let tail = &rest_before[rest_before.len() - suffix..];
        if word(tail.chars().next())
            && (word(head_before.chars().next_back()) || word(head_after.chars().next_back()))
        {
            suffix -= tail.chars().next().map_or(0, char::len_utf8);
        } else {
            break;
        }
    }
    (
        &rest_before[..rest_before.len() - suffix],
        &rest_after[..rest_after.len() - suffix],
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    fn item(location: &str) -> ChangeItem<u32> {
        ChangeItem {
            kind: ChangeItemKind::Modified,
            anchor: 0,
            location: location.to_owned(),
            before: Some("a".repeat(10)),
            after: None,
            author: None,
            client_id: None,
            tracked: false,
        }
    }

    #[test]
    fn spans_widen_to_words() {
        assert_eq!(
            changed_span("due by Friday noon", "due by Thursday noon"),
            ("Friday", "Thursday")
        );
        assert_eq!(changed_span("same", "same"), ("", ""));
        assert_eq!(changed_span("a b", "a b c"), ("", " c"));
        assert_eq!(changed_span("ab", "abc"), ("ab", "abc"));
        assert_eq!(
            changed_span("héllo wörld", "héllo wörld!"),
            ("wörld", "wörld!")
        );
    }

    #[test]
    fn clipped_text_sets_truncated_even_under_the_item_cap() {
        for max_text_chars in [0, 4] {
            let options = SummaryOptions {
                max_items: 5,
                max_text_chars,
            };
            let mut builder = SummaryBuilder::new(&options);
            builder.push(item("A"));
            let summary = builder.finish();
            assert!(summary.truncated, "{max_text_chars}");
            assert_eq!(summary.items.len(), 1);
        }
        let mut builder = SummaryBuilder::new(&SummaryOptions::default());
        builder.push(item("A"));
        assert!(!builder.finish().truncated);
    }

    #[test]
    fn caps_set_truncated_but_counts_stay_whole() {
        let options = SummaryOptions {
            max_items: 2,
            max_text_chars: 4,
        };
        let mut builder = SummaryBuilder::new(&options);
        for location in ["A", "A", "B"] {
            builder.push(item(location));
        }
        let summary = builder.finish();
        assert!(summary.truncated);
        assert_eq!(summary.items.len(), 2);
        assert_eq!(summary.items[0].before.as_deref(), Some("aaaa…"));
        assert_eq!(summary.counts.total, 3);
        assert_eq!(summary.counts.by_location["A"], 2);
    }
}
