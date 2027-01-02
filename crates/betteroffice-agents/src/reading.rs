use std::hash::{DefaultHasher, Hash, Hasher};
use std::ops::Range;

use serde::{Deserialize, Serialize};

use crate::{DocumentToolError, Result};

/// UTF-16 units one answer holds unless a single match or unit is longer.
const MAX_TEXT: usize = 16_000;
const CONTEXT: usize = 80;
const MAX_PARTS: usize = 1_000;

/// A literal search within one paragraph or cell.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct GrepOptions {
    pub query: String,
    /// When absent: false in Word and PowerPoint, true in Excel.
    pub case_sensitive: Option<bool>,
    /// No letter, digit, or underscore may touch the match.
    pub whole_word: bool,
    /// A story ID, or a sheet in Excel. Everything is searched when absent.
    pub story: Option<String>,
    /// 20 when absent, at most 100.
    pub limit: Option<u32>,
    /// `next_cursor` of the answer before, with otherwise unchanged options.
    pub cursor: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GrepResult<M> {
    pub matches: Vec<M>,
    pub next_cursor: Option<String>,
    pub version: String,
    /// Word stories the engine cannot search: cells of a tracked table row, a tracked control.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub skipped_stories: Option<usize>,
}

/// Offsets are UTF-16 units of the paragraph or cell.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Hit {
    pub start: usize,
    pub end: usize,
    pub text: String,
    pub context: String,
    pub context_start: usize,
}

/// A window of a longer text, in UTF-16 units.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadOptions {
    pub start: usize,
    /// 4,000 when absent, at most 16,000.
    pub length: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextWindow {
    pub text: String,
    pub start: usize,
    pub end: usize,
    /// Of the whole text.
    pub length: usize,
    pub next_start: Option<usize>,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ReadFormat {
    /// The text as the file stores it, which is what `grep` and edits match.
    #[default]
    Text,
    /// The Markdown export of the file. In Word it shows the characters of symbol fonts and the
    /// text of text boxes, which `Text` does not.
    Markdown,
}

/// One portion of a file, from `from` up to, not including, the unit that holds `to`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadFrom<A> {
    /// The start of the file when absent.
    #[serde(default = "Option::default")]
    pub from: Option<A>,
    #[serde(default = "Option::default")]
    pub to: Option<A>,
    /// UTF-16 units; 16,000 when absent, at most 64,000.
    #[serde(default)]
    pub max_chars: Option<usize>,
    #[serde(default)]
    pub format: ReadFormat,
}

impl<A> Default for ReadFrom<A> {
    fn default() -> Self {
        Self {
            from: None,
            to: None,
            max_chars: None,
            format: ReadFormat::Text,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Portion<A> {
    pub version: String,
    pub text: String,
    /// The units of `text`, in order.
    pub parts: Vec<Part<A>>,
    /// Pass it as `from` to go on.
    pub next: Option<A>,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Part<A> {
    /// Where the unit starts in the portion's text, in UTF-16 units.
    pub start: usize,
    pub anchor: A,
}

pub(crate) fn invalid(message: impl Into<String>) -> DocumentToolError {
    DocumentToolError::new("INVALID_ARGUMENT", message)
}

pub(crate) fn bounded(
    value: Option<usize>,
    default: usize,
    max: usize,
    name: &str,
) -> Result<usize> {
    match value.unwrap_or(default) {
        value if (1..=max).contains(&value) => Ok(value),
        _ => Err(invalid(format!("{name} must be from 1 to {max}."))),
    }
}

pub(crate) fn utf16(text: &str) -> usize {
    text.chars().map(char::len_utf16).sum()
}

/// What an item adds to an answer, in UTF-16 units.
pub(crate) fn json_length(item: &impl Serialize) -> Result<usize> {
    Ok(utf16(
        &serde_json::to_string(item).map_err(DocumentToolError::engine)?,
    ))
}

/// The byte where UTF-16 offset `at` falls, moved back out of a surrogate pair.
pub(crate) fn byte_at(text: &str, at: usize) -> usize {
    let mut units = 0;
    for (byte, c) in text.char_indices() {
        units += c.len_utf16();
        if units > at {
            return byte;
        }
    }
    text.len()
}

/// The first `units` of a text, and the length of the whole.
pub(crate) fn beginning(text: &str, units: usize) -> (String, usize) {
    (text[..byte_at(text, units)].to_owned(), utf16(text))
}

pub(crate) fn next_offset(offset: usize, limit: usize, total: usize) -> Option<usize> {
    let next = offset.saturating_add(limit);
    (next < total).then_some(next)
}

pub(crate) fn window(text: &str, options: &ReadOptions) -> Result<TextWindow> {
    let total = utf16(text);
    if options.start > total {
        return Err(invalid(format!("start must be from 0 to {total}.")));
    }
    let length = bounded(options.length, 4_000, MAX_TEXT, "length")?;
    let from = byte_at(text, options.start);
    let start = utf16(&text[..from]);
    let mut to = byte_at(text, options.start + length);
    if to == from {
        to += text[from..].chars().next().map_or(0, char::len_utf8);
    }
    let end = start + utf16(&text[from..to]);
    Ok(TextWindow {
        text: text[from..to].to_owned(),
        start,
        end,
        length: total,
        next_start: (to < text.len()).then_some(end),
    })
}

/// One character for one, so offsets survive; `ß` and `İ` have no single counterpart and stay.
fn fold(c: char) -> char {
    fn single(mut chars: impl Iterator<Item = char>) -> Option<char> {
        chars.next().filter(|_| chars.next().is_none())
    }
    if c == 'ı' {
        return c;
    }
    let upper = single(c.to_uppercase()).unwrap_or(c);
    single(upper.to_lowercase()).unwrap_or(upper)
}

fn joins_word(c: Option<char>) -> bool {
    c.is_some_and(|c| c.is_alphanumeric() || c == '_')
}

/// One search over units in a fixed order. The cursor names the unit and place to go on from and
/// holds a digest of the version and options, so nothing is kept between calls.
pub(crate) struct Search {
    query: String,
    case_sensitive: bool,
    whole_word: bool,
    limit: usize,
    version: String,
    digest: u64,
    from: (u64, usize),
    per_unit: usize,
}

impl Search {
    pub fn new(options: &GrepOptions, version: String, case_sensitive: bool) -> Result<Self> {
        let query = &options.query;
        if query.is_empty() || utf16(query) > 1_000 || query.contains(['\r', '\n']) {
            return Err(invalid(
                "query must be 1–1000 characters of literal text within one paragraph or cell.",
            ));
        }
        let case_sensitive = options.case_sensitive.unwrap_or(case_sensitive);
        let limit = bounded(options.limit.map(|n| n as usize), 20, 100, "limit")?;
        let mut hasher = DefaultHasher::new();
        (
            &version,
            query,
            case_sensitive,
            options.whole_word,
            &options.story,
        )
            .hash(&mut hasher);
        let digest = hasher.finish();
        let from = match &options.cursor {
            None => (0, 0),
            Some(cursor) => cursor
                .strip_prefix(&format!("{digest:016x}."))
                .and_then(|place| place.split_once('.'))
                .and_then(|(unit, byte)| Some((unit.parse().ok()?, byte.parse().ok()?)))
                .ok_or_else(|| {
                    DocumentToolError::new(
                        "STALE_CURSOR",
                        "Search changed or the document was edited. Repeat grep without cursor.",
                    )
                })?,
        };
        Ok(Self {
            query: if case_sensitive {
                query.clone()
            } else {
                query.chars().map(fold).collect()
            },
            case_sensitive,
            whole_word: options.whole_word,
            limit,
            version,
            digest,
            from,
            per_unit: usize::MAX,
        })
    }

    /// Reports a unit once, however often it holds the query.
    pub fn once_per_unit(mut self) -> Self {
        self.per_unit = 1;
        self
    }

    /// The number of the first unit this page looks at; units before it need not be read.
    pub fn first_unit(&self) -> u64 {
        self.from.0
    }

    /// Fills a page. `units` are numbered in rising order and start at [`Search::first_unit`];
    /// `place` turns a hit into the match.
    pub fn page<U, M: Serialize>(
        self,
        units: impl IntoIterator<Item = Result<(u64, U)>>,
        text: impl Fn(&U) -> &str,
        mut place: impl FnMut(&U, Hit) -> Result<M>,
    ) -> Result<GrepResult<M>> {
        let mut matches = Vec::new();
        let mut size = 0;
        let mut next_cursor = None;
        'units: for unit in units {
            let (number, unit) = unit?;
            let text = text(&unit);
            let after = if number == self.from.0 {
                self.from.1
            } else {
                0
            };
            let most = self.per_unit.min(self.limit - matches.len() + 1);
            for range in self.ranges(text, after, most) {
                let start = range.start;
                let found = place(&unit, hit(text, range))?;
                let cost = 100 + json_length(&found)?;
                if matches.len() == self.limit || !matches.is_empty() && size + cost > MAX_TEXT {
                    next_cursor = Some(format!("{:016x}.{number}.{start}", self.digest));
                    break 'units;
                }
                matches.push(found);
                size += cost;
            }
        }
        Ok(GrepResult {
            matches,
            next_cursor,
            version: self.version,
            skipped_stories: None,
        })
    }

    /// Up to `max` matches at or behind byte `after`, as byte ranges of `text`.
    fn ranges(&self, text: &str, after: usize, max: usize) -> Vec<Range<usize>> {
        let mut found = Vec::new();
        let Some(rest) = text.get(after..) else {
            return found;
        };
        let folded: String = if self.case_sensitive {
            rest.to_owned()
        } else {
            rest.chars().map(fold).collect()
        };
        // Folding can change how many bytes a character has, never how many characters there are.
        let mut places = rest
            .char_indices()
            .map(|(byte, _)| byte)
            .chain([rest.len()])
            .zip(
                folded
                    .char_indices()
                    .map(|(byte, _)| byte)
                    .chain([folded.len()]),
            )
            .peekable();
        let mut original = |at: usize| {
            while places.next_if(|(_, folded)| *folded < at).is_some() {}
            places.peek().map(|(byte, _)| *byte)
        };
        let mut at = 0;
        while found.len() < max {
            let Some(start) = folded[at..].find(&self.query).map(|start| at + start) else {
                break;
            };
            let end = start + self.query.len();
            if self.whole_word
                && (joins_word(folded[..start].chars().next_back())
                    || start == 0 && joins_word(text[..after].chars().next_back())
                    || joins_word(folded[end..].chars().next()))
            {
                at = start + folded[start..].chars().next().map_or(1, char::len_utf8);
                continue;
            }
            let (Some(from), Some(to)) = (original(start), original(end)) else {
                break;
            };
            found.push(after + from..after + to);
            at = end;
        }
        found
    }
}

fn fits(left: &mut usize, c: char) -> bool {
    let rest = left.checked_sub(c.len_utf16());
    *left = rest.unwrap_or_default();
    rest.is_some()
}

fn hit(text: &str, range: Range<usize>) -> Hit {
    let mut left = CONTEXT;
    let before = text[..range.start]
        .char_indices()
        .rev()
        .take_while(|(_, c)| fits(&mut left, *c))
        .last()
        .map_or(range.start, |(byte, _)| byte);
    let mut left = CONTEXT;
    let behind = text[range.end..]
        .chars()
        .take_while(|c| fits(&mut left, *c))
        .map(char::len_utf8)
        .sum::<usize>()
        + range.end;
    let start = utf16(&text[..range.start]);
    Hit {
        start,
        end: start + utf16(&text[range.clone()]),
        text: text[range.clone()].to_owned(),
        context: text[before..behind].to_owned(),
        context_start: start - utf16(&text[before..range.start]),
    }
}

/// Fills a portion with whole units. It holds at least one, so reading always goes on. Units that
/// are `joined` to the one before them count as one part.
pub(crate) fn portion<A>(
    version: String,
    units: impl IntoIterator<Item = Result<(A, String)>>,
    max_chars: Option<usize>,
    joined: impl Fn(&A, &A) -> bool,
) -> Result<Portion<A>> {
    let max = bounded(max_chars, MAX_TEXT, 4 * MAX_TEXT, "maxChars")?;
    let mut portion = Portion {
        version,
        text: String::new(),
        parts: Vec::new(),
        next: None,
    };
    let (mut length, mut parts) = (0, 0);
    for unit in units {
        let (anchor, text) = unit?;
        let last = portion.parts.last();
        let new = !last.is_some_and(|part: &Part<A>| joined(&part.anchor, &anchor));
        let units = utf16(&text);
        if new && parts == MAX_PARTS || parts > 0 && length + units > max {
            portion.next = Some(anchor);
            return Ok(portion);
        }
        parts += usize::from(new);
        portion.parts.push(Part {
            start: length,
            anchor,
        });
        portion.text.push_str(&text);
        length += units;
    }
    Ok(portion)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn grep(options: &GrepOptions, units: &[&str]) -> Result<GrepResult<(usize, usize, String)>> {
        let search = Search::new(options, "v1".into(), false)?;
        let units: Vec<_> = units
            .iter()
            .enumerate()
            .map(|(i, u)| (i as u64, *u))
            .skip_while(|(i, _)| *i < search.first_unit())
            .map(Ok)
            .collect();
        search.page(
            units,
            |unit| unit,
            |_, hit| Ok((hit.start, hit.end, hit.text)),
        )
    }

    fn options(query: &str) -> GrepOptions {
        GrepOptions {
            query: query.into(),
            ..Default::default()
        }
    }

    #[test]
    fn following_the_cursor_finds_every_match_once() {
        let units = ["cat Cat", "", "a😀cat catcat", "dog", "CAT"];
        for whole_word in [false, true] {
            let all = GrepOptions {
                whole_word,
                ..options("cat")
            };
            let expected = grep(&all, &units).unwrap().matches;
            assert_eq!(expected.len(), if whole_word { 4 } else { 6 });
            let mut page = GrepOptions {
                limit: Some(1),
                ..all
            };
            let mut found = Vec::new();
            loop {
                let result = grep(&page, &units).unwrap();
                found.extend(result.matches);
                page.cursor = result.next_cursor;
                if page.cursor.is_none() {
                    break;
                }
            }
            assert_eq!(found, expected);
        }
    }

    #[test]
    fn a_cursor_of_another_search_is_refused() {
        let units = ["cat cat"];
        let first = GrepOptions {
            limit: Some(1),
            ..options("cat")
        };
        let cursor = grep(&first, &units).unwrap().next_cursor;
        assert!(cursor.is_some());
        let other = GrepOptions {
            cursor,
            ..options("ca")
        };
        assert_eq!(grep(&other, &units).unwrap_err().code, "STALE_CURSOR");
    }

    #[test]
    fn whole_words_need_no_word_character_beside_them() {
        let whole = |query: &str, text: &str| {
            let options = GrepOptions {
                whole_word: true,
                ..options(query)
            };
            let starts = |m: (usize, usize, String)| m.0;
            grep(&options, &[text])
                .unwrap()
                .matches
                .into_iter()
                .map(starts)
                .collect::<Vec<_>>()
        };
        assert_eq!(whole("C++", "Learn C++ today, not C++now"), [6]);
        assert_eq!(whole("a a", "xa a a"), [3]);
        assert_eq!(whole("cat", "cat_1 cat1 écat cat"), [16]);
    }

    #[test]
    fn letters_that_change_length_with_case_keep_offsets_right() {
        // U+212A is a three-byte K, U+1E9E a three-byte sharp s.
        let text = "\u{212a}elvin STRA\u{1e9e}E İi ıI";
        let found = |query: &str| grep(&options(query), &[text]).unwrap().matches;
        assert_eq!(found("kelvin"), [(0, 6, "\u{212a}elvin".into())]);
        assert_eq!(found("straße"), [(7, 13, "STRA\u{1e9e}E".into())]);
        assert_eq!(
            found("i").iter().map(|m| m.0).collect::<Vec<_>>(),
            [4, 15, 18]
        );
        let sigma = grep(&options("οδος"), &["ΟΔΟΣ"]).unwrap();
        assert_eq!(sigma.matches.len(), 1);
    }

    #[test]
    fn context_is_measured_in_utf16_units_and_splits_no_character() {
        let text = format!("x{}cat{}y", "😀".repeat(41), "é".repeat(90));
        let hit = hit(
            &text,
            text.find("cat").unwrap()..text.find("cat").unwrap() + 3,
        );
        assert_eq!(
            hit.context,
            format!("{}cat{}", "😀".repeat(40), "é".repeat(80))
        );
        assert_eq!((hit.context_start, hit.start), (3, 83));
    }

    #[test]
    fn a_window_never_splits_a_character() {
        let read = |start, length| {
            let options = ReadOptions {
                start,
                length: Some(length),
            };
            window("a😀b", &options).unwrap()
        };
        assert_eq!(
            (read(0, 2).text.as_str(), read(0, 2).next_start),
            ("a", Some(1))
        );
        assert_eq!((read(2, 1).text.as_str(), read(2, 1).start), ("😀", 1));
        assert_eq!(read(3, 5).next_start, None);
        assert_eq!(read(4, 1).text, "");
    }

    #[test]
    fn portions_hold_whole_units_and_join_to_the_whole() {
        let units = ["one ", "a much longer unit ", "😀 ", "end"];
        let read = |from: usize, max| {
            let units = units.iter().enumerate().skip(from);
            portion(
                "v1".into(),
                units.map(|(i, u)| Ok((i, (*u).to_owned()))),
                Some(max),
                |_, _| false,
            )
        };
        let (mut text, mut from) = (String::new(), 0);
        loop {
            let portion = read(from, 7).unwrap();
            for part in &portion.parts {
                let start = byte_at(&portion.text, part.start);
                assert!(portion.text[start..].starts_with(units[part.anchor]));
            }
            text.push_str(&portion.text);
            let Some(next) = portion.next else { break };
            from = next;
        }
        assert_eq!(text, units.concat());
        assert_eq!(read(0, 0).unwrap_err().code, "INVALID_ARGUMENT");
    }

    #[test]
    fn a_portion_holds_a_thousand_parts_however_short_they_are() {
        let read = |joined: fn(&usize, &usize) -> bool| {
            let units = (0..5_000).map(|i| Ok((i, String::new())));
            portion("v1".into(), units, None, joined).unwrap().next
        };
        assert_eq!(read(|_, _| false), Some(1_000));
        assert_eq!(read(|a, b| a / 3 == b / 3), Some(3_000));
    }
}
