use std::ops::Range;
use std::sync::{Arc, Mutex, PoisonError};

use regex::{Regex, RegexBuilder};
use serde::{Deserialize, Serialize};

use crate::{DocumentVersion, NoDetail};

/// Characters one token counts as in a [`Budget::Tokens`]; an estimate, not a tokenizer.
pub const CHARS_PER_TOKEN: usize = 4;
/// Characters a read returns when the request names no budget.
pub const DEFAULT_READ_CHARS: usize = 16_000;
/// Outline entries returned when the options name no limit.
pub const DEFAULT_OUTLINE_LIMIT: u32 = 1_000;
/// Most outline entries one call may return.
pub const MAX_OUTLINE_LIMIT: u32 = 100_000;
/// Matches a search returns when the request names no limit.
pub const DEFAULT_FIND_LIMIT: u32 = 100;
/// Most matches one search may return.
pub const MAX_FIND_LIMIT: u32 = 10_000;
/// Characters of text kept each side of a match as its context.
pub const CONTEXT_CHARS: usize = 40;
/// Largest compiled search pattern, in bytes.
const MAX_PATTERN_BYTES: usize = 1 << 20;

/// A read's size limit, counted in characters of the returned content.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum Budget {
    Chars(usize),
    /// [`CHARS_PER_TOKEN`] characters per token.
    Tokens(usize),
}

impl Budget {
    pub fn chars(self) -> usize {
        match self {
            Self::Chars(chars) => chars,
            Self::Tokens(tokens) => tokens.saturating_mul(CHARS_PER_TOKEN),
        }
    }
}

impl Default for Budget {
    fn default() -> Self {
        Self::Chars(DEFAULT_READ_CHARS)
    }
}

/// How a read renders content.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ReadFormat {
    /// Plain text, one line per paragraph, row or cell run.
    #[default]
    Text,
    Markdown,
    /// A JSON array of the format's structured records.
    Structured,
}

impl ReadFormat {
    /// The frame of a page in this format: Structured pages are JSON arrays.
    pub fn frame(self) -> Frame {
        match self {
            Self::Structured => Frame {
                prefix: "[",
                separator: ",",
                suffix: "]",
            },
            Self::Text | Self::Markdown => Frame::default(),
        }
    }
}

/// What to read: from `from` (the start when absent) up to, not including, the unit at `to` (the
/// end when absent), at most `budget`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ReadRange<A> {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub from: Option<A>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub to: Option<A>,
    #[serde(default)]
    pub budget: Budget,
    #[serde(default)]
    pub format: ReadFormat,
}

impl<A> Default for ReadRange<A> {
    fn default() -> Self {
        Self {
            from: None,
            to: None,
            budget: Budget::default(),
            format: ReadFormat::default(),
        }
    }
}

/// Where one unit of a read starts: a character offset into the returned content.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadAnchor<A> {
    pub offset: usize,
    pub anchor: A,
}

/// A bounded read. `next` continues it, `None` at the end of the range. `truncated` says it stopped
/// short of that end: at the budget when `next` is set, else at a size limit of the file.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReadResult<A> {
    pub version: DocumentVersion,
    pub content: String,
    pub anchors: Vec<ReadAnchor<A>>,
    pub next: Option<A>,
    pub truncated: bool,
}

/// One unit of a read: the smallest piece a page never splits.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Piece<A> {
    pub anchor: A,
    pub text: String,
}

/// What surrounds and separates the pieces of one page.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct Frame {
    pub prefix: &'static str,
    pub separator: &'static str,
    pub suffix: &'static str,
}

/// Fills one page from `pieces` within `budget`. A page holds at least one whole piece, so a piece
/// larger than the budget is returned alone and reading always advances. Consecutive pages
/// joined without their frames repeat and skip nothing.
pub fn read_pieces<A>(
    version: DocumentVersion,
    pieces: impl IntoIterator<Item = Piece<A>>,
    budget: Budget,
    frame: Frame,
) -> ReadResult<A> {
    let limit = budget.chars();
    let mut content = String::from(frame.prefix);
    let mut offset = frame.prefix.chars().count();
    let mut used = offset + frame.suffix.chars().count();
    let mut anchors = Vec::new();
    let mut next = None;
    for piece in pieces {
        let separator = if anchors.is_empty() {
            ""
        } else {
            frame.separator
        };
        let separator_chars = separator.chars().count();
        let text_chars = piece.text.chars().count();
        if !anchors.is_empty() && used + separator_chars + text_chars > limit {
            next = Some(piece.anchor);
            break;
        }
        content.push_str(separator);
        offset += separator_chars;
        anchors.push(ReadAnchor {
            offset,
            anchor: piece.anchor,
        });
        content.push_str(&piece.text);
        offset += text_chars;
        used += separator_chars + text_chars;
    }
    content.push_str(frame.suffix);
    ReadResult {
        version,
        content,
        anchors,
        truncated: next.is_some(),
        next,
    }
}

/// Every piece of one version in one format. `cut` says a size limit ended the pieces before the
/// end of the file.
#[derive(Clone, Debug)]
pub struct ReadSource<A> {
    pub version: DocumentVersion,
    pub format: ReadFormat,
    pub pieces: Vec<Piece<A>>,
    pub cut: bool,
}

impl<A: Clone> ReadSource<A> {
    /// One page of `pieces[range]`. A page that reaches the end of cut pieces is `truncated`
    /// with no `next`.
    pub fn page(&self, range: Range<usize>, budget: Budget) -> ReadResult<A> {
        let to_end = range.end == self.pieces.len();
        let mut page = read_pieces(
            self.version.clone(),
            self.pieces[range].iter().cloned(),
            budget,
            self.format.frame(),
        );
        page.truncated |= self.cut && to_end && page.next.is_none();
        page
    }
}

/// The last [`ReadSource`] built, so following `next` does not rebuild it.
#[derive(Debug)]
pub struct ReadCache<A>(Mutex<Option<Arc<ReadSource<A>>>>);

impl<A> Default for ReadCache<A> {
    fn default() -> Self {
        Self(Mutex::new(None))
    }
}

impl<A> ReadCache<A> {
    /// The cached source of `version` in `format`, else the one `build` returns, cached.
    pub fn get_or_build<E>(
        &self,
        version: &DocumentVersion,
        format: ReadFormat,
        build: impl FnOnce() -> Result<ReadSource<A>, E>,
    ) -> Result<Arc<ReadSource<A>>, E> {
        let cached = self
            .0
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .clone()
            .filter(|source| source.version == *version && source.format == format);
        if let Some(source) = cached {
            return Ok(source);
        }
        let source = Arc::new(build()?);
        *self.0.lock().unwrap_or_else(PoisonError::into_inner) = Some(source.clone());
        Ok(source)
    }
}

/// How many entries and which levels an outline lists.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct OutlineOptions {
    /// The deepest heading level listed, 1-based; every level when absent.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub max_level: Option<u8>,
    /// Defaults to 1,000; at most 100,000.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub limit: Option<u32>,
}

impl OutlineOptions {
    pub fn limit(&self) -> Result<usize, String> {
        match self.limit {
            None => Ok(DEFAULT_OUTLINE_LIMIT as usize),
            Some(0) => Err("limit must be positive".to_owned()),
            Some(limit) if limit > MAX_OUTLINE_LIMIT => Err(format!(
                "an outline lists at most {MAX_OUTLINE_LIMIT} entries"
            )),
            Some(limit) => Ok(limit as usize),
        }
    }
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum OutlineKind {
    Heading,
    Table,
    Image,
    Slide,
    Sheet,
}

/// One outline line. `detail` holds what only this format reports.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    rename_all = "camelCase",
    bound(deserialize = "A: Deserialize<'de>, D: Deserialize<'de>")
)]
pub struct OutlineEntry<A, D = NoDetail> {
    pub kind: OutlineKind,
    /// A heading's 1-based level.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub level: Option<u8>,
    pub text: String,
    pub anchor: A,
    /// The 1-based page, or the slide's own number.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_or_slide: Option<u32>,
    #[serde(flatten)]
    pub detail: D,
}

/// The shape of a file at `version`. `summary` holds what only this format counts.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    rename_all = "camelCase",
    bound(deserialize = "A: Deserialize<'de>, D: Deserialize<'de>, S: Deserialize<'de>")
)]
pub struct Outline<A, D = NoDetail, S = NoDetail> {
    pub version: DocumentVersion,
    #[serde(flatten)]
    pub summary: S,
    pub entries: Vec<OutlineEntry<A, D>>,
    /// More entries exist than were listed.
    pub truncated: bool,
}

/// What to find. `text` is a literal unless `regex`; `whole_word` requires word boundaries around
/// the match; matching ignores case unless `match_case`. `within` narrows the search to a
/// format-owned scope.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct FindQuery<S> {
    pub text: String,
    #[serde(default)]
    pub regex: bool,
    #[serde(default)]
    pub whole_word: bool,
    #[serde(default)]
    pub match_case: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub within: Option<S>,
    /// Defaults to 100; at most 10,000.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub limit: Option<u32>,
}

impl<S> FindQuery<S> {
    pub fn new(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            regex: false,
            whole_word: false,
            match_case: false,
            within: None,
            limit: None,
        }
    }

    pub fn limit(&self) -> Result<usize, String> {
        match self.limit {
            None => Ok(DEFAULT_FIND_LIMIT as usize),
            Some(0) => Err("limit must be positive".to_owned()),
            Some(limit) if limit > MAX_FIND_LIMIT => {
                Err(format!("a search returns at most {MAX_FIND_LIMIT} matches"))
            }
            Some(limit) => Ok(limit as usize),
        }
    }

    pub fn matcher(&self) -> Result<TextMatcher, String> {
        TextMatcher::new(&self.text, self.regex, self.whole_word, self.match_case)
    }
}

/// One match: `anchor` is an edit target for the matched text, `context` the text around it.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Found<A> {
    pub anchor: A,
    pub text: String,
    pub context: String,
    /// The 1-based page, or the slide's own number.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_or_slide: Option<u32>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FindResult<A> {
    pub version: DocumentVersion,
    pub matches: Vec<Found<A>>,
    /// More matches exist than were returned.
    pub truncated: bool,
}

/// A place in a file, as a person names it.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
pub enum Location {
    /// A 1-based page and a UTF-16 offset into its text.
    Page { page: u32, offset: u32 },
    /// A UTF-16 offset into one story's text, paragraphs joined by `\n`; `story` defaults to the
    /// body.
    Offset {
        #[serde(default, skip_serializing_if = "Option::is_none")]
        story: Option<String>,
        offset: u32,
    },
    /// A 1-based slide and, optionally, one of its shapes by id.
    Slide {
        slide: u32,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        shape: Option<String>,
    },
    /// A sheet by id or name and an A1 cell.
    Cell { sheet: String, cell: String },
}

/// Finds text by the options of a [`FindQuery`].
#[derive(Clone, Debug)]
pub struct TextMatcher {
    pattern: Regex,
}

impl TextMatcher {
    pub fn new(
        text: &str,
        regex: bool,
        whole_word: bool,
        match_case: bool,
    ) -> Result<Self, String> {
        if text.is_empty() {
            return Err("search text is empty".to_owned());
        }
        let source = if regex {
            text.to_owned()
        } else {
            regex::escape(text)
        };
        let source = if whole_word {
            format!(r"\b(?:{source})\b")
        } else {
            source
        };
        RegexBuilder::new(&source)
            .case_insensitive(!match_case)
            .size_limit(MAX_PATTERN_BYTES)
            .build()
            .map(|pattern| Self { pattern })
            .map_err(|error| format!("invalid search pattern: {error}"))
    }

    /// The non-overlapping, non-empty matches of `haystack`, as byte ranges in order.
    pub fn ranges<'a>(&'a self, haystack: &'a str) -> impl Iterator<Item = Range<usize>> + 'a {
        self.pattern
            .find_iter(haystack)
            .map(|found| found.range())
            .filter(|range| !range.is_empty())
    }
}

/// The UTF-16 length of `text[..byte]`.
pub fn utf16_offset(text: &str, byte: usize) -> u32 {
    text[..byte].encode_utf16().count() as u32
}

/// `range` of `text` with up to [`CONTEXT_CHARS`] characters on each side, on one line.
pub fn context_around(text: &str, range: Range<usize>) -> String {
    let before = text[..range.start]
        .char_indices()
        .rev()
        .nth(CONTEXT_CHARS - 1)
        .map_or(0, |(index, _)| index);
    let after = text[range.end..]
        .char_indices()
        .nth(CONTEXT_CHARS)
        .map_or(text.len(), |(index, _)| range.end + index);
    text[before..after]
        .chars()
        .map(|ch| if ch.is_control() { ' ' } else { ch })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn pieces(texts: &[&str]) -> Vec<Piece<usize>> {
        texts
            .iter()
            .enumerate()
            .map(|(index, text)| Piece {
                anchor: index,
                text: (*text).to_owned(),
            })
            .collect()
    }

    fn version() -> DocumentVersion {
        DocumentVersion::from("v")
    }

    #[test]
    fn budgets_count_four_characters_per_token() {
        assert_eq!(Budget::Chars(7).chars(), 7);
        assert_eq!(Budget::Tokens(7).chars(), 28);
        assert_eq!(
            serde_json::to_string(&Budget::Tokens(3)).unwrap(),
            r#"{"tokens":3}"#
        );
    }

    #[test]
    fn a_page_holds_whole_pieces_within_the_budget() {
        let page = read_pieces(
            version(),
            pieces(&["aaaa\n", "bbbb\n", "cccc\n"]),
            Budget::Chars(10),
            Frame::default(),
        );
        assert_eq!(page.content, "aaaa\nbbbb\n");
        assert_eq!(page.next, Some(2));
        assert!(page.truncated);
        assert_eq!(
            page.anchors
                .iter()
                .map(|anchor| (anchor.offset, anchor.anchor))
                .collect::<Vec<_>>(),
            [(0, 0), (5, 1)]
        );
    }

    #[test]
    fn offsets_count_characters_not_bytes() {
        let page = read_pieces(
            version(),
            pieces(&["\u{1F600}\u{e9}", "b", "c"]),
            Budget::Chars(10),
            Frame {
                prefix: "\u{e9}",
                separator: "\u{2014}",
                suffix: "",
            },
        );
        assert_eq!(
            page.anchors
                .iter()
                .map(|anchor| anchor.offset)
                .collect::<Vec<_>>(),
            [1, 4, 6]
        );
    }

    #[test]
    fn an_oversized_piece_is_returned_alone() {
        let page = read_pieces(
            version(),
            pieces(&["a long piece", "b"]),
            Budget::Chars(3),
            Frame::default(),
        );
        assert_eq!(page.content, "a long piece");
        assert_eq!(page.next, Some(1));
    }

    #[test]
    fn framed_pages_count_their_frame() {
        let frame = Frame {
            prefix: "[",
            separator: ",",
            suffix: "]",
        };
        let page = read_pieces(version(), pieces(&["1", "2", "3"]), Budget::Chars(5), frame);
        assert_eq!(page.content, "[1,2]");
        assert_eq!(page.next, Some(2));
        assert_eq!(
            page.anchors
                .iter()
                .map(|anchor| anchor.offset)
                .collect::<Vec<_>>(),
            [1, 3]
        );
        let empty = read_pieces(version(), pieces(&[]), Budget::Chars(5), frame);
        assert_eq!(empty.content, "[]");
        assert!(!empty.truncated && empty.next.is_none());
    }

    fn source(texts: &[&str], cut: bool) -> ReadSource<usize> {
        ReadSource {
            version: version(),
            format: ReadFormat::Text,
            pieces: pieces(texts),
            cut,
        }
    }

    #[test]
    fn only_the_last_page_of_cut_pieces_says_it_is_truncated() {
        let cut = source(&["a", "b", "c"], true);
        let first = cut.page(0..3, Budget::Chars(2));
        assert_eq!((first.next, first.truncated), (Some(2), true));
        let last = cut.page(2..3, Budget::Chars(2));
        assert_eq!((last.next, last.truncated), (None, true));
        let bounded = cut.page(0..2, Budget::Chars(2));
        assert_eq!((bounded.next, bounded.truncated), (None, false));
        let whole = source(&["a", "b", "c"], false).page(2..3, Budget::Chars(2));
        assert_eq!((whole.next, whole.truncated), (None, false));
    }

    #[test]
    fn the_cache_rebuilds_only_for_another_version_or_format() {
        let cache = ReadCache::default();
        let mut builds = 0;
        let mut read = |version: &str, format| {
            cache
                .get_or_build::<()>(&DocumentVersion::from(version), format, || {
                    builds += 1;
                    Ok(ReadSource {
                        version: DocumentVersion::from(version),
                        format,
                        pieces: pieces(&["a"]),
                        cut: false,
                    })
                })
                .unwrap()
        };
        read("v1", ReadFormat::Text);
        read("v1", ReadFormat::Text);
        read("v1", ReadFormat::Markdown);
        read("v2", ReadFormat::Markdown);
        read("v2", ReadFormat::Markdown);
        assert_eq!(builds, 3);
    }

    #[test]
    fn matching_honours_the_options() {
        let find = |text: &str, regex, whole_word, match_case| {
            TextMatcher::new(text, regex, whole_word, match_case)
                .unwrap()
                .ranges("Cat concat cat. a.b")
                .map(|range| (range.start, range.end))
                .collect::<Vec<_>>()
        };
        assert_eq!(
            find("cat", false, false, false),
            [(0, 3), (7, 10), (11, 14)]
        );
        assert_eq!(find("cat", false, false, true), [(7, 10), (11, 14)]);
        assert_eq!(find("cat", false, true, false), [(0, 3), (11, 14)]);
        assert_eq!(find("a.b", false, false, true), [(16, 19)]);
        assert_eq!(find("c.t", true, true, true), [(11, 14)]);
        assert!(TextMatcher::new("(", true, false, false).is_err());
        assert!(TextMatcher::new("", false, false, false).is_err());
    }

    #[test]
    fn context_stays_on_one_line_around_the_match() {
        let text = format!("{}needle\n{}", "a".repeat(60), "b".repeat(60));
        let range = 60..66;
        let context = context_around(&text, range);
        assert_eq!(
            context,
            format!("{}needle {}", "a".repeat(40), "b".repeat(39))
        );
        assert_eq!(utf16_offset("a\u{1F600}b", 5), 3);
    }

    #[test]
    fn requests_decode_with_defaults() {
        let request: ReadRange<String> =
            serde_json::from_str(r#"{"budget":{"tokens":9}}"#).unwrap();
        assert_eq!(request.budget, Budget::Tokens(9));
        assert_eq!(request.format, ReadFormat::Text);
        let query: FindQuery<()> =
            serde_json::from_str(r#"{"text":"x","wholeWord":true}"#).unwrap();
        assert!(query.whole_word && !query.regex && !query.match_case);
        assert_eq!(query.limit().unwrap(), 100);
    }
}
