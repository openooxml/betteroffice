use std::collections::BTreeSet;

use docx_parse::paragraph::{Paragraph, TrackedChangeInfo};
use yrs::Any;

use super::{
    Lowered, ProjectionContext, ProjectionError, ProjectionFamily, ProjectionHooks, StoryPosition,
};
use crate::{ParagraphProperties, SegmentContent, StorySegment};

pub(super) struct Hooks;
pub(super) const MARKS: &[&str] = &["ins", "del", "rPrChange"];

#[derive(Default)]
pub(super) struct StoryData {
    raw_mark_offsets: Vec<usize>,
}

impl ProjectionHooks for Hooks {
    fn family(&self) -> ProjectionFamily {
        ProjectionFamily::Markers
    }

    fn setup_story(
        &self,
        context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        _segments: &[StorySegment],
    ) -> Result<(), ProjectionError> {
        if context.source.has_comment_ranges || context.markers.has_comments(story.id) {
            story
                .result
                .defer(self.family(), "commentRanges", story.id, None);
        }
        story.state.markers.raw_mark_offsets = context.markers.raw_offsets(context.txn, story.id);
        if context.source.has_revision_ranges {
            story
                .result
                .defer(self.family(), "revisions", story.id, None);
        }
        Ok(())
    }

    fn wrap(
        &self,
        _context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        segment: &StorySegment,
        _content: &mut Lowered,
    ) -> Result<(), ProjectionError> {
        if matches!(segment.content, SegmentContent::Text(_)) {
            return Ok(());
        }
        for kind in MARKS
            .iter()
            .copied()
            .filter(|kind| super::story::has_mark(segment, kind))
        {
            story.defer_here(self.family(), kind);
        }
        Ok(())
    }

    fn finish_paragraph(
        &self,
        _context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        props: Option<&ParagraphProperties>,
        source: Option<&Paragraph>,
        paragraph: &mut Paragraph,
    ) -> Result<(), ProjectionError> {
        let index = Some(story.state.paragraph_index);
        let live = |kind| {
            props
                .and_then(|props| props.values.get(kind))
                .is_some_and(|value| match value {
                    Any::Null | Any::Undefined => false,
                    Any::Array(entries) => !entries.is_empty(),
                    _ => true,
                })
        };
        for (kind, marker) in [
            ("pPrIns", &mut paragraph.p_pr_ins),
            ("pPrDel", &mut paragraph.p_pr_del),
        ] {
            *marker = tracked_info(
                props.and_then(|props| props.values.get(kind)),
                None,
                &mut story.result.session_revision_placeholders,
            );
        }
        if live("pPrChange") {
            story.defer_here(self.family(), "pPrChange");
            paragraph.property_changes = source.and_then(|source| source.property_changes.clone());
        }
        if live("bookmarks") {
            story
                .result
                .defer(self.family(), "bookmarks", story.id, index);
        } else {
            paragraph
                .content
                .retain(|entry| !matches!(entry.node_type(), "bookmarkStart" | "bookmarkEnd"));
        }
        if story.state.markers.raw_mark_offsets[story
            .state
            .markers
            .raw_mark_offsets
            .partition_point(|offset| *offset < story.state.paragraph_start)..]
            .first()
            .is_some_and(|offset| *offset <= story.state.offset)
            || source.is_some_and(|source| {
                source
                    .content
                    .iter()
                    .any(|inline| inline.node_type() == "rawXml")
            })
        {
            story
                .result
                .defer(self.family(), "rawInline", story.id, index);
        }
        Ok(())
    }
}

/// The change info a revision mark carries; a session revision gets a placeholder id unless `mapped`.
pub(super) fn tracked_info(
    value: Option<&Any>,
    mapped: Option<f64>,
    placeholders: &mut BTreeSet<u64>,
) -> Option<TrackedChangeInfo> {
    let Some(Any::Map(value)) = value else {
        return None;
    };
    let field = |key: &str| {
        value
            .get(key)
            .filter(|value| !matches!(value, Any::Null | Any::Undefined))
    };
    let text = |key: &str| match field(key) {
        Some(Any::String(text)) if !text.is_empty() => Some(text.to_string()),
        _ => None,
    };
    let id = match (mapped, field("revisionId").or_else(|| field("id"))) {
        (Some(id), _) => id,
        (None, Some(Any::Number(id))) if id.is_finite() => *id,
        (None, Some(Any::BigInt(id))) => *id as f64,
        (None, Some(Any::String(id))) => parse_js_number(id).unwrap_or_else(|| {
            let placeholder = fnv53(id);
            placeholders.insert(placeholder);
            placeholder as f64
        }),
        _ => 0.0,
    };
    Some(TrackedChangeInfo {
        id,
        author: text("author").unwrap_or_else(|| "Unknown".to_owned()),
        date: text("date"),
    })
}

/// The finite number JavaScript's `Number(text)` reads, if any.
fn parse_js_number(text: &str) -> Option<f64> {
    let text = text.trim_matches(|c: char| c.is_whitespace() || c == '\u{feff}');
    if text.is_empty() {
        return Some(0.0);
    }
    for (prefix, radix) in [("0x", 16), ("0o", 8), ("0b", 2)] {
        if let Some(digits) = text
            .get(..2)
            .filter(|head| head.eq_ignore_ascii_case(prefix))
            .map(|_| &text[2..])
            .filter(|digits| !digits.is_empty())
        {
            return digits
                .chars()
                .all(|c| c.is_digit(radix))
                .then(|| {
                    digits.chars().fold(0.0, |value, c| {
                        value * f64::from(radix) + f64::from(c.to_digit(radix).unwrap())
                    })
                })
                .filter(|value| value.is_finite());
        }
    }
    if !text
        .bytes()
        .all(|byte| byte.is_ascii_digit() || matches!(byte, b'+' | b'-' | b'.' | b'e' | b'E'))
    {
        return None;
    }
    text.parse::<f64>().ok().filter(|value| value.is_finite())
}

fn fnv53(text: &str) -> u64 {
    let hash = text.bytes().fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
        (hash ^ u64::from(byte)).wrapping_mul(0x0100_0000_01b3)
    });
    hash & ((1 << 53) - 1)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_revision_ids_as_javascript_numbers() {
        for (text, number) in [
            ("12", Some(12.0)),
            (" 7 ", Some(7.0)),
            ("", Some(0.0)),
            ("0x1A", Some(26.0)),
            ("1e3", Some(1000.0)),
            ("41:2", None),
            ("Infinity", None),
            ("-0x1", None),
            ("é", None),
        ] {
            assert_eq!(parse_js_number(text), number, "{text}");
        }
    }

    #[test]
    fn repro_m9_nel_prefixed_revision_id_is_a_session_id() {
        let revision_id = "\u{0085}7";
        let stamp = Any::from(std::collections::HashMap::from([(
            "revisionId".to_owned(),
            Any::from(revision_id),
        )]));
        let mut placeholders = BTreeSet::new();
        let info = tracked_info(Some(&stamp), None, &mut placeholders).unwrap();
        let expected = fnv53(revision_id);

        assert_eq!(
            (info.id, placeholders),
            (expected as f64, BTreeSet::from([expected]))
        );
    }
}
