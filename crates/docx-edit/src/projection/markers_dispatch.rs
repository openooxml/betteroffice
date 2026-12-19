use std::collections::{BTreeSet, HashMap};

use docx_parse::inline::{InlineNode, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent, TrackedChangeInfo};
use yrs::Any;

use super::{
    Lowered, ProjectionContext, ProjectionError, ProjectionFamily, ProjectionHooks, StoryPosition,
};
use crate::save::revision_ids::{SaveRevisionIds, js_space};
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
        context: &mut ProjectionContext<'_, '_>,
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
        let source_mark =
            source.is_some_and(|source| source.p_pr_ins.is_some() || source.p_pr_del.is_some());
        for (kind, marker, retained) in [
            (
                "pPrIns",
                &mut paragraph.p_pr_ins,
                source.and_then(|source| source.p_pr_ins.as_ref()),
            ),
            (
                "pPrDel",
                &mut paragraph.p_pr_del,
                source.and_then(|source| source.p_pr_del.as_ref()),
            ),
        ] {
            let value = props.and_then(|props| props.values.get(kind));
            *marker = if context.save_revision_ids.is_none()
                || (!source_mark && is_session_revision(value))
            {
                tracked_info(
                    value,
                    None,
                    &mut story.result.session_revision_placeholders,
                    context.save_revision_ids.as_deref_mut(),
                )
            } else {
                None
            };
            if marker.is_none() && live(kind) {
                story.defer_here(self.family(), kind);
                *marker = retained.cloned();
            }
        }
        if live("pPrChange") {
            story.defer_here(self.family(), "pPrChange");
            paragraph.property_changes = source.and_then(|source| source.property_changes.clone());
        }
        if live("bookmarks") {
            if !context.native_save
                || story.id != "body"
                || restore_boundary_bookmark(
                    source,
                    props,
                    paragraph,
                    context.input.root_stories.is_none(),
                )
                .is_none()
            {
                story
                    .result
                    .defer(self.family(), "bookmarks", story.id, index);
            }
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

fn plain_utf16_len(content: &[ParagraphContent]) -> Option<usize> {
    content.iter().try_fold(0, |length, item| {
        let ParagraphContent::Inline(InlineNode::Run(run)) = item else {
            return None;
        };
        run.content.iter().try_fold(length, |len, part| match part {
            RunContent::Text { text, .. } => Some(len + text.encode_utf16().count()),
            _ => None,
        })
    })
}

fn restore_boundary_bookmark(
    source: Option<&Paragraph>,
    props: Option<&ParagraphProperties>,
    paragraph: &mut Paragraph,
    direct: bool,
) -> Option<()> {
    let source = &source?.content;
    let ParagraphContent::Inline(InlineNode::BookmarkStart(mark)) = source.first()? else {
        return None;
    };
    if mark.col_first.is_some()
        || mark.col_last.is_some()
        || !mark.id.is_finite()
        || mark.id.fract() != 0.0
        || mark.name.is_empty()
    {
        return None;
    }
    let collapsed = matches!(
        source.get(1),
        Some(ParagraphContent::Inline(InlineNode::BookmarkEnd(_)))
    );
    let end = if collapsed { 1 } else { source.len() - 1 };
    let ParagraphContent::Inline(InlineNode::BookmarkEnd(stop)) = source.get(end)? else {
        return None;
    };
    let runs = if collapsed {
        &source[2..]
    } else {
        &source[1..end]
    };
    if stop.id != mark.id || runs.is_empty() || paragraph.content.is_empty() {
        return None;
    }
    let end_offset = if collapsed && direct {
        0
    } else {
        if plain_utf16_len(runs)? == 0 {
            return None;
        }
        let len = plain_utf16_len(&paragraph.content)?;
        if collapsed { 0 } else { len }
    };
    let Any::Array(entries) = props?.values.get("bookmarks")? else {
        return None;
    };
    let [Any::Map(a), Any::Map(b)] = entries.as_ref() else {
        return None;
    };
    if a.len() != 4
        || b.len() != 3
        || a.get("kind")? != &Any::from("start")
        || b.get("kind")? != &Any::from("end")
        || a.get("id")? != &Any::Number(mark.id)
        || b.get("id")? != &Any::Number(mark.id)
        || a.get("name")? != &Any::from(mark.name.as_str())
        || a.get("offset")? != &Any::Number(0.0)
        || b.get("offset")? != &Any::Number(end_offset as f64)
    {
        return None;
    }
    paragraph.content.insert(0, source[0].clone());
    let pos = if collapsed {
        1
    } else {
        paragraph.content.len()
    };
    paragraph.content.insert(pos, source[end].clone());
    Some(())
}

pub(super) fn revision_id(value: &HashMap<String, Any>) -> Option<&Any> {
    let field = |key| {
        value
            .get(key)
            .filter(|value| !matches!(value, Any::Null | Any::Undefined))
    };
    field("revisionId").or_else(|| field("id"))
}

pub(super) fn is_session_revision(value: Option<&Any>) -> bool {
    let Some(Any::Map(value)) = value else {
        return false;
    };
    let Some(Any::String(id)) = revision_id(value) else {
        return false;
    };
    id.split_once(':').is_some_and(|(client, clock)| {
        [client, clock]
            .into_iter()
            .all(|part| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit()))
    })
}

/// The change info a revision mark carries; a session revision gets a placeholder id unless `mapped`.
pub(super) fn tracked_info(
    value: Option<&Any>,
    mapped: Option<f64>,
    placeholders: &mut BTreeSet<u64>,
    save_ids: Option<&mut SaveRevisionIds>,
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
    let id = match (mapped, revision_id(value)) {
        (Some(id), _) => id,
        (None, Some(Any::Number(id))) if id.is_finite() => *id,
        (None, Some(Any::BigInt(id))) => *id as f64,
        (None, Some(Any::String(id))) => parse_js_number(id).unwrap_or_else(|| {
            let (placeholder, number) = if let Some(save_ids) = save_ids {
                save_ids.placeholder(id)
            } else {
                let placeholder = fnv53(id);
                (placeholder, placeholder as f64)
            };
            placeholders.insert(placeholder);
            number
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
    let text = text.trim_matches(js_space);
    if text.is_empty() {
        return Some(0.0);
    }
    for (prefix, radix) in [("0x", 16_u32), ("0o", 8), ("0b", 2)] {
        if text
            .get(..2)
            .is_some_and(|head| head.eq_ignore_ascii_case(prefix))
        {
            return parse_radix_number(&text[2..], radix);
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

fn parse_radix_number(digits: &str, radix: u32) -> Option<f64> {
    if digits.is_empty() {
        return None;
    }
    let mut leading = 0_u64;
    let mut shift = 0;
    let mut sticky = false;
    let width = radix.trailing_zeros();
    for digit in digits.chars() {
        let digit = u64::from(digit.to_digit(radix)?);
        if leading < 1 << 54 {
            leading = (leading << width) | digit;
        } else {
            shift += width;
            sticky |= digit != 0;
            if shift > 1023 {
                return None;
            }
        }
    }
    let dropped = (u64::BITS - leading.leading_zeros()).saturating_sub(53);
    if dropped == 0 {
        return Some(leading as f64);
    }
    let half = 1 << (dropped - 1);
    let tail = leading & ((half << 1) - 1);
    let high = leading >> dropped;
    let rounded = high + u64::from(tail > half || (tail == half && (sticky || high & 1 != 0)));
    let number = rounded as f64 * 2.0_f64.powi((shift + dropped) as i32);
    number.is_finite().then_some(number)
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
            ("\u{feff}7\u{2029}", Some(7.0)),
            ("\u{0085}7", None),
            ("", Some(0.0)),
            ("0x1A", Some(26.0)),
            (
                "0x1000000000000081",
                Some(f64::from_bits(0x43b0_0000_0000_0001)),
            ),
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
        let info = tracked_info(Some(&stamp), None, &mut placeholders, None).unwrap();
        let expected = fnv53(revision_id);

        assert_eq!(
            (info.id, placeholders),
            (expected as f64, BTreeSet::from([expected]))
        );
    }
}
