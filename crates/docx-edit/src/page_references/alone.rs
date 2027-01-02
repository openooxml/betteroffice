use std::collections::BTreeMap;

use docx_parse::serializer::S13PageNumber;
use serde_json::Value;
use yrs::Any;

use super::fields::{pageref, updated};
use crate::{SegmentContent, StorySegment};

/// The page references and formulas of a paragraph and the paragraph as it was seeded but with the
/// numbers that they show in `live`. `None` without a new number, or where a reference came, went or
/// changed in anything else.
pub(crate) fn renumbered(
    seeded: &[StorySegment],
    live: &[StorySegment],
) -> Option<(Vec<S13PageNumber>, Vec<StorySegment>)> {
    let mut shown = live.iter().filter_map(field);
    let displays = shown.clone().map(|field| field.display);
    if displays.eq(seeded
        .iter()
        .filter_map(|segment| Some(field(segment)?.display)))
    {
        return None;
    }
    let mut numbers = Vec::new();
    let mut segments = Vec::with_capacity(seeded.len());
    for segment in seeded {
        let mut segment = segment.clone();
        if let Some(before) = field(&segment) {
            let after = shown.next()?;
            let same = before.display == after.display && before.data == after.data;
            if !(same || before.updates_to(&after)?) || before.fixed() != after.fixed() {
                return None;
            }
            if let Some(((code, locked, from), (.., to))) = before.number().zip(after.number()) {
                numbers.push(S13PageNumber {
                    code,
                    locked,
                    from,
                    to,
                });
            } else if !same {
                return None;
            }
            let next = [after.display, after.data].map(|text| Any::from(text.to_owned()));
            if let SegmentContent::OtherEmbed { payload, .. } = &mut segment.content {
                payload.extend(
                    ["displayText", "fieldData"]
                        .map(str::to_owned)
                        .into_iter()
                        .zip(next),
                );
            }
        }
        segments.push(segment);
    }
    shown.next().is_none().then_some((numbers, segments))
}

/// A page reference, a contents field that shows one, or a formula.
struct Field<'a> {
    payload: &'a BTreeMap<String, Any>,
    display: &'a str,
    data: &'a str,
}

fn field(segment: &StorySegment) -> Option<Field<'_>> {
    let SegmentContent::OtherEmbed { payload, .. } = &segment.content else {
        return None;
    };
    let text = |key| match payload.get(key) {
        Some(Any::String(text)) => Some(text.as_ref()),
        _ => None,
    };
    if !matches!(text("fieldType"), Some("PAGEREF" | "TOC"))
        && !text("instruction").is_some_and(docx_parse::is_formula)
    {
        return None;
    }
    Some(Field {
        payload,
        display: text("displayText")?,
        data: text("fieldData")?,
    })
}

impl Field<'_> {
    /// The field without its number.
    fn fixed(&self) -> BTreeMap<&str, &Any> {
        let entries = self
            .payload
            .iter()
            .map(|(key, value)| (key.as_str(), value));
        entries
            .filter(|(key, _)| !matches!(*key, "displayText" | "fieldData"))
            .collect()
    }

    /// Whether an update makes this field show what `after` does.
    fn updates_to(&self, after: &Self) -> Option<bool> {
        let data = updated(self.data, self.display, after.display)?;
        let after: Value = serde_json::from_str(after.data).ok()?;
        Some(data == after)
    }

    /// The code of the page reference or formula, whether it is locked and the number it shows.
    fn number(&self) -> Option<(String, bool, String)> {
        let mut data: Value = serde_json::from_str(self.data).ok()?;
        if data["fieldType"] != "TOC" {
            let code = data["instruction"].as_str()?.to_owned();
            return Some((code, data["fldLock"] == true, self.display.to_owned()));
        }
        let (field, label) = pageref(&mut data, self.display)?;
        let code = field["instruction"].as_str()?.to_owned();
        let locked = field["fldLock"] == true;
        Some((code, locked, self.display[label].to_owned()))
    }
}
