use std::ops::Range;
use std::sync::Arc;

use docx_parse::paragraph_patch::DonorV1;
use yrs::Any;

use crate::ops::utf16_len;
use crate::provenance::{Proof, ProvenEdit};
use crate::seed::LINK_RUNS;
use crate::{SegmentContent, StorySegment};

/// Whether `segments` hold a page reference kept as one unit in a hyperlink.
pub(crate) fn holds_unit(segments: &[StorySegment]) -> bool {
    segments.iter().any(|segment| shown(segment).is_some())
}

/// The story units before the paragraph mark.
pub(crate) fn units_width(segments: &[StorySegment]) -> u32 {
    segments
        .iter()
        .map(|segment| match &segment.content {
            SegmentContent::Text(text) => utf16_len(text),
            SegmentContent::OtherEmbed { .. } => 1,
            SegmentContent::Pilcrow(_) => 0,
        })
        .sum()
}

/// A paragraph with each page reference kept as one unit in a hyperlink as the text it shows, the
/// form its source has.
pub(crate) struct Shown {
    pub(crate) segments: Vec<StorySegment>,
    /// The story unit of each page reference and the text it shows.
    numbers: Vec<(u32, String)>,
}

impl Shown {
    pub(crate) fn new(segments: &[StorySegment]) -> Self {
        let mut at = 0;
        let mut numbers = Vec::new();
        for segment in segments {
            if let Some(text) = shown(segment) {
                numbers.push((at, text.to_owned()));
            }
            at += match &segment.content {
                SegmentContent::Text(text) => utf16_len(text),
                _ => 1,
            };
        }
        let mut result = Self {
            segments: Vec::new(),
            numbers,
        };
        result.segments = segments
            .iter()
            .map(|segment| {
                let mut segment = segment.clone();
                if let Some(text) = shown(&segment) {
                    segment.content = SegmentContent::Text(text.to_owned());
                } else if let SegmentContent::Pilcrow(pilcrow) = &mut segment.content
                    && let Some(Any::Array(bookmarks)) = pilcrow.values.get_mut("bookmarks")
                {
                    *bookmarks = bookmarks.iter().map(|mark| result.bookmark(mark)).collect();
                }
                segment
            })
            .collect();
        result
    }

    /// Where the story unit `at` stands in the shown text.
    fn offset(&self, at: u32) -> u32 {
        self.numbers
            .iter()
            .take_while(|(unit, _)| *unit < at)
            .fold(at, |at, (_, text)| at + utf16_len(text) - 1)
    }

    fn bookmark(&self, mark: &Any) -> Any {
        let Any::Map(values) = mark else {
            return mark.clone();
        };
        let mut values = values.as_ref().clone();
        if let Some(offset) = values.get_mut("offset")
            && let Ok(at) = u32::try_from(offset.clone())
        {
            *offset = Any::from(self.offset(at));
        }
        Any::Map(Arc::new(values))
    }

    pub(crate) fn markers(&self, markers: &[(u32, String, bool)]) -> Vec<(u32, String, bool)> {
        markers
            .iter()
            .map(|(at, key, end)| (self.offset(*at), key.clone(), *end))
            .collect()
    }

    /// The text ranges of the numbers that differ from those of `seeded`.
    pub(crate) fn changed(&self, seeded: &Self) -> Vec<Range<u32>> {
        let paired = self.numbers.len() == seeded.numbers.len();
        self.numbers
            .iter()
            .enumerate()
            .filter(|(index, (_, text))| !paired || seeded.numbers[*index].1 != *text)
            .map(|(_, (unit, text))| {
                let start = self.offset(*unit);
                start..start + utf16_len(text)
            })
            .collect()
    }

    /// `proof` of the edits between `self` and `live` over the shown text.
    pub(crate) fn proof(&self, live: &Self, proof: &Proof) -> Proof {
        Proof {
            seed_width: self.offset(proof.seed_width),
            live_width: live.offset(proof.live_width),
            edits: proof
                .edits
                .iter()
                .map(|edit| ProvenEdit {
                    from: self.offset(edit.from),
                    to: self.offset(edit.to),
                    live_from: live.offset(edit.live_from),
                    live_to: live.offset(edit.live_to),
                    donor: self.donor(edit),
                })
                .collect(),
        }
    }

    /// The donor of `edit` where a page reference counts as text.
    fn donor(&self, edit: &ProvenEdit) -> Option<DonorV1> {
        let number = self
            .numbers
            .iter()
            .map(|(unit, _)| *unit)
            .find(|unit| (edit.from..edit.to).contains(unit));
        Some(match (edit.donor.as_ref()?, number) {
            (DonorV1::At { at }, _) if edit.from == edit.to && *at < edit.from => DonorV1::At {
                at: self.offset(edit.from) - (edit.from - at),
            },
            (DonorV1::At { at }, number) => DonorV1::At {
                at: self.offset(number.map_or(*at, |unit| unit.min(*at))),
            },
            (DonorV1::Pilcrow, Some(unit)) => DonorV1::At {
                at: self.offset(unit),
            },
            (DonorV1::Pilcrow, None) => DonorV1::Pilcrow,
        })
    }
}

fn shown(segment: &StorySegment) -> Option<&str> {
    match &segment.content {
        SegmentContent::OtherEmbed { payload, .. } if payload.contains_key(LINK_RUNS) => {
            match payload.get("displayText") {
                Some(Any::String(text)) if !text.is_empty() => Some(text),
                _ => None,
            }
        }
        _ => None,
    }
}
