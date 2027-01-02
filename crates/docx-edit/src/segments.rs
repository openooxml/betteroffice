// Segment/paragraph accessors used only by the wasm helpers read as dead code in
// native builds; the invalidation and paragraph paths below are live on both.
#![cfg_attr(not(feature = "wasm"), allow(dead_code))]

use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use yrs::types::Attrs;
use yrs::types::text::YChange;
use yrs::{Any, Out, ReadTxn, Text, TextRef};

use crate::{KIND_KEY, PARA_ID, is_pilcrow, map_string, out_len};

/// Whether the layout gives an embed its own block.
pub(crate) fn is_block_embed(kind: &str) -> bool {
    matches!(kind, "table" | "blockSdt" | "pageBreak" | "columnBreak")
}

/// One paragraph's resolved geometry inside a story.
#[derive(Clone)]
pub(crate) struct ParaEntry {
    pub para_id: Box<str>,
    /// Story index of the paragraph's first unit (after the previous pilcrow).
    pub start: u32,
    /// Story index of the paragraph's own pilcrow embed.
    pub pilcrow: u32,
    /// First content unit after the paragraph's leading block embeds.
    pub node_start: u32,
    /// Item id of the pilcrow embed.
    pub pilcrow_id: Option<yrs::ID>,
}

#[derive(Clone)]
pub(crate) enum SegKind {
    Text(Arc<str>),
    Pilcrow,
    Embed,
}

#[derive(Clone)]
pub(crate) struct Seg {
    pub start: u32,
    pub kind: SegKind,
}

type IndexedUnit = Vec<(Out, Option<Box<Attrs>>)>;

/// Text segments may split anywhere; cold builds follow formatting runs, advanced indexes preserve only per-unit kind and text.
#[derive(Clone)]
pub(crate) struct SegmentIndex {
    len: u32,
    segs: Vec<Seg>,
    units: Option<Vec<Arc<IndexedUnit>>>,
    formatting_current: bool,
    pub(crate) geometry_stale: bool,
}

#[derive(Clone)]
pub(crate) struct ParagraphIndex {
    paras: Vec<ParaEntry>,
    by_para: HashMap<Box<str>, u32>,
    /// Paragraph ids more than one paragraph of the story carries.
    repeated: HashSet<Box<str>>,
    /// Fenwick tree of changes to paragraph lengths.
    length_changes: Vec<i64>,
}

pub(crate) fn build_indexes<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
) -> (SegmentIndex, ParagraphIndex) {
    let mut len = 0_u32;
    let mut para_start = 0_u32;
    let mut node_start = 0_u32;
    let mut segs = Vec::new();
    let mut units = Vec::new();
    let mut unit = Vec::new();
    let mut paras: Vec<ParaEntry> = Vec::new();
    let mut by_para = HashMap::new();
    let mut repeated = HashSet::new();
    for diff in story.diff(txn, YChange::identity) {
        #[cfg(test)]
        crate::STORY_INDEX_UNITS_BUILT.with(|built| built.set(built.get() + 1));
        let length = out_len(&diff.insert);
        if length == 0 {
            continue;
        }
        let kind = match &diff.insert {
            Out::Any(Any::String(text)) => SegKind::Text(Arc::clone(text)),
            Out::YMap(map) if is_pilcrow(map, txn) => {
                let para_id: Box<str> = map_string(map, txn, PARA_ID)
                    .unwrap_or_default()
                    .into_boxed_str();
                let slot = paras.len() as u32;
                if by_para.contains_key(&para_id) {
                    repeated.insert(para_id.clone());
                } else {
                    by_para.insert(para_id.clone(), slot);
                }
                paras.push(ParaEntry {
                    para_id,
                    start: para_start,
                    pilcrow: len,
                    node_start,
                    pilcrow_id: match <yrs::MapRef as AsRef<yrs::branch::Branch>>::as_ref(map).id()
                    {
                        yrs::BranchID::Nested(id) => Some(id),
                        yrs::BranchID::Root(_) => None,
                    },
                });
                para_start = len + 1;
                node_start = len + 1;
                SegKind::Pilcrow
            }
            insert => {
                let kind = match insert {
                    Out::YMap(map) => map_string(map, txn, KIND_KEY).unwrap_or_default(),
                    _ => String::new(),
                };
                let block = is_block_embed(&kind);
                if len == node_start && block {
                    node_start = len + 1;
                }
                SegKind::Embed
            }
        };
        let closes = matches!(kind, SegKind::Pilcrow);
        unit.push((diff.insert, diff.attributes));
        if closes {
            units.push(Arc::new(std::mem::take(&mut unit)));
        }
        segs.push(Seg { start: len, kind });
        len += length;
    }
    if !unit.is_empty() {
        units.push(Arc::new(unit));
    }
    (
        SegmentIndex {
            len,
            segs,
            units: Some(units),
            formatting_current: true,
            geometry_stale: false,
        },
        ParagraphIndex {
            length_changes: vec![0; paras.len() + 1],
            paras,
            by_para,
            repeated,
        },
    )
}

impl ParagraphIndex {
    fn shift_before(&self, mut slot: usize) -> i64 {
        let mut shift = 0;
        while slot != 0 {
            shift += self.length_changes[slot];
            slot &= slot - 1;
        }
        shift
    }

    fn paragraph(&self, slot: usize) -> Option<ParaEntry> {
        let original = self.paras.get(slot)?;
        let shift = self.shift_before(slot);
        Some(ParaEntry {
            para_id: original.para_id.clone(),
            start: (i64::from(original.start) + shift) as u32,
            pilcrow: (i64::from(original.pilcrow) + self.shift_before(slot + 1)) as u32,
            node_start: (i64::from(original.node_start) + shift) as u32,
            pilcrow_id: original.pilcrow_id,
        })
    }

    fn slot_at(&self, index: u32) -> usize {
        let mut slot = 0;
        let mut shift = 0;
        let mut step = self.paras.len().next_power_of_two();
        while step != 0 {
            let next = slot + step;
            if let Some(para) = self.paras.get(next - 1) {
                let next_shift = shift + self.length_changes[next];
                if i64::from(para.pilcrow) + next_shift < i64::from(index) {
                    slot = next;
                    shift = next_shift;
                }
            }
            step /= 2;
        }
        slot
    }

    pub(crate) fn unit_at(&self, index: u32) -> (usize, u32) {
        let slot = self.slot_at(index);
        let start = slot
            .checked_sub(1)
            .map_or(0, |previous| self.pilcrow_at(previous).unwrap() + 1);
        (slot, start)
    }

    pub(crate) fn para_at_clamped(&self, index: u32) -> Option<ParaEntry> {
        self.paragraph(self.slot_at(index).min(self.paras.len().saturating_sub(1)))
    }

    pub(crate) fn unit_range(&self, start: u32, end: u32) -> (usize, usize) {
        let first = self.slot_at(start);
        let last = self.slot_at(end);
        (first, last.min(self.paras.len().saturating_sub(1)))
    }

    pub(crate) fn unit_start(&self, unit: usize) -> Option<u32> {
        Some((i64::from(self.paras.get(unit)?.start) + self.shift_before(unit)) as u32)
    }

    /// `(start, pilcrow)` span of `para_id`, matching the first paragraph with that id.
    pub(crate) fn para_span(&self, para_id: &str) -> Option<(u32, u32)> {
        let slot = self.para_slot(para_id)? as usize;
        Some((self.unit_start(slot)?, self.pilcrow_at(slot)?))
    }

    /// Story index of the first content unit of the first paragraph with
    /// `para_id`, after the block embeds that lead it, where its lowered text
    /// starts.
    pub(crate) fn para_content_start(&self, para_id: &str) -> Option<u32> {
        let slot = self.para_slot(para_id)? as usize;
        Some((i64::from(self.paras.get(slot)?.node_start) + self.shift_before(slot)) as u32)
    }

    /// Index of the first paragraph with `para_id`.
    pub(crate) fn para_slot(&self, para_id: &str) -> Option<u32> {
        self.by_para.get(para_id).copied()
    }

    /// Whether some paragraph id is carried by more than one paragraph.
    pub(crate) fn has_repeated(&self) -> bool {
        !self.repeated.is_empty()
    }

    pub(crate) fn para_count(&self) -> usize {
        self.paras.len()
    }

    pub(crate) fn pilcrow_at(&self, slot: usize) -> Option<u32> {
        Some((i64::from(self.paras.get(slot)?.pilcrow) + self.shift_before(slot + 1)) as u32)
    }

    /// Item id of the pilcrow at story index `index`, if a pilcrow sits there.
    pub(crate) fn pilcrow_id_at(&self, index: u32) -> Option<yrs::ID> {
        self.para_at(index)
            .filter(|para| para.pilcrow == index)
            .and_then(|para| para.pilcrow_id)
    }

    /// How many paragraphs carry `para_id`: 0, 1, or 2 for two or more.
    pub(crate) fn para_id_count(&self, para_id: &str) -> u32 {
        if self.repeated.contains(para_id) {
            2
        } else {
            u32::from(self.by_para.contains_key(para_id))
        }
    }

    /// First paragraph whose pilcrow sits at or after `index` — the paragraph `index`
    /// resolves into.
    pub(crate) fn para_at(&self, index: u32) -> Option<ParaEntry> {
        self.paragraph(self.slot_at(index))
    }

    pub(crate) fn shift_for_text_insert(&mut self, index: u32, units: u32) -> bool {
        self.shift_for_text_replace(index, index, units)
    }

    /// Shifts paragraph positions after deleting content within one paragraph.
    pub(crate) fn shift_for_text_delete(&mut self, start: u32, end: u32) -> bool {
        if start >= end {
            return false;
        }
        self.shift_for_text_replace(start, end, 0)
    }

    pub(crate) fn shift_for_text_replace(&mut self, start: u32, end: u32, inserted: u32) -> bool {
        let slot = self.slot_at(start);
        let Some(para) = self.paragraph(slot) else {
            return false;
        };
        if start < para.node_start || start > end || end > para.pilcrow {
            return false;
        }
        let delta = i64::from(inserted) - i64::from(end - start);
        let mut at = slot + 1;
        while at < self.length_changes.len() {
            self.length_changes[at] += delta;
            at += at.isolate_lowest_one();
        }
        true
    }
}

impl SegmentIndex {
    pub(crate) fn formatted_segment_units(&self) -> Option<&[Arc<IndexedUnit>]> {
        self.formatting_current.then_some(())?;
        self.segment_units()
    }

    pub(crate) fn segment_units(&self) -> Option<&[Arc<IndexedUnit>]> {
        self.units.as_deref()
    }

    pub(crate) fn splice_unit_text(
        &mut self,
        start: u32,
        end: u32,
        text: &str,
        attrs: Option<&Attrs>,
    ) -> bool {
        let slot = self.segs.partition_point(|seg| seg.start < start);
        let paragraph = self.segs[..slot]
            .iter()
            .filter(|seg| matches!(seg.kind, SegKind::Pilcrow))
            .count();
        let paragraph_start = self.segs[..slot]
            .iter()
            .rev()
            .find(|seg| matches!(seg.kind, SegKind::Pilcrow))
            .map_or(0, |seg| seg.start + 1);
        self.splice_indexed_unit(paragraph, paragraph_start, start, end, text, attrs)
    }

    pub(crate) fn splice_indexed_unit(
        &mut self,
        paragraph: usize,
        paragraph_start: u32,
        start: u32,
        end: u32,
        text: &str,
        attrs: Option<&Attrs>,
    ) -> bool {
        let Some(unit) = self
            .units
            .as_mut()
            .and_then(|units| units.get_mut(paragraph))
        else {
            return false;
        };
        let mut replacement: IndexedUnit = Vec::new();
        let mut offset = paragraph_start;
        let mut inserted = text.is_empty();
        let attrs = attrs.map(|attrs| {
            let mut attrs = attrs.clone();
            attrs.retain(|_, value| *value != Any::Null);
            attrs
        });
        for (value, attributes) in unit.iter() {
            let length = out_len(value);
            let next = offset + length;
            let mut push_text = |value: &str, attributes: &Option<Box<Attrs>>| {
                if value.is_empty() {
                    return;
                }
                if let Some((Out::Any(Any::String(previous)), previous_attrs)) =
                    replacement.last_mut()
                    && previous_attrs.as_deref() == attributes.as_deref()
                {
                    *previous = Arc::from(format!("{previous}{value}"));
                } else {
                    replacement.push((Out::Any(Any::String(value.into())), attributes.clone()));
                }
            };
            if let Out::Any(Any::String(value)) = value {
                if offset < start {
                    let cut = utf16_byte_offset(value, (start - offset).min(length))
                        .expect("text boundary");
                    push_text(&value[..cut], attributes);
                }
                if !inserted && start <= next {
                    let inserted_attrs = attrs
                        .as_ref()
                        .map(|attrs| Box::new(attrs.clone()))
                        .or_else(|| attributes.clone())
                        .filter(|attrs| !attrs.is_empty());
                    push_text(text, &inserted_attrs);
                    inserted = true;
                }
                if next > end {
                    let cut = utf16_byte_offset(value, end.saturating_sub(offset))
                        .expect("text boundary");
                    push_text(&value[cut..], attributes);
                }
            } else {
                if !inserted && offset >= start {
                    let inserted_attrs = attrs
                        .as_ref()
                        .map(|attrs| Box::new(attrs.clone()))
                        .or_else(|| attributes.clone())
                        .filter(|attrs| !attrs.is_empty());
                    push_text(text, &inserted_attrs);
                    inserted = true;
                }
                replacement.push((value.clone(), attributes.clone()));
            }
            offset = next;
        }
        #[cfg(test)]
        crate::STORY_INDEX_UNITS_BUILT.with(|built| built.set(built.get() + replacement.len()));
        *unit = Arc::new(replacement);
        true
    }

    pub(crate) fn shift_for_text_insert(&mut self, index: u32, text: &str) -> bool {
        self.shift_for_text_insert_formatted(index, text, None)
    }

    pub(crate) fn shift_for_text_insert_formatted(
        &mut self,
        index: u32,
        text: &str,
        attrs: Option<&Attrs>,
    ) -> bool {
        let units = text.encode_utf16().count() as u32;
        if text.is_empty()
            || index > self.len
            || self.len.checked_add(units).is_none()
            || !self.is_char_boundary(index)
        {
            return false;
        }
        let spliced = self.splice_unit_text(index, index, text, attrs);
        self.formatting_current &= spliced && attrs.is_some();
        let slot = self.segs.partition_point(|seg| seg.start < index);
        let text_slot = slot
            .checked_sub(1)
            .filter(|&slot| matches!(self.segs[slot].kind, SegKind::Text(_)))
            .or_else(|| {
                self.segs.get(slot).and_then(|seg| {
                    (seg.start == index && matches!(seg.kind, SegKind::Text(_))).then_some(slot)
                })
            });
        let shifted_from = if let Some(slot) = text_slot {
            let seg = &mut self.segs[slot];
            let SegKind::Text(existing) = &seg.kind else {
                return false;
            };
            let Some(offset) = utf16_byte_offset(existing, index - seg.start) else {
                return false;
            };
            let mut replacement = existing.to_string();
            replacement.insert_str(offset, text);
            seg.kind = SegKind::Text(replacement.into());
            slot + 1
        } else {
            self.segs.insert(
                slot,
                Seg {
                    start: index,
                    kind: SegKind::Text(text.into()),
                },
            );
            slot + 1
        };
        for seg in &mut self.segs[shifted_from..] {
            seg.start += units;
        }
        self.len += units;
        true
    }

    pub(crate) fn shift_for_text_delete(&mut self, start: u32, end: u32) -> bool {
        if !self.is_text_range(start, end) {
            return false;
        }
        let first = self.segs.partition_point(|seg| seg.start <= start) - 1;
        let last = self.segs.partition_point(|seg| seg.start < end);
        let mut cuts = Vec::with_capacity(last - first);
        for slot in first..last {
            let seg = &self.segs[slot];
            let SegKind::Text(text) = &seg.kind else {
                return false;
            };
            let seg_end = self.segs.get(slot + 1).map_or(self.len, |seg| seg.start);
            let Some(from) = utf16_byte_offset(text, start.max(seg.start) - seg.start) else {
                return false;
            };
            let Some(to) = utf16_byte_offset(text, end.min(seg_end) - seg.start) else {
                return false;
            };
            cuts.push((slot, from, to));
        }
        if !self.splice_unit_text(start, end, "", None) {
            self.formatting_current = false;
        }
        for (slot, from, to) in cuts {
            let seg = &mut self.segs[slot];
            if let SegKind::Text(text) = &seg.kind {
                let mut replacement = text.to_string();
                replacement.replace_range(from..to, "");
                seg.kind = SegKind::Text(replacement.into());
            }
            seg.start = seg.start.min(start);
        }
        let units = end - start;
        for seg in &mut self.segs[last..] {
            seg.start -= units;
        }
        let mut slot = first;
        for _ in first..last {
            if matches!(&self.segs[slot].kind, SegKind::Text(text) if text.is_empty()) {
                self.segs.remove(slot);
            } else {
                slot += 1;
            }
        }
        self.len -= units;
        true
    }

    /// Whether a nonempty range contains only plain text units and splits no surrogate pair.
    pub(crate) fn is_text_range(&self, start: u32, end: u32) -> bool {
        if start >= end || end > self.len {
            return false;
        }
        let slot = self.segs.partition_point(|seg| seg.start <= start);
        slot > 0
            && self.segs[slot - 1..]
                .iter()
                .take_while(|seg| seg.start < end)
                .all(|seg| matches!(seg.kind, SegKind::Text(_)))
            && self.is_char_boundary(start)
            && self.is_char_boundary(end)
    }

    /// Whether `pos` does not fall between the two units of a surrogate pair.
    pub(crate) fn is_char_boundary(&self, pos: u32) -> bool {
        match self.segment_at(pos) {
            Some(Seg {
                start,
                kind: SegKind::Text(text),
            }) => utf16_byte_offset(text, pos - start).is_some(),
            _ => true,
        }
    }

    /// The segment covering `pos`, if any.
    pub(crate) fn segment_at(&self, pos: u32) -> Option<&Seg> {
        if pos >= self.len {
            return None;
        }
        self.segs
            .get(self.segs.partition_point(|seg| seg.start <= pos) - 1)
    }
}

pub(crate) fn utf16_byte_offset(text: &str, offset: u32) -> Option<usize> {
    let mut units = 0;
    for (byte, ch) in text.char_indices() {
        if units == offset {
            return Some(byte);
        }
        units += ch.len_utf16() as u32;
        if units > offset {
            return None;
        }
    }
    (units == offset).then_some(text.len())
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;
    use crate::{EditCtx, EditingDoc, FormatPolicy, Position, RawOp, SegmentContent, StoryRange};
    use yrs::{Map, Transact};

    #[derive(Debug, PartialEq, Eq)]
    pub(crate) enum Unit {
        Text(u16),
        Pilcrow,
        Embed,
    }

    pub(crate) fn units(index: &SegmentIndex) -> Vec<Unit> {
        let mut result = Vec::new();
        for seg in &index.segs {
            match &seg.kind {
                SegKind::Text(text) => result.extend(text.encode_utf16().map(Unit::Text)),
                SegKind::Pilcrow => result.push(Unit::Pilcrow),
                SegKind::Embed => result.push(Unit::Embed),
            }
        }
        result
    }

    pub(crate) fn assert_segment_invariants(index: &SegmentIndex) {
        let mut end = 0;
        let mut previous = None;
        for seg in &index.segs {
            assert_eq!(seg.start, end);
            assert!(previous.is_none_or(|start| start < seg.start));
            let len = match &seg.kind {
                SegKind::Text(text) => text.encode_utf16().count() as u32,
                _ => 1,
            };
            assert!(len > 0);
            previous = Some(seg.start);
            end += len;
        }
        assert_eq!(end, index.len);
    }

    fn assert_segment_indexes_unchanged(actual: &SegmentIndex, expected: &SegmentIndex) {
        assert_eq!(actual.len, expected.len);
        assert_eq!(actual.segs.len(), expected.segs.len());
        for (actual, expected) in actual.segs.iter().zip(&expected.segs) {
            assert_eq!(actual.start, expected.start);
            match (&actual.kind, &expected.kind) {
                (SegKind::Text(actual), SegKind::Text(expected)) => assert_eq!(actual, expected),
                (SegKind::Pilcrow, SegKind::Pilcrow) | (SegKind::Embed, SegKind::Embed) => {}
                _ => panic!("segment kind changed"),
            }
        }
    }

    pub(crate) fn next_random(state: &mut u64) -> u32 {
        *state ^= *state << 13;
        *state ^= *state >> 7;
        *state ^= *state << 17;
        *state as u32
    }

    pub(crate) fn random_text(state: &mut u64) -> &'static str {
        let texts = ["x", "é", "😀", "ab", "xé", "é😀x"];
        texts[next_random(state) as usize % texts.len()]
    }

    /// The pre-index paragraph walk, kept as the reference oracle.
    fn reference_para_at(doc: &EditingDoc, story: &str, index: u32) -> Option<(String, u32, u32)> {
        let mut cursor = 0_u32;
        let mut para_start = 0_u32;
        let mut node_start = 0_u32;
        for segment in doc.story_segments(story).unwrap() {
            match segment.content {
                SegmentContent::Text(text) => cursor += text.encode_utf16().count() as u32,
                SegmentContent::Pilcrow(properties) => {
                    if index <= cursor {
                        return Some((
                            properties.para_id,
                            index.saturating_sub(para_start),
                            index.saturating_sub(node_start),
                        ));
                    }
                    cursor += 1;
                    para_start = cursor;
                    node_start = cursor;
                }
                SegmentContent::OtherEmbed { ref kind, .. } => {
                    if cursor == node_start && is_block_embed(kind) {
                        node_start = cursor + 1;
                    }
                    cursor += 1;
                }
            }
        }
        None
    }

    /// The pre-index unit classification (kind only; text widths stay in the caller).
    fn reference_seg_kind(doc: &EditingDoc, story: &str, pos: u32) -> Option<&'static str> {
        let mut cursor = 0_u32;
        for segment in doc.story_segments(story).unwrap() {
            let units = match &segment.content {
                SegmentContent::Text(text) => text.encode_utf16().count() as u32,
                _ => 1,
            };
            if pos >= cursor && pos < cursor + units {
                return Some(match segment.content {
                    SegmentContent::Text(_) => "text",
                    SegmentContent::Pilcrow(_) => "pilcrow",
                    SegmentContent::OtherEmbed { .. } => "embed",
                });
            }
            cursor += units;
        }
        None
    }

    fn assert_index_matches_segments(doc: &EditingDoc, story: &str) {
        let index = doc.segment_index(story).unwrap();
        let paragraphs = doc.paragraph_index(story).unwrap();
        let len = doc.story_len(story).unwrap();
        for pos in 0..len {
            let expected = reference_seg_kind(doc, story, pos);
            let seg = index.segment_at(pos).unwrap();
            let actual = match seg.kind {
                SegKind::Text(_) => "text",
                SegKind::Pilcrow => "pilcrow",
                SegKind::Embed => "embed",
            };
            assert_eq!(expected, Some(actual), "pos {pos}");
        }
        assert!(index.segment_at(len).is_none());
        let para_count = doc.paragraphs(story).unwrap().len() as u32;
        for index_pos in 0..=len {
            let expected = reference_para_at(doc, story, index_pos);
            let actual = paragraphs.para_at(index_pos).map(|para| {
                (
                    para.para_id.to_string(),
                    index_pos.saturating_sub(para.start),
                    index_pos.saturating_sub(para.node_start),
                )
            });
            assert_eq!(expected, actual, "index {index_pos}");
        }
        assert_eq!(paragraphs.paras.len() as u32, para_count);
        for paragraph in doc.paragraphs(story).unwrap() {
            let span = paragraphs.para_span(&paragraph.para_id).unwrap();
            let reference = {
                // The pre-index para-span walk, kept as the reference oracle.
                let mut offset = 0_u32;
                let mut para_start = 0_u32;
                let mut found = (u32::MAX, u32::MAX);
                for segment in doc.story_segments(story).unwrap() {
                    match segment.content {
                        SegmentContent::Text(text) => offset += text.encode_utf16().count() as u32,
                        SegmentContent::Pilcrow(properties) => {
                            if properties.para_id == paragraph.para_id {
                                found = (para_start, offset);
                                break;
                            }
                            offset += 1;
                            para_start = offset;
                        }
                        SegmentContent::OtherEmbed { .. } => offset += 1,
                    }
                }
                found
            };
            assert_eq!(span, reference, "para {}", paragraph.para_id);
        }
    }

    /// `A B [sdt] pilcrow(p1)` | `pilcrow(p2)` (empty paragraph) | `[table] [pageBreak] C pilcrow(p3)`
    fn seeded_doc() -> EditingDoc {
        let doc = EditingDoc::new(7);
        seed_story(&doc);
        doc
    }

    fn seed_story(doc: &EditingDoc) {
        doc.create_story("body", "AB", "Normal", "left").unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                RawOp::InsertEmbed {
                    index: 2,
                    kind: "sdt".into(),
                    payload: vec![("embedId".into(), Any::from("control-1"))],
                    attrs: Default::default(),
                },
                RawOp::InsertEmbed {
                    index: 4,
                    kind: "pilcrow".into(),
                    payload: vec![("paraId".into(), Any::from("p-2"))],
                    attrs: Default::default(),
                },
                RawOp::InsertEmbed {
                    index: 5,
                    kind: "table".into(),
                    payload: vec![("embedId".into(), Any::from("t-1"))],
                    attrs: Default::default(),
                },
                RawOp::InsertEmbed {
                    index: 6,
                    kind: "pageBreak".into(),
                    payload: vec![("embedId".into(), Any::from("p-1"))],
                    attrs: Default::default(),
                },
                RawOp::Insert {
                    index: 7,
                    text: "C".into(),
                    attrs: Default::default(),
                },
                RawOp::InsertEmbed {
                    index: 8,
                    kind: "pilcrow".into(),
                    payload: vec![("paraId".into(), Any::from("p-3"))],
                    attrs: Default::default(),
                },
            ],
            &EditCtx::local(String::new(), String::new()),
        )
        .unwrap();
    }

    pub(crate) fn seed_text_stream(doc: &EditingDoc) {
        seed_story(doc);
        doc.apply_raw_ops(
            "body",
            vec![RawOp::Insert {
                index: 1,
                text: "é😀Bold".into(),
                attrs: yrs::types::Attrs::from([("bold".into(), Any::Bool(true))]),
            }],
            &EditCtx::local("", ""),
        )
        .unwrap();
    }

    fn plain_doc_with_repeated_ids() -> EditingDoc {
        let doc = EditingDoc::new(11);
        doc.create_story("body", "AlphaBravoCharlie", "Normal", "left")
            .unwrap();
        let ctx = EditCtx::local("", "");
        for index in [5, 11] {
            doc.split_paragraph(&ctx, Position::new("body", index), None)
                .unwrap();
        }
        let mut txn = doc.yrs_doc().transact_mut();
        let story = crate::story_ref(&txn, "body").unwrap();
        let (_, second) = crate::next_pilcrow(&story, &txn, 6).unwrap();
        let (_, last) = crate::next_pilcrow(&story, &txn, 12).unwrap();
        let para_id = map_string(&second, &txn, PARA_ID).unwrap();
        last.insert(&mut txn, PARA_ID, para_id);
        drop(txn);
        doc
    }

    fn fresh_paragraph_index(doc: &EditingDoc, story: &str) -> ParagraphIndex {
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, story).unwrap();
        build_indexes(&story, &txn).1
    }

    pub(crate) fn assert_paragraph_indexes_eq(actual: &ParagraphIndex, expected: &ParagraphIndex) {
        assert_eq!(actual.paras.len(), expected.paras.len());
        for slot in 0..actual.paras.len() {
            let actual = actual.paragraph(slot).unwrap();
            let expected = expected.paragraph(slot).unwrap();
            assert_eq!(
                (
                    actual.start,
                    actual.pilcrow,
                    actual.node_start,
                    actual.para_id.as_ref(),
                    actual.pilcrow_id,
                ),
                (
                    expected.start,
                    expected.pilcrow,
                    expected.node_start,
                    expected.para_id.as_ref(),
                    expected.pilcrow_id,
                ),
                "paragraph {slot}"
            );
        }
        assert_eq!(actual.by_para, expected.by_para);
        assert_eq!(actual.repeated, expected.repeated);
    }

    #[test]
    fn segment_index_shifts_preserve_units_and_reject_surrogate_cuts() {
        let original = SegmentIndex {
            len: 12,
            units: None,
            formatting_current: false,
            geometry_stale: false,
            segs: vec![
                Seg {
                    start: 0,
                    kind: SegKind::Text("ab".into()),
                },
                Seg {
                    start: 2,
                    kind: SegKind::Text("é😀z".into()),
                },
                Seg {
                    start: 6,
                    kind: SegKind::Pilcrow,
                },
                Seg {
                    start: 7,
                    kind: SegKind::Embed,
                },
                Seg {
                    start: 8,
                    kind: SegKind::Text("tail".into()),
                },
            ],
        };
        assert_segment_invariants(&original);
        for index in 0..=original.len {
            let mut shifted = original.clone();
            if index == 4 {
                assert!(!shifted.shift_for_text_insert(index, "xé😀"));
                assert_segment_indexes_unchanged(&shifted, &original);
                continue;
            }
            assert!(shifted.shift_for_text_insert(index, "xé😀"));
            let mut expected = units(&original);
            expected.splice(
                index as usize..index as usize,
                "xé😀".encode_utf16().map(Unit::Text),
            );
            assert_eq!(units(&shifted), expected, "insert {index}");
            assert_segment_invariants(&shifted);
        }
        for start in 0..=original.len {
            for end in start..=original.len + 1 {
                let mut shifted = original.clone();
                let eligible = original.is_text_range(start, end);
                assert!(
                    !eligible || (start != 4 && end != 4),
                    "range {start}..{end}"
                );
                assert_eq!(
                    shifted.shift_for_text_delete(start, end),
                    eligible,
                    "delete {start}..{end}"
                );
                if eligible {
                    let mut expected = units(&original);
                    expected.drain(start as usize..end as usize);
                    assert_eq!(units(&shifted), expected, "delete {start}..{end}");
                    assert_segment_invariants(&shifted);
                } else {
                    assert_segment_indexes_unchanged(&shifted, &original);
                }
            }
        }
        assert!(!original.is_char_boundary(4));
        assert!(!original.is_text_range(2, 4) && !original.is_text_range(4, 6));
        assert!(original.is_text_range(2, 6) && original.is_text_range(3, 5));
        for (index, text) in [(0, ""), (original.len + 1, "x")] {
            let mut shifted = original.clone();
            assert!(!shifted.shift_for_text_insert(index, text));
            assert_segment_indexes_unchanged(&shifted, &original);
        }
        let mut empty = SegmentIndex {
            len: 0,
            units: None,
            formatting_current: false,
            geometry_stale: false,
            segs: Vec::new(),
        };
        assert!(empty.shift_for_text_insert(0, "é😀"));
        assert_segment_invariants(&empty);
        assert!(empty.shift_for_text_delete(0, 3));
        assert!(empty.segs.is_empty());
        assert_segment_invariants(&empty);
    }

    fn run_text_stream(advance_cached: bool) {
        for seed in [1, 7, 42, 0x1234_5678] {
            let doc = EditingDoc::new(31);
            seed_text_stream(&doc);
            let mut maintained = (*doc.segment_index("body").unwrap()).clone();
            doc.paragraph_index("body").unwrap();
            let mut random = seed;
            let mut steps = 0;
            let mut shifts = 0;
            let mut cache_shifts = 0;
            for step in 0..200 {
                let before = doc.committed_epoch();
                let len = doc.story_len("body").unwrap();
                let insert = next_random(&mut random) % 3 != 0;
                let start = next_random(&mut random) % (len + u32::from(insert));
                let start = start - u32::from(!maintained.is_char_boundary(start));
                let ctx = EditCtx::local("", "");
                let advanced = if insert {
                    let text = random_text(&mut random);
                    let at = {
                        let txn = doc.yrs_doc().transact();
                        let story = crate::story_ref(&txn, "body").unwrap();
                        crate::ops::past_leading_blocks(&story, &txn, start)
                    };
                    if doc
                        .insert_text(
                            &ctx,
                            Position::new("body", start),
                            text,
                            FormatPolicy::Inherit,
                        )
                        .is_err()
                    {
                        continue;
                    }
                    let exact = doc.story_len("body").unwrap().checked_sub(len)
                        == Some(text.encode_utf16().count() as u32);
                    if advance_cached && exact {
                        doc.advance_indexes_after_text_insert(
                            "body",
                            before,
                            doc.committed_epoch(),
                            start,
                            text,
                        );
                    }
                    exact && maintained.shift_for_text_insert(at, text)
                } else {
                    let end = (start + 1 + next_random(&mut random) % 3).min(len);
                    let end = end + u32::from(!maintained.is_char_boundary(end));
                    let plain = maintained.is_text_range(start, end);
                    let paragraph_safe = maintained
                        .segment_at(end)
                        .is_none_or(|seg| !matches!(seg.kind, SegKind::Embed))
                        || doc
                            .paragraph_index("body")
                            .unwrap()
                            .para_at(start)
                            .is_some_and(|para| start > para.node_start);
                    if doc
                        .delete_range(&ctx, StoryRange::new("body", start, end))
                        .is_err()
                    {
                        continue;
                    }
                    let exact =
                        len.checked_sub(doc.story_len("body").unwrap()) == Some(end - start);
                    if advance_cached && plain && exact && paragraph_safe {
                        doc.advance_indexes_after_text_delete(
                            "body",
                            before,
                            doc.committed_epoch(),
                            start,
                            end,
                        );
                    }
                    plain && exact && maintained.shift_for_text_delete(start, end)
                };
                steps += 1;
                shifts += usize::from(advanced);
                let txn = doc.yrs_doc().transact();
                let story = crate::story_ref(&txn, "body").unwrap();
                let (cold_segments, cold_paragraphs) = build_indexes(&story, &txn);
                drop(txn);
                if !advanced {
                    maintained = cold_segments.clone();
                }
                assert_eq!(
                    units(&maintained),
                    units(&cold_segments),
                    "seed {seed}, step {step}"
                );
                assert_segment_invariants(&maintained);
                assert_segment_invariants(&cold_segments);
                let after = doc.committed_epoch();
                let cached_segments = doc.segment_indexes.lock().unwrap().get("body", after);
                cache_shifts += usize::from(advanced && cached_segments.is_some());
                if let Some(cached) = cached_segments {
                    assert_eq!(
                        units(&cached),
                        units(&cold_segments),
                        "seed {seed}, step {step}"
                    );
                    assert_segment_invariants(&cached);
                }
                if let Some(cached) = doc.paragraph_indexes.lock().unwrap().get("body", after) {
                    assert_paragraph_indexes_eq(&cached, &cold_paragraphs);
                }
                doc.segment_index("body").unwrap();
                doc.paragraph_index("body").unwrap();
            }
            assert!(steps > 150, "seed {seed}: {steps} accepted steps");
            assert!(
                shifts * 5 > steps * 2,
                "seed {seed}: {shifts}/{steps} shifts"
            );
            if advance_cached {
                assert!(
                    cache_shifts * 5 > steps * 2,
                    "seed {seed}: {cache_shifts}/{steps} cache shifts"
                );
            }
        }
    }

    #[test]
    fn segment_index_random_text_stream_matches_cold_builds() {
        run_text_stream(false);
    }

    #[test]
    fn cached_story_indexes_random_text_stream_matches_cold_builds() {
        run_text_stream(true);
    }

    #[test]
    fn paragraph_index_text_insert_matches_full_build_at_every_index() {
        for doc in [seeded_doc(), plain_doc_with_repeated_ids()] {
            let original = fresh_paragraph_index(&doc, "body");
            let state = doc.encode_state_as_update_v1();
            let ctx = EditCtx::local("", "");
            for index in 0..=doc.story_len("body").unwrap() {
                let mut shifted = original.clone();
                let Some(paragraph) = original.para_at(index) else {
                    assert!(!shifted.shift_for_text_insert(index, 2));
                    assert_paragraph_indexes_eq(&shifted, &original);
                    continue;
                };
                let edited = EditingDoc::new(13);
                edited.apply_verbatim_v1(&state).unwrap();
                edited
                    .insert_text(
                        &ctx,
                        Position::new("body", index),
                        "xy",
                        FormatPolicy::Inherit,
                    )
                    .unwrap();
                if shifted.shift_for_text_insert(index, 2) {
                    assert_paragraph_indexes_eq(&shifted, &fresh_paragraph_index(&edited, "body"));
                } else {
                    assert!(index < paragraph.node_start);
                    assert_paragraph_indexes_eq(&shifted, &original);
                }
            }
        }
    }

    /// Short text deletions preserve the full paragraph index geometry.
    #[test]
    fn paragraph_index_text_delete_matches_full_build_at_every_range() {
        for doc in [seeded_doc(), plain_doc_with_repeated_ids()] {
            let original = fresh_paragraph_index(&doc, "body");
            let state = doc.encode_state_as_update_v1();
            let ctx = EditCtx::local("", "");
            let len = doc.story_len("body").unwrap();
            for start in 0..len {
                for end in start + 1..=start.saturating_add(3).min(len) {
                    let mut shifted = original.clone();
                    let edited = EditingDoc::new(17);
                    edited.apply_verbatim_v1(&state).unwrap();
                    edited
                        .delete_range(&ctx, StoryRange::new("body", start, end))
                        .unwrap();
                    let eligible = original
                        .para_at(start)
                        .is_some_and(|para| para.node_start <= start && end <= para.pilcrow);
                    let advanced = shifted.shift_for_text_delete(start, end);
                    assert_eq!(advanced, eligible, "range {start}..{end}");
                    if advanced {
                        assert_paragraph_indexes_eq(
                            &shifted,
                            &fresh_paragraph_index(&edited, "body"),
                        );
                    } else {
                        assert_paragraph_indexes_eq(&shifted, &original);
                    }
                }
            }
            for (start, end) in [(0, 0), (2, 1), (len, len + 1)] {
                let mut shifted = original.clone();
                assert!(!shifted.shift_for_text_delete(start, end));
                assert_paragraph_indexes_eq(&shifted, &original);
            }
        }
    }

    #[test]
    fn cached_plain_insert_merges_untracked_runs() {
        for mark in [None, Some(crate::INS), Some(crate::DEL)] {
            let doc = EditingDoc::new(32);
            doc.create_story("body", "Second paragraph", "Normal", "left")
                .unwrap();
            if let Some(mark) = mark {
                let mut txn = doc.yrs_doc().transact_mut();
                let story = crate::story_ref(&txn, "body").unwrap();
                story.format(
                    &mut txn,
                    0,
                    2,
                    Attrs::from([(Arc::from(mark), Any::from("revision"))]),
                );
            }
            doc.segment_index("body").unwrap();
            doc.paragraph_index("body").unwrap();
            let before = doc.committed_epoch();
            let mut attrs = Attrs::new();
            doc.insert_text_observed(
                &EditCtx::local("", ""),
                Position::new("body", 2),
                "xyz",
                FormatPolicy::Inherit,
                |effective| attrs = effective.clone(),
            )
            .unwrap();
            let after = doc.committed_epoch();
            doc.advance_indexes_after_formatted_text_insert(
                "body",
                before,
                after,
                2,
                "xyz",
                Some(&attrs),
            );
            assert!(
                doc.segment_indexes
                    .lock()
                    .unwrap()
                    .get("body", after)
                    .is_some()
            );
            let cached = doc.story_segment_units_at("body", &[0]).unwrap();
            assert_eq!(cached, doc.story_segment_units("body").unwrap());
            let unit = &cached[0];
            assert_eq!(unit.len(), if mark.is_some() { 3 } else { 2 });
            let plain = &unit[usize::from(mark.is_some())];
            assert_eq!(
                plain.content,
                SegmentContent::Text(
                    if mark.is_some() {
                        "xyzcond paragraph"
                    } else {
                        "Sexyzcond paragraph"
                    }
                    .into()
                )
            );
            assert!(plain.attributes.is_empty());
        }
    }

    fn table_embed(index: u32, cells: &[&str]) -> RawOp {
        let cells: Vec<_> = cells
            .iter()
            .map(|story| serde_json::json!({"tcPr": {"colspan": 1, "rowspan": 1}, "story": story}))
            .collect();
        let rows = serde_json::json!([{"trPr": {"height": 360}, "cells": cells}]).to_string();
        RawOp::InsertEmbed {
            index,
            kind: "table".into(),
            payload: vec![
                ("grid".into(), Any::from_json("[2000,2000]").unwrap()),
                ("rows".into(), Any::from_json(&rows).unwrap()),
            ],
            attrs: Default::default(),
        }
    }

    fn pilcrow(index: u32, para_id: &str) -> RawOp {
        RawOp::InsertEmbed {
            index,
            kind: "pilcrow".into(),
            payload: vec![("paraId".into(), Any::from(para_id))],
            attrs: Default::default(),
        }
    }

    fn text(index: u32, text: &str) -> RawOp {
        RawOp::Insert {
            index,
            text: text.into(),
            attrs: Default::default(),
        }
    }

    const TABLE_STORIES: [&str; 6] = [
        "body",
        "body:t0:r0c0",
        "body:t0:r0c1",
        "body:t1:r0c0",
        "body:t1:r0c1",
        "body:t1:r0c0:t0:r0c0",
    ];

    /// `Before [t0] Between [t1] After` in the body, with a table nested in t1's first cell.
    fn table_doc() -> EditingDoc {
        let doc = EditingDoc::new(73);
        let ctx = EditCtx::local("", "");
        for (story, text) in [
            ("body:t0:r0c0", "Alpha"),
            ("body:t0:r0c1", "Beta"),
            ("body:t1:r0c0", "Gamma"),
            ("body:t1:r0c1", "Delta"),
            ("body:t1:r0c0:t0:r0c0", "Nested"),
        ] {
            doc.create_story(story, text, "Normal", "left").unwrap();
        }
        doc.apply_raw_ops(
            "body:t1:r0c0",
            vec![
                table_embed(6, &["body:t1:r0c0:t0:r0c0"]),
                pilcrow(7, "p-nested"),
            ],
            &ctx,
        )
        .unwrap();
        doc.create_story("body", "Before", "Normal", "left")
            .unwrap();
        doc.apply_raw_ops(
            "body",
            vec![
                table_embed(7, &["body:t0:r0c0", "body:t0:r0c1"]),
                text(8, "Between"),
                pilcrow(15, "p-between"),
                table_embed(16, &["body:t1:r0c0", "body:t1:r0c1"]),
                text(17, "After"),
                pilcrow(22, "p-after"),
            ],
            &ctx,
        )
        .unwrap();
        doc
    }

    /// Reads every table story's indexes, counting the units rebuilt to serve them, and checks
    /// each against a from-scratch build.
    fn read_table_indexes(doc: &EditingDoc) -> usize {
        crate::STORY_INDEX_UNITS_BUILT.with(|built| built.set(0));
        let read: Vec<_> = TABLE_STORIES
            .iter()
            .map(|story| {
                (
                    doc.paragraph_index(story).unwrap(),
                    doc.segment_index(story).unwrap(),
                )
            })
            .collect();
        let rebuilt = crate::STORY_INDEX_UNITS_BUILT.with(|built| built.get());
        for (story, (paragraphs, segments)) in TABLE_STORIES.iter().zip(read) {
            assert_paragraph_indexes_eq(&paragraphs, &fresh_paragraph_index(doc, story));
            let txn = doc.yrs_doc().transact();
            let text = crate::story_ref(&txn, story).unwrap();
            assert_eq!(
                units(&segments),
                units(&build_indexes(&text, &txn).0),
                "{story}"
            );
        }
        rebuilt
    }

    #[test]
    fn text_edits_in_one_story_keep_the_other_stories_indexes() {
        let doc = table_doc();
        read_table_indexes(&doc);
        let ctx = EditCtx::local("", "");
        let mut rebuilt = Vec::new();
        for (story, at, insert) in [
            ("body:t0:r0c0", 2, true),
            ("body:t1:r0c0:t0:r0c0", 0, true),
            ("body:t0:r0c1", 1, false),
            ("body:t1:r0c1", 5, true),
            ("body", 9, true),
            ("body:t0:r0c0", 3, false),
            ("body", 20, false),
            ("body:t1:r0c0", 1, true),
        ] {
            let before = doc.committed_epoch();
            if insert {
                doc.insert_text(&ctx, Position::new(story, at), "xy", FormatPolicy::Inherit)
                    .unwrap();
                doc.advance_indexes_after_text_insert(
                    story,
                    before,
                    doc.committed_epoch(),
                    at,
                    "xy",
                );
            } else {
                doc.delete_range(&ctx, StoryRange::new(story, at, at + 1))
                    .unwrap();
                doc.advance_indexes_after_text_delete(
                    story,
                    before,
                    doc.committed_epoch(),
                    at,
                    at + 1,
                );
            }
            rebuilt.push((story, read_table_indexes(&doc)));
        }
        assert!(rebuilt.iter().all(|(_, units)| *units == 0), "{rebuilt:?}");
    }

    #[test]
    fn a_commit_into_two_stories_drops_the_other_stories_indexes() {
        use yrs::Text;
        let doc = table_doc();
        read_table_indexes(&doc);
        let before = doc.committed_epoch();
        {
            let mut txn = doc.yrs_doc().transact_mut();
            for story in ["body", "body:t0:r0c0"] {
                crate::story_ref(&txn, story)
                    .unwrap()
                    .insert(&mut txn, 0, "x");
            }
        }
        let after = doc.committed_epoch();
        assert_eq!(after, before + 1);
        doc.advance_indexes_after_text_insert("body:t0:r0c0", before, after, 0, "x");
        assert!(
            doc.paragraph_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_none()
        );
        assert!(
            doc.segment_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_none()
        );
        assert!(read_table_indexes(&doc) > 0);
        let before = doc.committed_epoch();
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body:t0:r0c1", 0),
            "y",
            FormatPolicy::Inherit,
        )
        .unwrap();
        doc.advance_indexes_after_text_insert(
            "body:t0:r0c1",
            before,
            doc.committed_epoch(),
            0,
            "y",
        );
        assert_eq!(read_table_indexes(&doc), 0);
    }

    #[test]
    fn story_indexes_advance_after_text_insert() {
        let doc = seeded_doc();
        let original = doc.paragraph_index("body").unwrap();
        let original_segments = doc.segment_index("body").unwrap();
        let expected_segments = units(&original_segments);
        let expected_original = fresh_paragraph_index(&doc, "body");
        let ctx = EditCtx::local("", "");
        let before = doc.committed_epoch();
        doc.insert_text(&ctx, Position::new("body", 1), "xy", FormatPolicy::Inherit)
            .unwrap();
        let after = doc.committed_epoch();
        assert_eq!(after, before + 1);
        doc.advance_indexes_after_text_insert("body", before, after, 1, "xy");
        let shifted = doc
            .paragraph_indexes
            .lock()
            .unwrap()
            .get("body", after)
            .unwrap();
        let cached = doc.paragraph_index("body").unwrap();
        assert!(Arc::ptr_eq(&shifted, &cached));
        assert_paragraph_indexes_eq(&cached, &fresh_paragraph_index(&doc, "body"));
        assert_paragraph_indexes_eq(&original, &expected_original);
        let shifted_segments = doc
            .segment_indexes
            .lock()
            .unwrap()
            .get("body", after)
            .unwrap();
        assert!(Arc::ptr_eq(
            &shifted_segments,
            &doc.segment_index("body").unwrap()
        ));
        assert_eq!(units(&original_segments), expected_segments);
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        assert_eq!(
            units(&shifted_segments),
            units(&build_indexes(&story, &txn).0)
        );
        assert_segment_invariants(&shifted_segments);
        drop(txn);
        assert_index_matches_segments(&doc, "body");
    }

    #[test]
    fn story_indexes_advance_after_text_delete() {
        let doc = seeded_doc();
        let original = doc.paragraph_index("body").unwrap();
        let original_segments = doc.segment_index("body").unwrap();
        let expected_segments = units(&original_segments);
        let expected_original = fresh_paragraph_index(&doc, "body");
        let ctx = EditCtx::local("", "");
        let before = doc.committed_epoch();
        doc.delete_range(&ctx, StoryRange::new("body", 1, 2))
            .unwrap();
        let after = doc.committed_epoch();
        assert_eq!(after, before + 1);
        doc.advance_indexes_after_text_delete("body", before, after, 1, 2);
        let shifted = doc
            .paragraph_indexes
            .lock()
            .unwrap()
            .get("body", after)
            .unwrap();
        let cached = doc.paragraph_index("body").unwrap();
        assert!(Arc::ptr_eq(&shifted, &cached));
        assert_paragraph_indexes_eq(&cached, &fresh_paragraph_index(&doc, "body"));
        assert_paragraph_indexes_eq(&original, &expected_original);
        let shifted_segments = doc
            .segment_indexes
            .lock()
            .unwrap()
            .get("body", after)
            .unwrap();
        assert!(Arc::ptr_eq(
            &shifted_segments,
            &doc.segment_index("body").unwrap()
        ));
        assert_eq!(units(&original_segments), expected_segments);
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        assert_eq!(
            units(&shifted_segments),
            units(&build_indexes(&story, &txn).0)
        );
        assert_segment_invariants(&shifted_segments);
        drop(txn);
        assert_index_matches_segments(&doc, "body");
    }

    #[test]
    fn story_indexes_advance_independently_when_one_cache_is_missing() {
        for insert in [false, true] {
            for missing_segments in [false, true] {
                let doc = seeded_doc();
                doc.paragraph_index("body").unwrap();
                let before = doc.committed_epoch();
                if missing_segments {
                    doc.segment_indexes.lock().unwrap().take("body", before);
                } else {
                    doc.paragraph_indexes.lock().unwrap().take("body", before);
                }
                let ctx = EditCtx::local("", "");
                if insert {
                    doc.insert_text(&ctx, Position::new("body", 1), "xy", FormatPolicy::Inherit)
                        .unwrap();
                    doc.advance_indexes_after_text_insert(
                        "body",
                        before,
                        doc.committed_epoch(),
                        1,
                        "xy",
                    );
                } else {
                    doc.delete_range(&ctx, StoryRange::new("body", 1, 2))
                        .unwrap();
                    doc.advance_indexes_after_text_delete(
                        "body",
                        before,
                        doc.committed_epoch(),
                        1,
                        2,
                    );
                }
                let after = doc.committed_epoch();
                let segments = doc.segment_indexes.lock().unwrap().get("body", after);
                let paragraphs = doc.paragraph_indexes.lock().unwrap().get("body", after);
                assert_eq!(segments.is_some(), !missing_segments);
                assert_eq!(paragraphs.is_some(), missing_segments);
                let txn = doc.yrs_doc().transact();
                let story = crate::story_ref(&txn, "body").unwrap();
                let (cold_segments, cold_paragraphs) = build_indexes(&story, &txn);
                if let Some(segments) = segments {
                    assert_eq!(units(&segments), units(&cold_segments));
                    assert_segment_invariants(&segments);
                }
                if let Some(paragraphs) = paragraphs {
                    assert_paragraph_indexes_eq(&paragraphs, &cold_paragraphs);
                }
            }
        }
    }

    #[test]
    fn indexes_advance_past_leading_blocks_for_text_inserted_inside_them() {
        let doc = seeded_doc();
        doc.paragraph_index("body").unwrap();
        let before = doc.committed_epoch();
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 5),
            "xy",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let after = doc.committed_epoch();
        doc.advance_indexes_after_text_insert("body", before, after, 5, "xy");
        let paragraphs = doc
            .paragraph_indexes
            .lock()
            .unwrap()
            .get("body", after)
            .unwrap();
        let segments = doc
            .segment_indexes
            .lock()
            .unwrap()
            .get("body", after)
            .unwrap();
        let txn = doc.yrs_doc().transact();
        let story = crate::story_ref(&txn, "body").unwrap();
        let (cold_segments, cold_paragraphs) = build_indexes(&story, &txn);
        assert_eq!(units(&segments), units(&cold_segments));
        assert_segment_invariants(&segments);
        assert_paragraph_indexes_eq(&paragraphs, &cold_paragraphs);
    }

    #[test]
    fn story_indexes_rebuild_when_text_insert_spans_two_epochs() {
        let doc = seeded_doc();
        doc.paragraph_index("body").unwrap();
        let ctx = EditCtx::local("", "");
        let before = doc.committed_epoch();
        for index in [1, 2] {
            doc.insert_text(
                &ctx,
                Position::new("body", index),
                "xy",
                FormatPolicy::Inherit,
            )
            .unwrap();
        }
        let after = doc.committed_epoch();
        assert_eq!(after, before + 2);
        doc.advance_indexes_after_text_insert("body", before, after, 1, "xy");
        assert!(
            doc.paragraph_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_none()
        );
        assert!(
            doc.segment_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_none()
        );
        assert_paragraph_indexes_eq(
            &doc.paragraph_index("body").unwrap(),
            &fresh_paragraph_index(&doc, "body"),
        );
        assert_index_matches_segments(&doc, "body");
    }

    /// Two commits cannot advance an index built before either deletion.
    #[test]
    fn story_indexes_rebuild_when_text_delete_spans_two_epochs() {
        let doc = seeded_doc();
        doc.paragraph_index("body").unwrap();
        let ctx = EditCtx::local("", "");
        let before = doc.committed_epoch();
        for _ in 0..2 {
            doc.delete_range(&ctx, StoryRange::new("body", 0, 1))
                .unwrap();
        }
        let after = doc.committed_epoch();
        assert_eq!(after, before + 2);
        doc.advance_indexes_after_text_delete("body", before, after, 0, 1);
        assert!(
            doc.paragraph_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_none()
        );
        assert!(
            doc.segment_indexes
                .lock()
                .unwrap()
                .get("body", after)
                .is_none()
        );
        assert_paragraph_indexes_eq(
            &doc.paragraph_index("body").unwrap(),
            &fresh_paragraph_index(&doc, "body"),
        );
        assert_index_matches_segments(&doc, "body");
    }

    /// Plain text ranges exclude embeds, pilcrows and invalid bounds.
    #[test]
    fn segment_index_plain_text_ranges_match_segment_kinds() {
        let doc = seeded_doc();
        let segments = doc.segment_index("body").unwrap();
        let len = doc.story_len("body").unwrap();
        for start in 0..=len {
            for end in start..=len + 1 {
                let expected = start < end
                    && (start..end)
                        .all(|pos| reference_seg_kind(&doc, "body", pos) == Some("text"));
                assert_eq!(
                    segments.is_text_range(start, end),
                    expected,
                    "range {start}..{end}"
                );
            }
        }
        assert!(!segments.is_text_range(2, 1));
    }

    #[test]
    fn segment_index_matches_segment_walks() {
        let doc = seeded_doc();
        assert_index_matches_segments(&doc, "body");
    }

    #[test]
    fn segment_index_counts_the_paragraphs_carrying_an_id() {
        use yrs::{Doc, MapPrelim};
        // Built on a bare story: the editing paths repair a copied id before it is committed.
        let doc = Doc::new();
        let story = doc.get_or_insert_text("story");
        {
            let mut txn = doc.transact_mut();
            for (index, para_id) in ["p-1", "p-2", "p-2"].into_iter().enumerate() {
                let entries = [
                    (KIND_KEY.to_owned(), Any::from("pilcrow")),
                    (PARA_ID.to_owned(), Any::from(para_id)),
                ];
                story.insert_embed(&mut txn, index as u32, MapPrelim::from_iter(entries));
            }
        }
        let (_, index) = build_indexes(&story, &doc.transact());
        assert_eq!(index.para_id_count("p-1"), 1);
        assert_eq!(index.para_id_count("p-2"), 2);
        assert_eq!(index.para_id_count("absent"), 0);
        assert_eq!(index.para_span("p-2"), Some((1, 1)));
    }

    #[test]
    fn segment_index_rebuilds_after_local_and_remote_changes() {
        let doc = seeded_doc();
        let ctx = EditCtx::local(String::new(), String::new());
        let remote = EditingDoc::new(9);
        remote
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        doc.insert_text(&ctx, Position::new("body", 0), "Z", FormatPolicy::Plain)
            .unwrap();
        assert_index_matches_segments(&doc, "body");
        remote
            .apply_update_v1(
                &doc.encode_diff_v1(&remote.encode_state_vector_v1())
                    .unwrap(),
            )
            .unwrap();
        assert_index_matches_segments(&remote, "body");
        doc.delete_range(&ctx, crate::StoryRange::new("body", 0, 4))
            .unwrap();
        assert_index_matches_segments(&doc, "body");
    }
}
