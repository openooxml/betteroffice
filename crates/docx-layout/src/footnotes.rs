use std::collections::{BTreeMap, HashMap};

use serde::{Deserialize, Serialize};

use crate::LayoutError;
use crate::regions::{DocumentRegions, NoteProperties, advances_region_section, format_number};
use crate::types::{
    BlockExtent, BlockId, Fragment, Layout, LayoutBlock, NoteAreaContract, NoteLayoutItemContract,
    Page, PageFloatBand, ParagraphBlock, Run, RunFormatting, TextRun,
};

pub const FOOTNOTE_SEPARATOR_HEIGHT: f64 = 12.0;
pub const FOOTNOTE_COLUMN_GAP_PX: f64 = 24.0;
pub const MAX_FOOTNOTE_LAYOUT_PASSES: usize = 6;
/// Page layouts the settling fallback may spend; a long document gets fewer passes.
pub const FOOTNOTE_SETTLE_PAGE_BUDGET: usize = 8000;
pub const MAX_FOOTNOTE_SETTLE_PASSES: usize = 48;
const FOOTNOTE_FONT_SIZE_PT: f64 = 8.0;

#[derive(Clone, Debug, PartialEq)]
pub struct OrderedMap<K, V> {
    entries: Vec<(K, V)>,
}

impl<K: PartialEq, V> OrderedMap<K, V> {
    pub fn new() -> Self {
        Self {
            entries: Vec::new(),
        }
    }

    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    pub fn get(&self, key: &K) -> Option<&V> {
        self.entries
            .iter()
            .find(|(candidate, _)| candidate == key)
            .map(|(_, value)| value)
    }

    pub fn get_mut(&mut self, key: &K) -> Option<&mut V> {
        self.entries
            .iter_mut()
            .find(|(candidate, _)| candidate == key)
            .map(|(_, value)| value)
    }

    pub fn set(&mut self, key: K, value: V) {
        if let Some(current) = self.get_mut(&key) {
            *current = value;
        } else {
            self.entries.push((key, value));
        }
    }

    pub fn iter(&self) -> std::slice::Iter<'_, (K, V)> {
        self.entries.iter()
    }
}

impl<K: PartialEq, V> Default for OrderedMap<K, V> {
    fn default() -> Self {
        Self::new()
    }
}

impl<K: PartialEq, V> FromIterator<(K, V)> for OrderedMap<K, V> {
    fn from_iter<I: IntoIterator<Item = (K, V)>>(iter: I) -> Self {
        let mut map = Self::new();
        for (key, value) in iter {
            map.set(key, value);
        }
        map
    }
}

#[derive(Clone, Copy, Debug, Default, Eq, Hash, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum NoteKind {
    #[default]
    Footnote,
    Endnote,
}

impl NoteKind {
    pub(crate) fn as_str(self) -> &'static str {
        match self {
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteSeparatorHeights {
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub footnote: BTreeMap<usize, f64>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub endnote: BTreeMap<usize, f64>,
    /// Width overrides keyed by caller section and `f64::to_bits`.
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub footnote_widths: BTreeMap<usize, BTreeMap<u64, f64>>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub endnote_widths: BTreeMap<usize, BTreeMap<u64, f64>>,
}

impl NoteSeparatorHeights {
    pub fn get(&self, kind: NoteKind, section_index: usize) -> Option<f64> {
        match kind {
            NoteKind::Footnote => self.footnote.get(&section_index).copied(),
            NoteKind::Endnote => self.endnote.get(&section_index).copied(),
        }
    }

    pub fn height(&self, kind: NoteKind, section_index: usize) -> f64 {
        self.get(kind, section_index)
            .unwrap_or(FOOTNOTE_SEPARATOR_HEIGHT)
    }

    pub fn insert_for_width(
        &mut self,
        kind: NoteKind,
        section_index: usize,
        width: f64,
        height: f64,
    ) {
        match kind {
            NoteKind::Footnote => &mut self.footnote_widths,
            NoteKind::Endnote => &mut self.endnote_widths,
        }
        .entry(section_index)
        .or_default()
        .insert(width.to_bits(), height);
    }

    pub fn get_for_page(&self, kind: NoteKind, page: &Page) -> Option<f64> {
        let margins = page.body_margins.as_ref().unwrap_or(&page.margins);
        let width = (page.size.w - margins.left - margins.right).max(1.0);
        match kind {
            NoteKind::Footnote => &self.footnote_widths,
            NoteKind::Endnote => &self.endnote_widths,
        }
        .get(&page.region_section_index)
        .and_then(|widths| widths.get(&width.to_bits()))
        .copied()
        .or_else(|| self.get(kind, page.region_section_index))
    }

    pub fn height_for_page(&self, kind: NoteKind, page: &Page) -> f64 {
        self.get_for_page(kind, page)
            .unwrap_or(FOOTNOTE_SEPARATOR_HEIGHT)
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteAnchor {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub doc_start: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub doc_end: Option<f64>,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteContent {
    #[serde(deserialize_with = "crate::whole_number::note_id")]
    pub id: i64,
    #[serde(default)]
    pub note_kind: NoteKind,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub display_number: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub display_label: Option<String>,
    #[serde(default)]
    pub blocks: Vec<LayoutBlock>,
    #[serde(default)]
    pub measures: Vec<BlockExtent>,
    pub height: f64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub anchor: Option<NoteAnchor>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub custom_mark_follows: Option<bool>,
}

impl NoteContent {
    pub fn map_id(&self) -> i64 {
        note_reference_map_id(self.id, self.note_kind)
    }
}

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteLayoutInput {
    #[serde(default)]
    pub contents: Vec<NoteContent>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct NoteRefLocation {
    pub note_id: i64,
    pub note_kind: NoteKind,
    pub pm_pos: f64,
    pub table_block_id: Option<BlockId>,
    pub row_index: Option<usize>,
}

impl NoteRefLocation {
    pub fn map_id(&self) -> i64 {
        note_reference_map_id(self.note_id, self.note_kind)
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct NotePresentation {
    pub display_number: i64,
    pub display_label: String,
    pub anchor: NoteAnchor,
}

pub struct StabilizedNoteLayout {
    pub layout: Layout,
    pub page_note_map: OrderedMap<u32, Vec<i64>>,
    pub reserved_heights: OrderedMap<u32, f64>,
    pub converged: bool,
}

pub fn note_reference_map_id(note_id: i64, kind: NoteKind) -> i64 {
    match kind {
        NoteKind::Footnote => note_id,
        NoteKind::Endnote => -note_id.abs() - 1,
    }
}

type TableRow<'a> = (&'a BlockId, usize);

fn any_note_ref(
    block: &LayoutBlock,
    table: Option<TableRow<'_>>,
    visit: &mut impl FnMut(i64, NoteKind, &TextRun, Option<TableRow<'_>>) -> bool,
) -> bool {
    let mut paragraph_has_match = |paragraph: &ParagraphBlock| {
        paragraph.runs.iter().any(|run| {
            let Run::Text(text) = run else {
                return false;
            };
            referenced_note(text).is_some_and(|(id, kind)| visit(id, kind, text, table))
        })
    };
    match block {
        LayoutBlock::Paragraph(paragraph) => paragraph_has_match(paragraph),
        LayoutBlock::Table(inner) => inner.rows.iter().enumerate().any(|(index, row)| {
            let context = table.or(Some((&inner.id, index)));
            row.cells
                .iter()
                .flat_map(|cell| &cell.blocks)
                .any(|block| any_note_ref(block, context, visit))
        }),
        LayoutBlock::TextBox(text_box) => text_box.content.iter().any(paragraph_has_match),
        _ => false,
    }
}

pub(crate) fn has_note_ref(block: &LayoutBlock) -> bool {
    any_note_ref(block, None, &mut |_, _, _, _| true)
}

pub fn collect_note_refs(blocks: &[LayoutBlock]) -> Vec<NoteRefLocation> {
    let mut refs = Vec::new();
    for block in blocks {
        any_note_ref(block, None, &mut |note_id, note_kind, text, table| {
            refs.push(NoteRefLocation {
                note_id,
                note_kind,
                pm_pos: text.pm_start.unwrap_or(0.0),
                table_block_id: table.map(|(id, _)| id.clone()),
                row_index: table.map(|(_, index)| index),
            });
            false
        });
    }
    refs
}

fn fragment_pm_range(fragment: &Fragment) -> (Option<f64>, Option<f64>) {
    match fragment {
        Fragment::Paragraph(value) => (value.pm_start, value.pm_end),
        Fragment::Table(value) => (value.pm_start, value.pm_end),
        Fragment::Image(value) => (value.pm_start, value.pm_end),
        Fragment::Shape(value) => (value.pm_start, value.pm_end),
        Fragment::Chart(value) => (value.pm_start, value.pm_end),
        Fragment::TextBox(value) => (value.pm_start, value.pm_end),
        Fragment::Reserved(_) => (None, None),
    }
}

fn fragment_matches_ref(fragment: &Fragment, reference: &NoteRefLocation) -> bool {
    #[cfg(test)]
    ANCHOR_CHECKS.with(|checks| checks.set(checks.get() + 1));
    if let (Some(table_id), Some(row_index)) = (&reference.table_block_id, reference.row_index) {
        return matches!(
            fragment,
            Fragment::Table(table)
                if &table.block_id == table_id
                    && row_index >= table.row_start
                    && row_index < table.row_end
        );
    }
    let (start, end) = fragment_pm_range(fragment);
    start.is_some_and(|start| start >= 0.0 && reference.pm_pos >= start)
        && end.is_some_and(|end| end >= 0.0 && reference.pm_pos < end)
}

#[cfg(test)]
thread_local! {
    /// Fragment and reference pairs [`fragment_matches_ref`] checked.
    static ANCHOR_CHECKS: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
    static ANCHOR_VISITS: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
fn record_anchor_visit() {
    ANCHOR_VISITS.with(|visits| visits.set(visits.get() + 1));
}

#[derive(Eq, Hash, PartialEq)]
enum TableAnchorKey<'a> {
    Num(u64),
    Str(&'a str),
}

impl<'a> TableAnchorKey<'a> {
    fn new(id: &'a BlockId) -> Option<Self> {
        match id {
            BlockId::Num(value) if value.is_nan() => None,
            BlockId::Num(value) => Some(Self::Num(if *value == 0.0 { 0 } else { value.to_bits() })),
            BlockId::Str(value) => Some(Self::Str(value)),
        }
    }
}

/// The pages each reference's note is anchored on: the first page holding a fragment that
/// [`fragment_matches_ref`] matches with the reference, keyed by page number in reference order.
///
/// One sweep over the pages in order checks each fragment only against the references it can
/// match that no earlier page took: references in a table row by the fragments of their table,
/// the others by position, sorted so a fragment finds those inside its range by binary search.
pub fn map_note_anchors_to_pages(
    pages: &[Page],
    refs: &[NoteRefLocation],
) -> OrderedMap<u32, Vec<i64>> {
    if pages.is_empty() || refs.is_empty() {
        return OrderedMap::new();
    }
    let mut anchored: Vec<Option<usize>> = vec![None; refs.len()];
    let mut tables: HashMap<TableAnchorKey<'_>, Vec<usize>> = HashMap::new();
    // the other references with a position some range can hold, by position
    let mut positioned: Vec<(f64, usize)> = Vec::new();
    for (index, reference) in refs.iter().enumerate() {
        match (&reference.table_block_id, reference.row_index) {
            (Some(table), Some(_)) => {
                if let Some(key) = TableAnchorKey::new(table) {
                    #[cfg(test)]
                    record_anchor_visit();
                    tables.entry(key).or_default().push(index);
                }
            }
            _ if reference.pm_pos.is_finite() && reference.pm_pos >= 0.0 => {
                positioned.push((reference.pm_pos.abs(), index));
            }
            _ => {}
        }
    }
    positioned.sort_by(|left, right| left.0.total_cmp(&right.0));
    // `skip[slot]`: the first slot from `slot` on whose reference no page took yet
    let mut skip: Vec<usize> = (0..=positioned.len()).collect();
    fn unanchored(skip: &mut [usize], slot: usize) -> usize {
        let mut root = slot;
        while skip[root] != root {
            root = skip[root];
        }
        let mut slot = slot;
        while skip[slot] != root {
            slot = std::mem::replace(&mut skip[slot], root);
        }
        root
    }
    let mut positioned_left = positioned.len();
    let mut left = positioned_left + tables.values().map(Vec::len).sum::<usize>();
    'pages: for (page_index, page) in pages.iter().enumerate() {
        if left == 0 {
            break;
        }
        for fragment in &page.fragments {
            if left == 0 {
                break 'pages;
            }
            #[cfg(test)]
            record_anchor_visit();
            if !tables.is_empty()
                && let Fragment::Table(table) = fragment
                && let Some(key) = TableAnchorKey::new(&table.block_id)
            {
                #[cfg(test)]
                record_anchor_visit();
                if let std::collections::hash_map::Entry::Occupied(mut group) = tables.entry(key) {
                    group.get_mut().retain(|&index| {
                        let matched = fragment_matches_ref(fragment, &refs[index]);
                        if matched {
                            anchored[index] = Some(page_index);
                            left -= 1;
                        }
                        !matched
                    });
                    if group.get().is_empty() {
                        group.remove();
                    }
                }
            }
            if positioned.is_empty() {
                continue;
            }
            let (Some(start), Some(end)) = fragment_pm_range(fragment) else {
                continue;
            };
            if !(start >= 0.0 && end >= 0.0) {
                continue;
            }
            // the references `start <= position < end` holds for
            let first = positioned.partition_point(|(position, _)| {
                #[cfg(test)]
                record_anchor_visit();
                *position < start
            });
            let last = positioned.partition_point(|(position, _)| {
                #[cfg(test)]
                record_anchor_visit();
                *position < end
            });
            let mut slot = unanchored(&mut skip, first);
            while slot < last {
                let index = positioned[slot].1;
                #[cfg(test)]
                ANCHOR_CHECKS.with(|checks| checks.set(checks.get() + 1));
                anchored[index] = Some(page_index);
                left -= 1;
                positioned_left -= 1;
                skip[slot] = slot + 1;
                slot = unanchored(&mut skip, slot + 1);
            }
            if positioned_left <= positioned.len() / 2 {
                positioned.retain(|&(_, index)| anchored[index].is_none());
                skip.clear();
                skip.extend(0..=positioned.len());
            }
        }
    }
    let mut result = OrderedMap::new();
    for (reference, page_index) in refs.iter().zip(anchored) {
        if let Some(page_index) = page_index {
            append_unique(&mut result, pages[page_index].number, reference.map_id());
        }
    }
    result
}

fn append_unique(map: &mut OrderedMap<u32, Vec<i64>>, page_number: u32, map_id: i64) {
    if let Some(ids) = map.get_mut(&page_number) {
        if !ids.contains(&map_id) {
            ids.push(map_id);
        }
    } else {
        map.set(page_number, vec![map_id]);
    }
}

/// The page each note is anchored on: the first page numbered as the first of `anchors`'
/// entries that holds the note, looked up without scanning the entries or the pages.
pub(crate) struct AnchorPages<'a> {
    pages: &'a [Page],
    by_note: HashMap<i64, Option<usize>>,
}

impl<'a> AnchorPages<'a> {
    pub(crate) fn new(pages: &'a [Page], anchors: &OrderedMap<u32, Vec<i64>>) -> Self {
        let mut by_number = HashMap::new();
        let mut note_numbers = HashMap::new();
        for (page_number, ids) in anchors.iter() {
            for id in ids {
                note_numbers.entry(*id).or_insert_with(|| {
                    by_number.entry(*page_number).or_insert(None);
                    *page_number
                });
            }
        }
        let mut missing = by_number.len();
        for (index, page) in pages.iter().enumerate() {
            if missing == 0 {
                break;
            }
            #[cfg(test)]
            record_anchor_visit();
            if let Some(slot) = by_number.get_mut(&page.number)
                && slot.is_none()
            {
                *slot = Some(index);
                missing -= 1;
            }
        }
        let by_note = note_numbers
            .into_iter()
            .map(|(id, number)| (id, by_number[&number]))
            .collect();
        Self { pages, by_note }
    }

    pub(crate) fn page(&self, map_id: i64) -> Option<&'a Page> {
        #[cfg(test)]
        ANCHOR_CHECKS.with(|checks| checks.set(checks.get() + 1));
        Some(&self.pages[(*self.by_note.get(&map_id)?)?])
    }
}

pub fn map_notes_to_pages(
    pages: &[Page],
    refs: &[NoteRefLocation],
    regions: &DocumentRegions,
) -> OrderedMap<u32, Vec<i64>> {
    let anchors = AnchorPages::new(pages, &map_note_anchors_to_pages(pages, refs));
    let mut result = OrderedMap::new();
    for reference in refs {
        let map_id = reference.map_id();
        let Some(anchor_page) = anchors.page(map_id) else {
            continue;
        };
        if crate::endnote_flow::flows_with_body(
            reference.note_kind,
            regions,
            anchor_page.region_section_index,
        ) {
            continue;
        }
        let properties = regions.note_properties(
            anchor_page.region_section_index,
            reference.note_kind.as_str(),
        );
        let default_position = match reference.note_kind {
            NoteKind::Footnote => "pageBottom",
            NoteKind::Endnote => "docEnd",
        };
        let target = match properties.position.as_deref().unwrap_or(default_position) {
            "docEnd" => pages.last().unwrap_or(anchor_page),
            "sectEnd" => pages
                .iter()
                .rev()
                .find(|page| page.region_section_index == anchor_page.region_section_index)
                .unwrap_or(anchor_page),
            _ => anchor_page,
        };
        append_unique(&mut result, target.number, map_id);
    }
    result
}

pub fn build_note_presentations(
    refs: &[NoteRefLocation],
    pages: &[Page],
    regions: &DocumentRegions,
) -> OrderedMap<i64, NotePresentation> {
    let anchors = AnchorPages::new(pages, &map_note_anchors_to_pages(pages, refs));
    let mut result = OrderedMap::new();
    let mut presented = std::collections::HashSet::new();
    let mut counters = NoteCounters::default();
    for reference in refs {
        let map_id = reference.map_id();
        if presented.contains(&map_id) {
            continue;
        }
        let Some(page) = anchors.page(map_id) else {
            continue;
        };
        let properties =
            regions.note_properties(page.region_section_index, reference.note_kind.as_str());
        let section = page
            .section_id
            .clone()
            .unwrap_or_else(|| page.region_section_index.to_string());
        let (display_number, display_label) = counters.next(
            reference.note_kind,
            &properties,
            &section,
            Some(page.number),
        );
        presented.insert(map_id);
        // a note not presented yet: `set` would append it
        result.entries.push((
            map_id,
            NotePresentation {
                display_number,
                display_label,
                anchor: NoteAnchor {
                    doc_start: Some(reference.pm_pos),
                    doc_end: Some(reference.pm_pos + 1.0),
                },
            },
        ));
    }
    result
}

/// The note numbering properties of one region section.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct SectionNoteNumbering {
    pub footnote: NoteProperties,
    pub endnote: NoteProperties,
}

impl SectionNoteNumbering {
    /// Each region section's note numbering, keeping only what changes a note's label. Regions
    /// whose every section numbers notes continuously in decimal from 1 give none, the same
    /// numbering as regions without sections.
    pub fn for_regions(regions: &DocumentRegions) -> Vec<Self> {
        let sections: Vec<Self> = (0..regions.sections.len().max(1))
            .map(|index| Self {
                footnote: numbering_properties(
                    regions.note_properties(index, NoteKind::Footnote.as_str()),
                ),
                endnote: numbering_properties(
                    regions.note_properties(index, NoteKind::Endnote.as_str()),
                ),
            })
            .collect();
        if sections.iter().all(|section| *section == Self::default()) {
            Vec::new()
        } else {
            sections
        }
    }

    fn properties(&self, kind: NoteKind) -> &NoteProperties {
        match kind {
            NoteKind::Footnote => &self.footnote,
            NoteKind::Endnote => &self.endnote,
        }
    }
}

fn numbering_properties(properties: NoteProperties) -> NoteProperties {
    NoteProperties {
        num_fmt: properties.num_fmt.filter(|format| format != "decimal"),
        num_start: properties.num_start.filter(|start| *start != 1),
        num_restart: properties
            .num_restart
            .filter(|restart| matches!(restart.as_str(), "eachPage" | "eachSect")),
        ..NoteProperties::default()
    }
}

#[derive(Default)]
struct NoteCounters(HashMap<String, i64>);

impl NoteCounters {
    /// The next number and label of a `kind` note in `section`. Without a page, a per-page
    /// restart counts per section.
    fn next(
        &mut self,
        kind: NoteKind,
        properties: &NoteProperties,
        section: &str,
        page: Option<u32>,
    ) -> (i64, String) {
        let key = match (properties.num_restart.as_deref(), page) {
            (Some("eachPage"), Some(page)) => format!("{}:page:{page}", kind.as_str()),
            (Some("eachPage" | "eachSect"), _) => format!("{}:section:{section}", kind.as_str()),
            _ => format!("{}:continuous", kind.as_str()),
        };
        let number = self
            .0
            .get(&key)
            .copied()
            .unwrap_or(properties.num_start.unwrap_or(1));
        self.0.insert(key, number + 1);
        let label = format_number(number, properties.num_fmt.as_deref().unwrap_or("decimal"));
        (number, label)
    }
}

/// A block of a lowered story, owned or shared, whose note reference marks
/// [`number_note_references`] sets.
pub trait NoteReferenceBlock {
    fn block(&self) -> &LayoutBlock;
    fn block_mut(&mut self) -> &mut LayoutBlock;
}

impl NoteReferenceBlock for LayoutBlock {
    fn block(&self) -> &LayoutBlock {
        self
    }

    fn block_mut(&mut self) -> &mut LayoutBlock {
        self
    }
}

impl NoteReferenceBlock for std::rc::Rc<LayoutBlock> {
    fn block(&self) -> &LayoutBlock {
        self
    }

    fn block_mut(&mut self) -> &mut LayoutBlock {
        std::rc::Rc::make_mut(self)
    }
}

fn referenced_note(text: &TextRun) -> Option<(i64, NoteKind)> {
    if let Some(id) = text.fmt.footnote_ref_id {
        Some((id as i64, NoteKind::Footnote))
    } else {
        text.fmt
            .endnote_ref_id
            .map(|id| (id as i64, NoteKind::Endnote))
    }
}

enum ReferenceVisit<'a> {
    Reference(&'a TextRun),
    SectionEnd,
}

fn paragraph_references<'a>(
    paragraph: &'a ParagraphBlock,
    visit: &mut dyn FnMut(ReferenceVisit<'a>),
) {
    for run in &paragraph.runs {
        if let Run::Text(text) = run
            && referenced_note(text).is_some()
        {
            visit(ReferenceVisit::Reference(text));
        }
    }
}

fn block_references<'a>(block: &'a LayoutBlock, visit: &mut dyn FnMut(ReferenceVisit<'a>)) {
    match block {
        LayoutBlock::Paragraph(paragraph) => paragraph_references(paragraph, visit),
        LayoutBlock::Table(table) => {
            for cell in table.rows.iter().flat_map(|row| &row.cells) {
                for block in &cell.blocks {
                    block_references(block, visit);
                }
            }
        }
        LayoutBlock::TextBox(text_box) => {
            for paragraph in &text_box.content {
                paragraph_references(paragraph, visit);
            }
        }
        _ => {}
    }
    if advances_region_section(block) {
        visit(ReferenceVisit::SectionEnd);
    }
}

fn paragraph_references_mut(paragraph: &mut ParagraphBlock, visit: &mut dyn FnMut(&mut TextRun)) {
    for run in &mut paragraph.runs {
        if let Run::Text(text) = run
            && referenced_note(text).is_some()
        {
            visit(text);
        }
    }
}

fn block_references_mut(block: &mut LayoutBlock, visit: &mut dyn FnMut(&mut TextRun)) {
    match block {
        LayoutBlock::Paragraph(paragraph) => paragraph_references_mut(paragraph, visit),
        LayoutBlock::Table(table) => {
            for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
                for block in &mut cell.blocks {
                    block_references_mut(block, visit);
                }
            }
        }
        LayoutBlock::TextBox(text_box) => {
            for paragraph in &mut text_box.content {
                paragraph_references_mut(paragraph, visit);
            }
        }
        _ => {}
    }
}

/// Sets each note reference run's text to its note's label, numbered in document order by the
/// counters [`build_note_presentations`] numbers the notes with. `sections` holds each region
/// section's properties; without any, notes number in decimal from 1. Only a block whose marks
/// change is written, so a shared block whose marks already read their labels keeps its
/// identity. Returns whether any block changed.
pub fn number_note_references<B: NoteReferenceBlock>(
    blocks: &mut [B],
    sections: &[SectionNoteNumbering],
) -> bool {
    let fallback = SectionNoteNumbering::default();
    let mut section = 0_usize;
    let mut counters = NoteCounters::default();
    let mut note_labels = HashMap::<i64, String>::new();
    let mut labels = Vec::new();
    let mut changed = false;
    for block in blocks {
        let mut stale = false;
        block_references(block.block(), &mut |visit| match visit {
            ReferenceVisit::SectionEnd => section += 1,
            ReferenceVisit::Reference(text) => {
                let Some((note_id, kind)) = referenced_note(text) else {
                    return;
                };
                let label = note_labels
                    .entry(note_reference_map_id(note_id, kind))
                    .or_insert_with(|| {
                        let numbering = sections
                            .get(section)
                            .or(sections.last())
                            .unwrap_or(&fallback);
                        let section = section.to_string();
                        counters
                            .next(kind, numbering.properties(kind), &section, None)
                            .1
                    })
                    .clone();
                stale |= text.text != label;
                labels.push(label);
            }
        });
        if stale {
            let mut next = labels.drain(..);
            block_references_mut(block.block_mut(), &mut |text| {
                if let Some(label) = next.next() {
                    text.text = label;
                }
            });
            changed = true;
        }
        labels.clear();
    }
    changed
}

pub fn assign_note_presentations(
    contents: &mut [NoteContent],
    presentations: &OrderedMap<i64, NotePresentation>,
) {
    for content in contents {
        let Some(presentation) = presentations.get(&content.map_id()) else {
            continue;
        };
        content.display_number = Some(presentation.display_number);
        content
            .display_label
            .clone_from(&Some(presentation.display_label.clone()));
        content.anchor = Some(presentation.anchor.clone());
    }
}

pub fn apply_note_presentation(
    blocks: &mut Vec<LayoutBlock>,
    display_number: i64,
    display_label: &str,
) {
    if blocks.is_empty() {
        blocks.push(LayoutBlock::Paragraph(ParagraphBlock {
            sdt_groups: None,
            id: BlockId::Str(format!("fn-empty-{display_number}")),
            para_id: None,
            runs: Vec::new(),
            attrs: None,
            pm_start: None,
            pm_end: None,
        }));
    }
    for block in blocks.iter_mut() {
        let LayoutBlock::Paragraph(paragraph) = block else {
            continue;
        };
        for run in &mut paragraph.runs {
            match run {
                Run::Text(text) if text.fmt.font_size.is_none() => {
                    text.fmt.font_size = Some(FOOTNOTE_FONT_SIZE_PT);
                }
                Run::Tab(tab) if tab.fmt.font_size.is_none() => {
                    tab.fmt.font_size = Some(FOOTNOTE_FONT_SIZE_PT);
                }
                _ => {}
            }
        }
    }
    let Some(LayoutBlock::Paragraph(first)) = blocks.first_mut() else {
        return;
    };
    let font_family = first.runs.iter().find_map(|run| match run {
        Run::Text(text) => text
            .fmt
            .font_family
            .as_ref()
            .filter(|family| !family.is_empty())
            .cloned(),
        _ => None,
    });
    first.runs.insert(
        0,
        Run::Text(TextRun {
            fmt: RunFormatting {
                font_family,
                font_size: Some(FOOTNOTE_FONT_SIZE_PT),
                superscript: Some(true),
                ..Default::default()
            },
            text: format!("{display_label}  "),
            pm_start: None,
            pm_end: None,
            inline_sdt_widget: None,
        }),
    );
}

pub trait HasHeight {
    fn height(&self) -> f64;
}

impl<T: HasHeight + ?Sized> HasHeight for &T {
    fn height(&self) -> f64 {
        (*self).height()
    }
}

impl HasHeight for NoteContent {
    fn height(&self) -> f64 {
        self.height
    }
}

pub fn distribute_notes_into_columns<T: HasHeight>(items: Vec<T>, columns: u64) -> Vec<Vec<T>> {
    let columns = columns.max(1) as usize;
    if columns == 1 || items.len() <= 1 {
        return vec![items];
    }
    let target = items.iter().map(HasHeight::height).sum::<f64>() / columns as f64;
    let mut result = vec![Vec::new()];
    let mut column_height = 0.0;
    for item in items {
        if result.len() < columns
            && column_height > 0.0
            && column_height + item.height() / 2.0 > target
        {
            result.push(Vec::new());
            column_height = 0.0;
        }
        column_height += item.height();
        result.last_mut().expect("column exists").push(item);
    }
    result
}

pub(crate) fn content_map(contents: &[NoteContent]) -> OrderedMap<i64, &NoteContent> {
    contents
        .iter()
        .map(|content| (content.map_id(), content))
        .collect()
}

pub fn footnote_columns_by_page(pages: &[Page], regions: &DocumentRegions) -> OrderedMap<u32, u64> {
    pages
        .iter()
        .map(|page| {
            (
                page.number,
                regions.footnote_columns(page.region_section_index),
            )
        })
        .collect()
}

pub fn calculate_note_reserved_heights(
    page_note_map: &OrderedMap<u32, Vec<i64>>,
    contents: &[NoteContent],
    pages: &[Page],
    separator_heights: &NoteSeparatorHeights,
    regions: &DocumentRegions,
) -> OrderedMap<u32, f64> {
    let contents = content_map(contents);
    let pages_by_number: BTreeMap<_, _> = pages.iter().map(|page| (page.number, page)).collect();
    let mut reserved = OrderedMap::new();
    for (page_number, note_ids) in page_note_map.iter() {
        let page = pages_by_number.get(page_number).copied();
        let section_index = page.map_or(0, |page| page.region_section_index);
        let mut total_height = 0.0;
        for kind in [NoteKind::Footnote, NoteKind::Endnote] {
            let heights: Vec<Height> = note_ids
                .iter()
                .filter_map(|id| contents.get(id).copied())
                .filter(|content| content.note_kind == kind && content.height > 0.0)
                .map(|content| Height(content.height))
                .collect();
            if heights.is_empty() {
                continue;
            }
            let columns = if kind == NoteKind::Footnote {
                regions.footnote_columns(section_index)
            } else {
                1
            };
            let tallest = distribute_notes_into_columns(heights, columns)
                .iter()
                .map(|column| column.iter().map(HasHeight::height).sum::<f64>())
                .fold(0.0_f64, f64::max);
            let separator_height = page.map_or_else(
                || separator_heights.height(kind, section_index),
                |page| separator_heights.height_for_page(kind, page),
            );
            total_height += tallest + separator_height;
        }
        if total_height > 0.0 {
            reserved.set(*page_number, total_height);
        }
    }
    reserved
}

#[derive(Clone, Copy)]
struct Height(f64);

impl HasHeight for Height {
    fn height(&self) -> f64 {
        self.0
    }
}

pub fn reserved_heights_equal(left: &OrderedMap<u32, f64>, right: &OrderedMap<u32, f64>) -> bool {
    left.entries.len() == right.entries.len()
        && left
            .iter()
            .all(|(page, height)| right.get(page).copied() == Some(*height))
}

fn reserved_heights_cover(
    reserved: &OrderedMap<u32, f64>,
    required: &OrderedMap<u32, f64>,
) -> bool {
    required
        .iter()
        .all(|(page, height)| reserved.get(page).copied().unwrap_or(0.0) >= *height)
}

/// The pages `reserved` keeps more note space on than `required` asks for, in page order, or
/// `None` when some page's notes need more than `reserved` keeps.
pub fn reservation_surplus_pages(
    reserved: &OrderedMap<u32, f64>,
    required: &OrderedMap<u32, f64>,
) -> Option<Vec<u32>> {
    if !reserved_heights_cover(reserved, required) {
        return None;
    }
    let mut pages: Vec<u32> = reserved
        .iter()
        .filter(|(page, height)| *height > required.get(page).copied().unwrap_or(0.0))
        .map(|(page, _)| *page)
        .collect();
    pages.sort_unstable();
    Some(pages)
}

fn merge_reserved_heights(
    left: &OrderedMap<u32, f64>,
    right: &OrderedMap<u32, f64>,
) -> OrderedMap<u32, f64> {
    let mut merged = left.clone();
    for (page, height) in right.iter() {
        merged.set(*page, merged.get(page).copied().unwrap_or(0.0).max(*height));
    }
    merged
}

type PageStart = (Option<u64>, usize);

fn page_starts(pages: &[Page]) -> BTreeMap<u32, PageStart> {
    pages
        .iter()
        .filter_map(|page| {
            let fragment = page.fragments.first()?;
            let line = match fragment {
                Fragment::Paragraph(value) => value.from_line,
                Fragment::Table(value) => value.row_start,
                _ => 0,
            };
            Some((
                page.number,
                (fragment_pm_range(fragment).0.map(f64::to_bits), line),
            ))
        })
        .collect()
}

fn page_rooms(pages: &[Page]) -> BTreeMap<u32, f64> {
    pages
        .iter()
        .map(|page| {
            let margins = page.body_margins.as_ref().unwrap_or(&page.margins);
            (page.number, page.size.h - margins.top - margins.bottom)
        })
        .collect()
}

/// Keeps a page's reservation only while the page still starts where it did when the
/// reservation was made: there the reservation decides which lines stay on the page, so
/// dropping it would bring them back. Pages that now start elsewhere hold other content and
/// take what that content needs, and so does a page whose notes outgrow it, where keeping
/// the space would only push more pages out.
fn settle_reserved_heights(
    reserved: &OrderedMap<u32, f64>,
    required: &OrderedMap<u32, f64>,
    previous: &BTreeMap<u32, PageStart>,
    current: &BTreeMap<u32, PageStart>,
    rooms: &BTreeMap<u32, f64>,
) -> OrderedMap<u32, f64> {
    let mut pages: Vec<u32> = reserved
        .iter()
        .chain(required.iter())
        .map(|(page, _)| *page)
        .collect();
    pages.sort_unstable();
    pages.dedup();
    let mut settled = OrderedMap::new();
    for page in pages {
        let need = required.get(&page).copied().unwrap_or(0.0);
        let kept = reserved.get(&page).copied().unwrap_or(0.0);
        let same_page = current.get(&page).is_some() && previous.get(&page) == current.get(&page);
        let fits = rooms.get(&page).is_some_and(|room| kept.max(need) <= *room);
        let height = if same_page && fits {
            kept.max(need)
        } else {
            need
        };
        if height > 0.0 {
            settled.set(page, height);
        }
    }
    settled
}

pub fn stabilize_note_layout<F>(
    layout_with_reserved: F,
    refs: &[NoteRefLocation],
    contents: &[NoteContent],
    separator_heights: &NoteSeparatorHeights,
    initial_layout: Layout,
    regions: &DocumentRegions,
) -> Result<StabilizedNoteLayout, LayoutError>
where
    F: FnMut(&OrderedMap<u32, f64>) -> Result<Layout, LayoutError>,
{
    stabilize_note_layout_retiring(
        layout_with_reserved,
        |_| {},
        refs,
        contents,
        separator_heights,
        initial_layout,
        regions,
    )
}

/// [`stabilize_note_layout`], handing each layout a later pass replaces to `retire`: the
/// initial layout first, then the passes in the order they ran.
#[doc(hidden)]
pub fn stabilize_note_layout_retiring<F, R>(
    mut layout_with_reserved: F,
    mut retire: R,
    refs: &[NoteRefLocation],
    contents: &[NoteContent],
    separator_heights: &NoteSeparatorHeights,
    initial_layout: Layout,
    regions: &DocumentRegions,
) -> Result<StabilizedNoteLayout, LayoutError>
where
    F: FnMut(&OrderedMap<u32, f64>) -> Result<Layout, LayoutError>,
    R: FnMut(Layout),
{
    let mut page_note_map = map_notes_to_pages(&initial_layout.pages, refs, regions);
    let mut reserved = calculate_note_reserved_heights(
        &page_note_map,
        contents,
        &initial_layout.pages,
        separator_heights,
        regions,
    );
    if reserved.is_empty() {
        return Ok(StabilizedNoteLayout {
            layout: initial_layout,
            page_note_map,
            reserved_heights: reserved,
            converged: true,
        });
    }

    let mut layout = initial_layout;
    let mut converged = false;
    for _ in 0..MAX_FOOTNOTE_LAYOUT_PASSES {
        let next = layout_with_reserved(&reserved)?;
        retire(std::mem::replace(&mut layout, next));
        page_note_map = map_notes_to_pages(&layout.pages, refs, regions);
        let next = calculate_note_reserved_heights(
            &page_note_map,
            contents,
            &layout.pages,
            separator_heights,
            regions,
        );
        if reserved_heights_equal(&reserved, &next) {
            reserved = next;
            converged = true;
            break;
        }
        reserved = next;
    }

    if !converged {
        let mut fallback = reserved;
        let mut covered = false;
        let mut starts = page_starts(&layout.pages);
        let settle_passes = (FOOTNOTE_SETTLE_PAGE_BUDGET / layout.pages.len().max(1))
            .clamp(MAX_FOOTNOTE_LAYOUT_PASSES, MAX_FOOTNOTE_SETTLE_PASSES);
        for pass in 0..settle_passes + MAX_FOOTNOTE_LAYOUT_PASSES {
            let next = layout_with_reserved(&fallback)?;
            retire(std::mem::replace(&mut layout, next));
            page_note_map = map_notes_to_pages(&layout.pages, refs, regions);
            let required = calculate_note_reserved_heights(
                &page_note_map,
                contents,
                &layout.pages,
                separator_heights,
                regions,
            );
            if reserved_heights_cover(&fallback, &required) {
                covered = true;
                break;
            }
            let next_starts = page_starts(&layout.pages);
            fallback = if pass < settle_passes {
                settle_reserved_heights(
                    &fallback,
                    &required,
                    &starts,
                    &next_starts,
                    &page_rooms(&layout.pages),
                )
            } else {
                merge_reserved_heights(&fallback, &required)
            };
            starts = next_starts;
        }
        if !covered {
            let next = layout_with_reserved(&fallback)?;
            retire(std::mem::replace(&mut layout, next));
            page_note_map = map_notes_to_pages(&layout.pages, refs, regions);
        }
        reserved = fallback;
    }

    stamp_note_pages(&mut layout, &page_note_map, regions);
    Ok(StabilizedNoteLayout {
        layout,
        page_note_map,
        reserved_heights: reserved,
        converged,
    })
}

pub fn stamp_note_pages(
    layout: &mut Layout,
    page_note_map: &OrderedMap<u32, Vec<i64>>,
    regions: &DocumentRegions,
) {
    for page in &mut layout.pages {
        let Some(ids) = page_note_map.get(&page.number) else {
            continue;
        };
        page.footnote_ids = Some(ids.iter().map(|id| *id as f64).collect());
        let columns = regions.footnote_columns(page.region_section_index);
        if columns > 1 {
            page.footnote_columns = Some(columns as f64);
        }
    }
}

fn fragment_bottom(fragment: &Fragment) -> f64 {
    match fragment {
        Fragment::Paragraph(value) => value.y + value.height,
        Fragment::Table(value) => value.y + value.height,
        Fragment::Image(value) => value.y + value.height,
        Fragment::Shape(value) => value.y + value.height,
        Fragment::Chart(value) => value.y + value.height,
        Fragment::TextBox(value) => value.y + value.height,
        Fragment::Reserved(value) => value.y + value.height,
    }
}

pub(crate) fn note_item(content: &NoteContent) -> NoteLayoutItemContract {
    let (blocks, measures) = note_item_content(content);
    NoteLayoutItemContract {
        blocks: Some(blocks),
        measures: Some(measures),
        ..note_item_outline(content)
    }
}

/// The blocks and measures a note's item carries, as JSON.
#[doc(hidden)]
pub fn note_item_content(
    content: &NoteContent,
) -> (Vec<serde_json::Value>, Vec<serde_json::Value>) {
    (
        content
            .blocks
            .iter()
            .filter_map(|block| serde_json::to_value(block).ok())
            .collect(),
        content
            .measures
            .iter()
            .filter_map(|measure| serde_json::to_value(measure).ok())
            .collect(),
    )
}

/// A note's item without the blocks and measures [`note_item_content`] gives.
#[doc(hidden)]
pub fn note_item_outline(content: &NoteContent) -> NoteLayoutItemContract {
    NoteLayoutItemContract {
        kind: Some(content.note_kind.as_str().to_owned()),
        id: Some(content.id),
        display_label: content.display_label.clone().or_else(|| {
            content
                .display_number
                .map(|display_number| display_number.to_string())
        }),
        height: Some(content.height),
        anchor_doc_start: content
            .anchor
            .as_ref()
            .and_then(|anchor| anchor.doc_start)
            .map(|value| value as i64),
        anchor_doc_end: content
            .anchor
            .as_ref()
            .and_then(|anchor| anchor.doc_end)
            .map(|value| value as i64),
        custom_mark_follows: content.custom_mark_follows,
        ..Default::default()
    }
}

pub(crate) fn note_area_bottom(mut limit: f64, needed: f64, bands: &[PageFloatBand]) -> f64 {
    if needed <= 0.0 {
        return limit;
    }
    for band in bands.iter().rev() {
        if band.bottom <= limit - needed {
            break;
        }
        if band.top < limit {
            limit = band.top;
        }
    }
    limit
}

fn note_group_height(group: &[&NoteContent], columns: u64, separator_height: f64) -> f64 {
    distribute_notes_into_columns(group.to_vec(), columns)
        .iter()
        .map(|column| column.iter().map(|content| content.height).sum::<f64>())
        .fold(0.0_f64, f64::max)
        + separator_height
}

pub fn attach_note_areas(
    layout: &mut Layout,
    page_note_map: &OrderedMap<u32, Vec<i64>>,
    contents: &[NoteContent],
    separator_heights: &NoteSeparatorHeights,
    regions: &DocumentRegions,
) {
    attach_note_areas_with(
        layout,
        page_note_map,
        contents,
        separator_heights,
        regions,
        note_item,
    );
}

/// [`attach_note_areas`], each note's item made by `item`.
#[doc(hidden)]
pub fn attach_note_areas_with(
    layout: &mut Layout,
    page_note_map: &OrderedMap<u32, Vec<i64>>,
    contents: &[NoteContent],
    separator_heights: &NoteSeparatorHeights,
    regions: &DocumentRegions,
    mut item: impl FnMut(&NoteContent) -> NoteLayoutItemContract,
) {
    let contents = content_map(contents);
    for page in &mut layout.pages {
        let Some(ids) = page_note_map.get(&page.number) else {
            continue;
        };
        let mut groups = OrderedMap::<NoteKind, Vec<&NoteContent>>::new();
        for content in ids.iter().filter_map(|id| contents.get(id).copied()) {
            if let Some(group) = groups.get_mut(&content.note_kind) {
                group.push(content);
            } else {
                groups.set(content.note_kind, vec![content]);
            }
        }
        let margins = page.body_margins.as_ref().unwrap_or(&page.margins);
        let content_bottom = page.size.h - margins.bottom;
        let last_body_bottom = page
            .fragments
            .iter()
            .map(fragment_bottom)
            .fold(margins.top, f64::max);
        let needed = if page.float_bands.is_empty() {
            0.0
        } else {
            groups
                .iter()
                .map(|(kind, group)| {
                    let columns = if *kind == NoteKind::Footnote {
                        regions.footnote_columns(page.region_section_index)
                    } else {
                        1
                    };
                    note_group_height(
                        group,
                        columns,
                        separator_heights.height_for_page(*kind, page),
                    )
                })
                .sum()
        };
        let note_bottom = note_area_bottom(content_bottom, needed, &page.float_bands);
        let mut bottom_cursor = note_bottom;
        let mut beneath_text_cursor = last_body_bottom;
        let mut areas = Vec::new();
        for (kind, group) in groups.iter() {
            let properties = regions.note_properties(page.region_section_index, kind.as_str());
            let default_position = match kind {
                NoteKind::Footnote => "pageBottom",
                NoteKind::Endnote => "docEnd",
            };
            let placement = properties
                .position
                .unwrap_or_else(|| default_position.to_owned());
            let columns = if *kind == NoteKind::Footnote {
                regions.footnote_columns(page.region_section_index)
            } else {
                1
            };
            let height = note_group_height(
                group,
                columns,
                separator_heights.height_for_page(*kind, page),
            );
            let y = if placement == "beneathText" {
                let mut y = beneath_text_cursor.min(note_bottom - height);
                let first = page.float_bands.partition_point(|band| band.bottom <= y);
                if page
                    .float_bands
                    .get(first)
                    .is_some_and(|band| band.top < y + height)
                {
                    y = bottom_cursor - height;
                    bottom_cursor = y;
                }
                beneath_text_cursor = y + height;
                y
            } else {
                bottom_cursor -= height;
                bottom_cursor
            };
            areas.push(NoteAreaContract {
                page_index: None,
                section_id: page.section_id.clone(),
                kind: Some(kind.as_str().to_owned()),
                placement: Some(placement),
                y: Some(y),
                height: Some(height),
                columns: Some(columns),
                separator: separator_heights.get_for_page(*kind, page).map(|height| {
                    crate::types::NoteLayoutItemContract {
                        height: Some(height),
                        ..Default::default()
                    }
                }),
                notes: Some(group.iter().map(|content| item(content)).collect()),
                continuation: None,
                x: None,
                width: None,
            });
        }
        if !areas.is_empty() {
            page.note_areas = Some(areas);
        }
    }
}

#[cfg(test)]
#[path = "footnotes/anchor_work_tests.rs"]
mod anchor_work_tests;

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::*;
    use crate::regions::{NoteProperties, NoteSettings, RegionSection};
    use crate::types::{PageMargins, ParagraphFragment, Size, TableFragment};

    fn block(value: serde_json::Value) -> LayoutBlock {
        serde_json::from_value(value).unwrap()
    }

    pub(super) fn page(number: u32, section: usize, fragments: Vec<Fragment>) -> Page {
        Page {
            number,
            fragments,
            float_bands: Vec::new(),
            unobstructed_lines: Default::default(),
            opening_fragment_geometry: None,
            body_margins: None,
            body_anchor_margins: None,
            margins: PageMargins {
                top: 96.0,
                right: 96.0,
                bottom: 96.0,
                left: 96.0,
                header: None,
                footer: None,
            },
            size: Size {
                w: 816.0,
                h: 1056.0,
            },
            orientation: None,
            section_index: Some(section as u64),
            region_section_index: section,
            header_footer_refs: None,
            footnote_ids: None,
            footnote_reserved_height: None,
            footnote_columns: None,
            columns: None,
            section_id: Some(section.to_string()),
            section_page_index: None,
            section_page_number: None,
            page_label: None,
            page_numbering: None,
            header_distance: None,
            footer_distance: None,
            page_borders: None,
            watermark: None,
            vertical_align: None,
            note_areas: None,
            parity_filler: None,
        }
    }

    pub(super) fn paragraph_fragment(start: f64, end: f64) -> Fragment {
        Fragment::Paragraph(ParagraphFragment {
            horizontal_frame: None,
            block_id: BlockId::Str("p".to_owned()),
            x: 96.0,
            y: 96.0,
            width: 624.0,
            pm_start: Some(start),
            pm_end: Some(end),
            from_line: 0,
            to_line: 1,
            height: 20.0,
            carried_from_prev: None,
            carried_to_next: None,
            resolved_lines: None,
        })
    }

    fn layout(pages: Vec<Page>) -> Layout {
        Layout {
            page_size: Size {
                w: 816.0,
                h: 1056.0,
            },
            pages,
            columns: None,
            headers: None,
            footers: None,
            page_gap: None,
            partial: false,
            cached_page_totals: false,
        }
    }

    fn content(id: i64, kind: NoteKind, height: f64) -> NoteContent {
        NoteContent {
            id,
            note_kind: kind,
            display_number: None,
            display_label: None,
            blocks: Vec::new(),
            measures: Vec::new(),
            height,
            anchor: None,
            custom_mark_follows: None,
        }
    }

    #[test]
    fn collects_footnotes_endnotes_and_outer_table_rows() {
        let blocks = vec![
            block(json!({
                "kind": "paragraph",
                "id": "p1",
                "runs": [
                    {"kind": "text", "text": "a", "pmStart": 10, "footnoteRefId": 7},
                    {"kind": "text", "text": "b", "pmStart": 11, "endnoteRefId": 7}
                ]
            })),
            block(json!({
                "kind": "table",
                "id": "t1",
                "rows": [{
                    "id": "r1",
                    "cells": [{
                        "id": "c1",
                        "blocks": [{
                            "kind": "paragraph",
                            "id": "cp",
                            "runs": [{"kind": "text", "text": "c", "pmStart": 20, "footnoteRefId": 8}]
                        }]
                    }]
                }]
            })),
        ];

        let refs = collect_note_refs(&blocks);
        assert_eq!(refs.len(), 3);
        assert_eq!(refs[0].map_id(), 7);
        assert_eq!(refs[1].map_id(), -8);
        assert_eq!(refs[2].table_block_id, Some(BlockId::Str("t1".to_owned())));
        assert_eq!(refs[2].row_index, Some(0));
    }

    #[test]
    fn maps_split_table_rows_to_their_actual_pages() {
        let fragment = |start, end| {
            Fragment::Table(TableFragment {
                block_id: BlockId::Str("t1".to_owned()),
                x: 96.0,
                y: 96.0,
                width: 624.0,
                pm_start: Some(5.0),
                pm_end: Some(80.0),
                row_start: start,
                row_end: end,
                height: 40.0,
                is_floating: None,
                carried_from_prev: None,
                carried_to_next: None,
                header_row_count: None,
                clip_top: None,
                clip_bottom: None,
                cell_clips: None,
            })
        };
        let pages = vec![
            page(1, 0, vec![fragment(0, 2)]),
            page(2, 0, vec![fragment(2, 4)]),
        ];
        let refs = vec![
            NoteRefLocation {
                note_id: 1,
                note_kind: NoteKind::Footnote,
                pm_pos: 10.0,
                table_block_id: Some(BlockId::Str("t1".to_owned())),
                row_index: Some(1),
            },
            NoteRefLocation {
                note_id: 2,
                note_kind: NoteKind::Footnote,
                pm_pos: 20.0,
                table_block_id: Some(BlockId::Str("t1".to_owned())),
                row_index: Some(2),
            },
        ];

        let mapped = map_note_anchors_to_pages(&pages, &refs);
        assert_eq!(mapped.get(&1), Some(&vec![1]));
        assert_eq!(mapped.get(&2), Some(&vec![2]));
    }

    #[test]
    fn leaves_document_end_endnotes_to_the_body_flow_without_id_collisions() {
        let pages = vec![
            page(1, 0, vec![paragraph_fragment(0.0, 20.0)]),
            page(2, 0, vec![paragraph_fragment(20.0, 40.0)]),
        ];
        let refs = vec![
            NoteRefLocation {
                note_id: 1,
                note_kind: NoteKind::Footnote,
                pm_pos: 5.0,
                table_block_id: None,
                row_index: None,
            },
            NoteRefLocation {
                note_id: 1,
                note_kind: NoteKind::Endnote,
                pm_pos: 6.0,
                table_block_id: None,
                row_index: None,
            },
        ];

        let mapped = map_notes_to_pages(&pages, &refs, &DocumentRegions::default());
        assert_eq!(mapped.get(&1), Some(&vec![1]));
        assert_eq!(mapped.get(&2), None);
    }

    #[test]
    fn page_bottom_endnotes_reserve_room_but_section_and_document_endnotes_flow() {
        let pages = [page(1, 0, vec![paragraph_fragment(0.0, 20.0)])];
        let refs = [text_ref(7, NoteKind::Endnote, 5.0)];
        let contents = [content(7, NoteKind::Endnote, 8.0)];
        let mut regions = DocumentRegions::default();
        for position in ["docEnd", "sectEnd", "pageBottom"] {
            regions.note_settings.endnote.position = Some(position.to_owned());
            let mapped = map_notes_to_pages(&pages, &refs, &regions);
            let reserved = calculate_note_reserved_heights(
                &mapped,
                &contents,
                &pages,
                &Default::default(),
                &regions,
            );
            if position == "pageBottom" {
                assert_eq!(mapped.get(&1), Some(&vec![-8]));
                assert_eq!(reserved.get(&1), Some(&20.0));
            } else {
                assert!(mapped.is_empty());
                assert!(reserved.is_empty());
            }
        }
    }

    #[test]
    fn balances_footnotes_but_stacks_endnotes_separately() {
        let page_map = [(1, vec![1, 2, 3, 4, -2, -3])].into_iter().collect();
        let pages = vec![page(1, 1, Vec::new())];
        let regions = DocumentRegions {
            note_settings: NoteSettings {
                footnote_columns: Some(2),
                ..Default::default()
            },
            ..Default::default()
        };
        let contents = vec![
            content(1, NoteKind::Footnote, 10.0),
            content(2, NoteKind::Footnote, 10.0),
            content(3, NoteKind::Footnote, 10.0),
            content(4, NoteKind::Footnote, 10.0),
            content(1, NoteKind::Endnote, 8.0),
            content(2, NoteKind::Endnote, 9.0),
        ];

        let reserved = calculate_note_reserved_heights(
            &page_map,
            &contents,
            &pages,
            &NoteSeparatorHeights {
                footnote: [(0, 12.0), (1, 16.0)].into_iter().collect(),
                endnote: [(0, 12.0), (1, 64.0)].into_iter().collect(),
                ..Default::default()
            },
            &regions,
        );
        assert_eq!(reserved.get(&1), Some(&(20.0 + 16.0 + 17.0 + 64.0)));
    }

    #[test]
    fn restarts_labels_per_page_and_uses_authored_format() {
        let pages = vec![
            page(1, 0, vec![paragraph_fragment(0.0, 10.0)]),
            page(2, 0, vec![paragraph_fragment(10.0, 20.0)]),
        ];
        let refs = vec![
            NoteRefLocation {
                note_id: 1,
                note_kind: NoteKind::Footnote,
                pm_pos: 2.0,
                table_block_id: None,
                row_index: None,
            },
            NoteRefLocation {
                note_id: 2,
                note_kind: NoteKind::Footnote,
                pm_pos: 12.0,
                table_block_id: None,
                row_index: None,
            },
        ];
        let regions = DocumentRegions {
            note_settings: NoteSettings {
                footnote: NoteProperties {
                    num_fmt: Some("upperRoman".to_owned()),
                    num_start: Some(3),
                    num_restart: Some("eachPage".to_owned()),
                    ..Default::default()
                },
                ..Default::default()
            },
            ..Default::default()
        };

        let presentations = build_note_presentations(&refs, &pages, &regions);
        assert_eq!(presentations.get(&1).unwrap().display_label, "III");
        assert_eq!(presentations.get(&2).unwrap().display_label, "III");
    }

    #[test]
    fn references_in_tables_and_text_boxes_mark_their_note_labels_in_document_order() {
        let reference = |id: &str, pm: f64, note: i64| {
            json!({
                "kind": "paragraph",
                "id": id,
                "runs": [{"kind": "text", "text": note.to_string(), "pmStart": pm, "footnoteRefId": note}]
            })
        };
        let mut blocks = vec![
            block(reference("p1", 2.0, 7)),
            block(json!({
                "kind": "table",
                "id": "t1",
                "rows": [{
                    "id": "r1",
                    "cells": [{"id": "c1", "blocks": [reference("cp", 12.0, 3)]}]
                }]
            })),
            block(json!({
                "kind": "textBox",
                "id": "tb",
                "width": 100.0,
                "content": [reference("tp", 22.0, 5)]
            })),
            block(reference("p2", 32.0, 9)),
        ];
        let table = Fragment::Table(TableFragment {
            block_id: BlockId::Str("t1".to_owned()),
            x: 96.0,
            y: 120.0,
            width: 624.0,
            pm_start: Some(10.0),
            pm_end: Some(20.0),
            row_start: 0,
            row_end: 1,
            height: 20.0,
            is_floating: None,
            carried_from_prev: None,
            carried_to_next: None,
            header_row_count: None,
            clip_top: None,
            clip_bottom: None,
            cell_clips: None,
        });
        let pages = vec![page(1, 0, vec![paragraph_fragment(0.0, 40.0), table])];

        number_note_references(&mut blocks, &[]);
        let presentations = build_note_presentations(
            &collect_note_refs(&blocks),
            &pages,
            &DocumentRegions::default(),
        );
        let mut marks = Vec::new();
        let mut push = |paragraph: &ParagraphBlock| {
            for run in &paragraph.runs {
                if let Run::Text(text) = run
                    && let Some(id) = text.fmt.footnote_ref_id
                {
                    marks.push((id as i64, text.text.clone()));
                }
            }
        };
        for block in &blocks {
            match block {
                LayoutBlock::Paragraph(paragraph) => push(paragraph),
                LayoutBlock::Table(table) => {
                    for cell in table.rows.iter().flat_map(|row| &row.cells) {
                        for block in &cell.blocks {
                            if let LayoutBlock::Paragraph(paragraph) = block {
                                push(paragraph);
                            }
                        }
                    }
                }
                LayoutBlock::TextBox(text_box) => text_box.content.iter().for_each(&mut push),
                _ => {}
            }
        }
        let expected: Vec<(i64, String)> = [(7, "1"), (3, "2"), (5, "3"), (9, "4")]
            .into_iter()
            .map(|(id, label)| (id, label.to_owned()))
            .collect();
        assert_eq!(marks, expected);
        for (id, label) in &marks {
            assert_eq!(&presentations.get(id).unwrap().display_label, label, "{id}");
        }
    }

    #[test]
    fn default_note_numbering_equals_no_numbering_and_any_setting_differs() {
        let numbering = |value: serde_json::Value| {
            SectionNoteNumbering::for_regions(&serde_json::from_value(value).unwrap())
        };
        assert!(SectionNoteNumbering::for_regions(&DocumentRegions::default()).is_empty());
        assert!(numbering(json!({"sections": [{"sectionId": "main"}]})).is_empty());
        assert!(
            numbering(json!({
                "noteSettings": {
                    "footnote": {"numFmt": "decimal", "numStart": 1, "numRestart": "continuous"},
                    "endnote": {"position": "docEnd"}
                },
                "sections": [{"sectionId": "first"}, {"sectionId": "second"}]
            }))
            .is_empty()
        );

        let settings = [
            json!({"footnote": {"numRestart": "eachSect"}}),
            json!({"footnote": {"numRestart": "eachPage"}}),
            json!({"footnote": {"numFmt": "lowerRoman"}}),
            json!({"footnote": {"numStart": 3}}),
            json!({"endnote": {"numFmt": "lowerRoman"}}),
        ];
        let numberings: Vec<_> = settings
            .iter()
            .map(|settings| {
                numbering(json!({
                    "noteSettings": settings,
                    "sections": [{"sectionId": "main"}]
                }))
            })
            .collect();
        for (index, numbering) in numberings.iter().enumerate() {
            assert!(!numbering.is_empty(), "{}", settings[index]);
            for other in &numberings[index + 1..] {
                assert_ne!(numbering, other, "{}", settings[index]);
            }
        }
        let per_section = numbering(json!({
            "sections": [
                {"sectionId": "first"},
                {"sectionId": "second", "noteSettings": {"footnote": {"numStart": 5}}}
            ]
        }));
        assert_eq!(per_section.len(), 2);
        assert_eq!(per_section[0], SectionNoteNumbering::default());
        assert_eq!(per_section[1].footnote.num_start, Some(5));
    }

    #[test]
    fn separator_widths_follow_page_geometry_while_columns_follow_the_caller() {
        let mut narrow = page(1, 0, Vec::new());
        narrow.size.w = 288.0;
        let wide = page(2, 0, Vec::new());
        let mut pages = layout(vec![narrow, wide]);
        let contents = vec![
            content(1, NoteKind::Footnote, 20.0),
            content(2, NoteKind::Footnote, 20.0),
        ];
        let page_map = [(1, vec![1]), (2, vec![2])].into_iter().collect();
        let regions = DocumentRegions {
            note_settings: NoteSettings {
                footnote_columns: Some(2),
                ..Default::default()
            },
            ..Default::default()
        };
        let mut heights = NoteSeparatorHeights {
            footnote: [(0, 48.0)].into_iter().collect(),
            ..Default::default()
        };
        assert_eq!(
            serde_json::to_value(&heights).unwrap(),
            json!({"footnote": {"0": 48.0}})
        );
        assert_eq!(
            heights.height_for_page(NoteKind::Footnote, &pages.pages[1]),
            48.0
        );
        heights.insert_for_width(NoteKind::Footnote, 0, 96.0, 48.0);
        heights.insert_for_width(NoteKind::Footnote, 0, 624.0, 16.0);
        let reserved =
            calculate_note_reserved_heights(&page_map, &contents, &pages.pages, &heights, &regions);
        assert_eq!(reserved.get(&1), Some(&68.0));
        assert_eq!(reserved.get(&2), Some(&36.0));
        attach_note_areas(&mut pages, &page_map, &contents, &heights, &regions);
        for (page, separator_height) in pages.pages.iter().zip([48.0, 16.0]) {
            let area = &page.note_areas.as_ref().unwrap()[0];
            assert_eq!(area.columns, Some(2));
            assert_eq!(area.height, Some(20.0 + separator_height));
            assert_eq!(
                area.separator.as_ref().unwrap().height,
                Some(separator_height)
            );
        }
    }

    #[test]
    fn stabilization_reenters_until_reservations_match_the_latest_layout() {
        let initial = layout(vec![page(1, 0, vec![paragraph_fragment(0.0, 10.0)])]);
        let shifted = layout(vec![
            page(1, 0, Vec::new()),
            page(2, 0, vec![paragraph_fragment(0.0, 10.0)]),
        ]);
        let refs = vec![NoteRefLocation {
            note_id: 1,
            note_kind: NoteKind::Footnote,
            pm_pos: 5.0,
            table_block_id: None,
            row_index: None,
        }];
        let contents = vec![content(1, NoteKind::Footnote, 20.0)];
        let mut passes = 0;
        let result = stabilize_note_layout(
            |_| {
                passes += 1;
                Ok(shifted.clone())
            },
            &refs,
            &contents,
            &NoteSeparatorHeights::default(),
            initial,
            &DocumentRegions::default(),
        )
        .unwrap();

        assert!(result.converged);
        assert_eq!(passes, 2);
        assert_eq!(result.reserved_heights.get(&2), Some(&32.0));
        assert_eq!(result.layout.pages[1].footnote_ids, Some(vec![1.0]));
    }

    #[test]
    fn alternating_reservations_keep_one_covering_every_page() {
        let on_first = layout(vec![
            page(1, 0, vec![paragraph_fragment(0.0, 10.0)]),
            page(2, 0, Vec::new()),
        ]);
        let on_second = layout(vec![
            page(1, 0, Vec::new()),
            page(2, 0, vec![paragraph_fragment(0.0, 10.0)]),
        ]);
        let refs = vec![NoteRefLocation {
            note_id: 1,
            note_kind: NoteKind::Footnote,
            pm_pos: 5.0,
            table_block_id: None,
            row_index: None,
        }];
        let contents = vec![content(1, NoteKind::Footnote, 20.0)];
        let result = stabilize_note_layout(
            |reserved| {
                Ok(if reserved.get(&1).is_some() {
                    on_second.clone()
                } else {
                    on_first.clone()
                })
            },
            &refs,
            &contents,
            &NoteSeparatorHeights::default(),
            on_first.clone(),
            &DocumentRegions::default(),
        )
        .unwrap();

        assert!(!result.converged);
        assert_eq!(result.reserved_heights.get(&1), Some(&32.0));
        assert_eq!(result.reserved_heights.get(&2), Some(&32.0));
        let required = calculate_note_reserved_heights(
            &result.page_note_map,
            &contents,
            &result.layout.pages,
            &NoteSeparatorHeights::default(),
            &DocumentRegions::default(),
        );
        assert_eq!(
            reservation_surplus_pages(&result.reserved_heights, &required),
            Some(vec![1])
        );
        assert_eq!(
            reservation_surplus_pages(&required, &result.reserved_heights),
            None
        );
    }

    #[test]
    fn settling_keeps_a_reservation_only_where_the_page_starts_as_before() {
        let reserved: OrderedMap<u32, f64> =
            [(1, 30.0), (2, 40.0), (3, 25.0)].into_iter().collect();
        let required: OrderedMap<u32, f64> =
            [(1, 10.0), (2, 15.0), (4, 20.0)].into_iter().collect();
        let previous = BTreeMap::from([(1, (Some(0), 0)), (2, (Some(9), 0)), (3, (Some(20), 0))]);
        let current = BTreeMap::from([
            (1, (Some(0), 0)),
            (2, (Some(12), 0)),
            (3, (Some(20), 0)),
            (4, (Some(31), 0)),
        ]);
        let rooms = BTreeMap::from([(1, 100.0), (2, 100.0), (3, 100.0), (4, 100.0)]);
        let settled = settle_reserved_heights(&reserved, &required, &previous, &current, &rooms);
        assert_eq!(settled.get(&1), Some(&30.0));
        assert_eq!(settled.get(&2), Some(&15.0));
        assert_eq!(settled.get(&3), Some(&25.0));
        assert_eq!(settled.get(&4), Some(&20.0));

        let short = BTreeMap::from([(1, 20.0), (2, 100.0), (3, 100.0), (4, 100.0)]);
        let settled = settle_reserved_heights(&reserved, &required, &previous, &current, &short);
        assert_eq!(settled.get(&1), Some(&10.0));
    }

    #[test]
    fn attaches_typed_beneath_text_note_area() {
        let mut output = layout(vec![page(1, 0, vec![paragraph_fragment(0.0, 10.0)])]);
        let map = [(1, vec![1])].into_iter().collect();
        let contents = vec![content(1, NoteKind::Footnote, 20.0)];
        let regions = DocumentRegions {
            sections: vec![RegionSection {
                note_settings: NoteSettings {
                    footnote: NoteProperties {
                        position: Some("beneathText".to_owned()),
                        ..Default::default()
                    },
                    ..Default::default()
                },
                ..Default::default()
            }],
            ..Default::default()
        };

        attach_note_areas(
            &mut output,
            &map,
            &contents,
            &NoteSeparatorHeights::default(),
            &regions,
        );
        let area = &output.pages[0].note_areas.as_ref().unwrap()[0];
        assert_eq!(area.placement.as_deref(), Some("beneathText"));
        assert_eq!(area.y, Some(116.0));
        assert_eq!(area.height, Some(32.0));
    }

    #[test]
    fn bottom_notes_clear_a_detached_footer_band_and_reserve_the_skipped_space() {
        let mut original = page(1, 0, Vec::new());
        original.size.h = 500.0;
        let mut paginator = crate::page_flow::Paginator::new(
            original.size.clone(),
            original.margins.clone(),
            serde_json::from_value(json!({"count": 1, "gap": 0})).unwrap(),
            Some([("1".to_owned(), 154.0)].into_iter().collect()),
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![crate::types::SectionPageFloatBands {
            default: vec![PageFloatBand {
                top: 200.0,
                bottom: 300.0,
                odd_page: None,
            }],
            ..Default::default()
        }]);
        let idx = paginator.get_current();
        assert_eq!(paginator.state(idx).content_limit, 46.0);
        let mut output = layout(paginator.pages);
        let map = [(1, vec![1])].into_iter().collect();
        attach_note_areas(
            &mut output,
            &map,
            &[content(1, NoteKind::Footnote, 142.0)],
            &NoteSeparatorHeights::default(),
            &DocumentRegions::default(),
        );
        let page = &output.pages[0];
        let area = &page.note_areas.as_ref().unwrap()[0];
        assert_eq!(area.y, Some(46.0));
        assert_eq!(area.height, Some(154.0));
        assert_eq!(page.footnote_reserved_height, Some(358.0));
        assert!(page.float_bands.iter().all(|band| {
            area.y.unwrap() + area.height.unwrap() <= band.top || area.y.unwrap() >= band.bottom
        }));
    }

    #[test]
    fn body_text_stays_above_notes_and_the_skipped_footer_gap() {
        let mut input: crate::types::Input = serde_json::from_value(json!({
            "measured": [{
                "block": {"kind": "paragraph", "id": "body",
                          "runs": [{"kind": "text", "text": "Body"}]},
                "measure": {"kind": "paragraph", "totalHeight": 140,
                            "lines": vec![json!({
                                "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 4,
                                "width": 40, "ascent": 15, "descent": 5, "lineHeight": 20
                            }); 7]}
            }],
            "options": {
                "pageSize": {"w": 500, "h": 700},
                "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96},
                "footnoteReservedHeights": {"1": 154},
                "sectionPageFloatBands": [{"default": [{"top": 400, "bottom": 500}]}]
            }
        }))
        .unwrap();
        let mut output = crate::place::layout_document(&mut input).unwrap();
        let map = [(1, vec![1])].into_iter().collect();
        attach_note_areas(
            &mut output,
            &map,
            &[content(1, NoteKind::Footnote, 142.0)],
            &NoteSeparatorHeights::default(),
            &DocumentRegions::default(),
        );
        assert_eq!(output.pages.len(), 1);
        let page = &output.pages[0];
        let area = &page.note_areas.as_ref().unwrap()[0];
        assert_eq!(area.y, Some(246.0));
        assert_eq!(page.footnote_reserved_height, Some(358.0));
        assert!(
            page.fragments
                .iter()
                .all(|fragment| fragment_bottom(fragment) <= area.y.unwrap())
        );
        assert!(area.y.unwrap() + area.height.unwrap() <= 400.0);
    }

    #[test]
    fn note_clearance_walks_up_a_band_chain_and_keeps_touching_edges_clear() {
        let band = |top, bottom| PageFloatBand {
            top,
            bottom,
            odd_page: None,
        };
        let bands = [band(200.0, 300.0), band(310.0, 320.0)];
        assert_eq!(note_area_bottom(404.0, 154.0, &bands), 200.0);
        assert_eq!(note_area_bottom(404.0, 84.0, &bands), 404.0);
        assert_eq!(note_area_bottom(404.0, 154.0, &[]), 404.0);
    }

    #[test]
    fn beneath_text_notes_clear_bands_without_overlapping_bottom_notes() {
        let mut output = layout(vec![page(1, 0, vec![paragraph_fragment(0.0, 10.0)])]);
        output.pages[0].size.h = 500.0;
        output.pages[0].float_bands = vec![PageFloatBand {
            top: 120.0,
            bottom: 200.0,
            odd_page: None,
        }];
        let map = [(1, vec![1, -2])].into_iter().collect();
        let contents = [
            content(1, NoteKind::Footnote, 20.0),
            content(1, NoteKind::Endnote, 20.0),
        ];
        let regions = DocumentRegions {
            note_settings: NoteSettings {
                footnote: NoteProperties {
                    position: Some("beneathText".to_owned()),
                    ..Default::default()
                },
                ..Default::default()
            },
            ..Default::default()
        };
        attach_note_areas(
            &mut output,
            &map,
            &contents,
            &NoteSeparatorHeights::default(),
            &regions,
        );
        let areas = output.pages[0].note_areas.as_ref().unwrap();
        assert_eq!(areas[0].y, Some(372.0));
        assert_eq!(areas[1].y, Some(340.0));
        assert_eq!(
            areas[1].y.unwrap() + areas[1].height.unwrap(),
            areas[0].y.unwrap()
        );
    }

    #[test]
    fn presentation_uses_note_font_and_label() {
        let mut blocks = vec![block(json!({
            "kind": "paragraph",
            "id": "fn",
            "runs": [{"kind": "text", "text": "note", "fontFamily": "Cambria"}]
        }))];

        apply_note_presentation(&mut blocks, 3, "III");
        let LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph expected");
        };
        let Run::Text(marker) = &paragraph.runs[0] else {
            panic!("text expected");
        };
        assert_eq!(marker.text, "III  ");
        assert_eq!(marker.fmt.font_family.as_deref(), Some("Cambria"));
        assert_eq!(marker.fmt.superscript, Some(true));
    }

    /// Reference implementation of [`map_note_anchors_to_pages`]: every page scanned for each reference.
    pub(super) fn anchors_by_scan(
        pages: &[Page],
        refs: &[NoteRefLocation],
    ) -> OrderedMap<u32, Vec<i64>> {
        let mut result = OrderedMap::new();
        for reference in refs {
            if let Some(page) = pages.iter().find(|page| {
                page.fragments
                    .iter()
                    .any(|fragment| fragment_matches_ref(fragment, reference))
            }) {
                append_unique(&mut result, page.number, reference.map_id());
            }
        }
        result
    }

    /// Reference implementation of [`AnchorPages::page`]: the page of the first anchor entry holding
    /// `map_id`, found by scanning the entries and the pages.
    pub(super) fn page_by_scan<'a>(
        pages: &'a [Page],
        anchors: &OrderedMap<u32, Vec<i64>>,
        map_id: i64,
    ) -> Option<&'a Page> {
        let page_number = anchors
            .iter()
            .find(|(_, ids)| ids.contains(&map_id))
            .map(|(page_number, _)| *page_number)?;
        pages.iter().find(|page| page.number == page_number)
    }

    /// Reference implementation of [`map_notes_to_pages`], built on the scans above.
    fn notes_to_pages_by_scan(
        pages: &[Page],
        refs: &[NoteRefLocation],
        regions: &DocumentRegions,
    ) -> Vec<(u32, Vec<i64>)> {
        let anchors = anchors_by_scan(pages, refs);
        let mut result = OrderedMap::new();
        for reference in refs {
            let map_id = reference.map_id();
            let Some(anchor_page) = page_by_scan(pages, &anchors, map_id) else {
                continue;
            };
            if crate::endnote_flow::flows_with_body(
                reference.note_kind,
                regions,
                anchor_page.region_section_index,
            ) {
                continue;
            }
            let properties = regions.note_properties(
                anchor_page.region_section_index,
                reference.note_kind.as_str(),
            );
            let default_position = match reference.note_kind {
                NoteKind::Footnote => "pageBottom",
                NoteKind::Endnote => "docEnd",
            };
            let target = match properties.position.as_deref().unwrap_or(default_position) {
                "docEnd" => pages.last().unwrap_or(anchor_page),
                "sectEnd" => pages
                    .iter()
                    .rev()
                    .find(|page| page.region_section_index == anchor_page.region_section_index)
                    .unwrap_or(anchor_page),
                _ => anchor_page,
            };
            append_unique(&mut result, target.number, map_id);
        }
        result.entries
    }

    fn presentations_by_scan(
        pages: &[Page],
        refs: &[NoteRefLocation],
        regions: &DocumentRegions,
    ) -> OrderedMap<i64, NotePresentation> {
        let anchors = anchors_by_scan(pages, refs);
        let mut result = OrderedMap::new();
        let mut counters = NoteCounters::default();
        for reference in refs {
            let map_id = reference.map_id();
            if result.get(&map_id).is_some() {
                continue;
            }
            let Some(page) = page_by_scan(pages, &anchors, map_id) else {
                continue;
            };
            let properties =
                regions.note_properties(page.region_section_index, reference.note_kind.as_str());
            let section = page
                .section_id
                .clone()
                .unwrap_or_else(|| page.region_section_index.to_string());
            let (display_number, display_label) = counters.next(
                reference.note_kind,
                &properties,
                &section,
                Some(page.number),
            );
            result.set(
                map_id,
                NotePresentation {
                    display_number,
                    display_label,
                    anchor: NoteAnchor {
                        doc_start: Some(reference.pm_pos),
                        doc_end: Some(reference.pm_pos + 1.0),
                    },
                },
            );
        }
        result
    }

    pub(super) fn table_rows(id: &str, pm: (f64, f64), rows: (usize, usize)) -> Fragment {
        Fragment::Table(TableFragment {
            block_id: BlockId::Str(id.to_owned()),
            x: 96.0,
            y: 96.0,
            width: 624.0,
            pm_start: Some(pm.0),
            pm_end: Some(pm.1),
            row_start: rows.0,
            row_end: rows.1,
            height: 40.0,
            is_floating: None,
            carried_from_prev: None,
            carried_to_next: None,
            header_row_count: None,
            clip_top: None,
            clip_bottom: None,
            cell_clips: None,
        })
    }

    pub(super) fn text_ref(note_id: i64, note_kind: NoteKind, pm_pos: f64) -> NoteRefLocation {
        NoteRefLocation {
            note_id,
            note_kind,
            pm_pos,
            table_block_id: None,
            row_index: None,
        }
    }

    pub(super) fn row_ref(note_id: i64, pm_pos: f64, table: &str, row: usize) -> NoteRefLocation {
        NoteRefLocation {
            note_id,
            note_kind: NoteKind::Footnote,
            pm_pos,
            table_block_id: Some(BlockId::Str(table.to_owned())),
            row_index: Some(row),
        }
    }

    #[test]
    fn note_anchors_land_on_the_first_page_a_scan_of_every_page_finds() {
        // Paragraphs split over pages, ranges that overlap and nest, a table split by rows
        // whose range also holds text references, fragments without or with negative ranges,
        // repeated and unanchored references, references out of document order.
        let pages = vec![
            page(
                1,
                0,
                vec![
                    paragraph_fragment(0.0, 10.0),
                    paragraph_fragment(10.0, 30.0),
                    paragraph_fragment(4.0, 6.0),
                ],
            ),
            page(
                2,
                0,
                vec![
                    paragraph_fragment(20.0, 40.0),
                    Fragment::Reserved(crate::types::ReservedFragment {
                        block_id: BlockId::Str("r".to_owned()),
                        x: 96.0,
                        y: 96.0,
                        width: 624.0,
                        height: 20.0,
                    }),
                    table_rows("t1", (40.0, 80.0), (0, 2)),
                ],
            ),
            page(
                3,
                0,
                vec![
                    table_rows("t1", (40.0, 80.0), (2, 4)),
                    paragraph_fragment(-5.0, 90.0),
                    paragraph_fragment(80.0, 90.0),
                ],
            ),
            page(4, 0, Vec::new()),
            page(
                5,
                0,
                vec![
                    paragraph_fragment(90.0, 100.0),
                    table_rows("t2", (100.0, 120.0), (0, 1)),
                ],
            ),
        ];
        let refs = vec![
            text_ref(1, NoteKind::Footnote, 25.0),
            text_ref(2, NoteKind::Footnote, 5.0),
            text_ref(3, NoteKind::Endnote, 35.0),
            row_ref(4, 60.0, "t1", 3),
            row_ref(5, 50.0, "t1", 1),
            text_ref(6, NoteKind::Footnote, 50.0),
            text_ref(7, NoteKind::Footnote, 85.0),
            text_ref(1, NoteKind::Footnote, 95.0),
            text_ref(8, NoteKind::Footnote, 130.0),
            text_ref(9, NoteKind::Footnote, -1.0),
            text_ref(10, NoteKind::Footnote, f64::NAN),
            row_ref(11, 110.0, "t2", 0),
            row_ref(12, 110.0, "t2", 5),
            row_ref(13, 110.0, "t3", 0),
            text_ref(14, NoteKind::Footnote, 0.0),
            text_ref(15, NoteKind::Footnote, -0.0),
            text_ref(16, NoteKind::Footnote, 10.0),
            text_ref(17, NoteKind::Endnote, 100.0),
        ];
        let mapped = map_note_anchors_to_pages(&pages, &refs);
        assert_eq!(mapped, anchors_by_scan(&pages, &refs));
        let sections = DocumentRegions {
            note_settings: NoteSettings {
                footnote: NoteProperties {
                    position: Some("sectEnd".to_owned()),
                    ..Default::default()
                },
                ..Default::default()
            },
            ..Default::default()
        };
        // the pages a note shows on and is numbered on, for every placement of the notes
        let same_pages = |refs: &[NoteRefLocation], label: &str| {
            let anchor_bits = |anchor: &NoteAnchor| {
                (
                    anchor.doc_start.map(f64::to_bits),
                    anchor.doc_end.map(f64::to_bits),
                )
            };
            for regions in [&DocumentRegions::default(), &sections] {
                assert_eq!(
                    map_notes_to_pages(&pages, refs, regions).entries,
                    notes_to_pages_by_scan(&pages, refs, regions),
                    "{label}"
                );
                let actual = build_note_presentations(refs, &pages, regions);
                let expected = presentations_by_scan(&pages, refs, regions);
                assert_eq!(actual, expected, "{label}");
                for ((id, actual), (_, expected)) in actual.iter().zip(expected.iter()) {
                    assert_eq!(
                        anchor_bits(&actual.anchor),
                        anchor_bits(&expected.anchor),
                        "{label}, note {id}"
                    );
                }
            }
        };
        same_pages(&refs, "all references");
        let expected: OrderedMap<u32, Vec<i64>> = [
            (1, vec![1, 2, 14, 15, 16]),
            (2, vec![-4, 5, 6]),
            (3, vec![4, 7]),
            (5, vec![1, 11, -18]),
        ]
        .into_iter()
        .collect();
        assert_eq!(mapped, expected);
        // every prefix and every rotation of the references agrees as well
        for count in 0..refs.len() {
            assert_eq!(
                map_note_anchors_to_pages(&pages, &refs[..count]),
                anchors_by_scan(&pages, &refs[..count]),
                "first {count} references"
            );
            let mut rotated = refs.clone();
            rotated.rotate_left(count);
            assert_eq!(
                map_note_anchors_to_pages(&pages, &rotated),
                anchors_by_scan(&pages, &rotated),
                "references rotated by {count}"
            );
            same_pages(&rotated, &format!("references rotated by {count}"));
        }
    }

    #[test]
    fn note_anchors_check_each_reference_once_however_many_pages_come_before_it() {
        // 200 pages of 20 paragraphs, a note reference in every tenth paragraph
        let pages: Vec<Page> = (0..200)
            .map(|page_index| {
                let fragments = (0..20)
                    .map(|line| {
                        let start = f64::from(page_index * 20 + line) * 10.0;
                        paragraph_fragment(start, start + 10.0)
                    })
                    .collect();
                page(page_index + 1, 0, fragments)
            })
            .collect();
        let refs: Vec<_> = (0..400)
            .map(|note| text_ref(note + 1, NoteKind::Footnote, note as f64 * 100.0 + 5.0))
            .collect();
        ANCHOR_CHECKS.with(|checks| checks.set(0));
        let mapped = map_note_anchors_to_pages(&pages, &refs);
        let checks = ANCHOR_CHECKS.with(std::cell::Cell::get);
        assert_eq!(mapped.iter().map(|(_, ids)| ids.len()).sum::<usize>(), 400);
        assert_eq!(mapped.get(&200), Some(&vec![399, 400]));
        assert_eq!(
            checks, 400,
            "fragment checks for 400 references over 4000 fragments"
        );

        // placing and numbering the notes looks each up once more, not along the pages
        ANCHOR_CHECKS.with(|checks| checks.set(0));
        let placed = map_notes_to_pages(&pages, &refs, &DocumentRegions::default());
        let presented = build_note_presentations(&refs, &pages, &DocumentRegions::default());
        let checks = ANCHOR_CHECKS.with(std::cell::Cell::get);
        assert_eq!(placed, mapped);
        assert_eq!(presented.iter().count(), 400);
        assert_eq!(
            checks,
            2 * (400 + 400),
            "checks and lookups placing and numbering 400 notes"
        );
    }

    #[test]
    fn note_items_carry_blocks_and_measures_as_their_json_reads_back() {
        let mut note = content(7, NoteKind::Footnote, 0.0);
        note.blocks = vec![block(json!({
            "kind": "paragraph",
            "id": "fn-7",
            "pmStart": 3,
            "pmEnd": 41,
            "attrs": {"spacing": {"before": 1.0 / 3.0, "line": 1.15}, "indent": {"left": 0.1}},
            "runs": [
                {"kind": "text", "text": "A note \u{2153} wide", "fontSize": 7.333_333, "fontFamily": "Cambria"},
                {"kind": "tab"},
                {"kind": "text", "text": "tail", "pmStart": 9, "pmEnd": 13}
            ]
        }))];
        apply_note_presentation(&mut note.blocks, 7, "vii");
        note.measures = crate::measure_blocks::measure_blocks_without_table_compat_shift(
            &mut note.blocks,
            123.456,
            &crate::measure_blocks::MeasurementConfig::default(),
        )
        .unwrap();
        let read_back = |value: String| serde_json::from_str::<serde_json::Value>(&value).unwrap();
        let item = note_item(&note);
        assert_eq!(
            item.blocks.unwrap(),
            note.blocks
                .iter()
                .map(|block| read_back(serde_json::to_string(block).unwrap()))
                .collect::<Vec<_>>()
        );
        assert_eq!(
            item.measures.unwrap(),
            note.measures
                .iter()
                .map(|measure| read_back(serde_json::to_string(measure).unwrap()))
                .collect::<Vec<_>>()
        );
    }
}
