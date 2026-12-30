//! Page and column flow state: where the pen is, what room is left, and when
//! to open the next column or page.
//!
//! [`Paginator`] owns the growing `pages` output and one [`FlowState`] per page
//! created; the last state is the current one. No page exists until something
//! asks for the current state, so an empty document produces no pages. Page
//! numbers run `start_page_number + pages.len()`.
//!
//! Vertical room is `content_limit - pen_y`. `content_limit` is the content
//! bottom already reduced by the page's footnote reservation, so reserved note
//! space is simply invisible to body flow. [`Paginator::ensure_fits`] walks to
//! the next column, then the next page, until the height fits; a fragment
//! taller than a whole column is placed with overflow — after moving off a
//! partly used column — rather than looping forever.
//!
//! Word collapses adjacent vertical spacing to the larger of the two instead of
//! summing, so [`Paginator::add_fragment`] takes `max(space_before,
//! deferred_spacing)` and leaves `space_after` deferred for the next fragment.
//! Word spends that collapsed gap from the bottom up: the previous fragment's
//! `space_after` sits below it and only the remainder, `max(0, space_before -
//! space_after)`, sits above the next one. A break discards whatever was below
//! it, so `leading_spacing_spent` carries the discarded `space_after` onto the
//! new page or column and an automatic break spends everything.
//!
//! Columns live in a *region* starting at `column_region_top`. A new page
//! resets that to the content top; [`Paginator::update_columns`] sets it to the
//! deepest column and returns to column zero, so a continuous section break stacks
//! its new column band below content already on the page. Geometry that cannot
//! change mid-sheet is deferred until the next page.

use std::collections::hash_map::DefaultHasher;
use std::hash::{Hash, Hasher};
use std::sync::Arc;

use crate::LayoutError;
use crate::types::{
    BlockId, ColumnLayout, Fragment, Page, PageFloatBand, PageMargins, ParagraphFragment,
    SectionBreakType, SectionPageFloatBands, SectionPageMargins, Size, TypesetRow,
};

#[derive(Debug, Clone, Default)]
pub struct SharedPageFloatBands {
    sections: Arc<[SectionPageFloatBands]>,
    fingerprint: u64,
}

impl PartialEq for SharedPageFloatBands {
    fn eq(&self, other: &Self) -> bool {
        self.fingerprint == other.fingerprint
            && (Arc::ptr_eq(&self.sections, &other.sections) || self.sections == other.sections)
    }
}

/// Complete page-to-page geometry needed to restart placement at a clean
/// page boundary. Cursor/spacing state is intentionally absent: checkpoints
/// are captured only at column zero on a pristine page, where both are fixed
/// by the page geometry.
#[derive(Debug, Clone, PartialEq)]
pub struct PageFlowGeometry {
    pub leading_spacing_spent: f64,
    pub numbering_parity_offset: bool,
    pub page_size: Size,
    pub margins: PageMargins,
    pub columns: ColumnLayout,
    pub pending_page_size: Option<Size>,
    pub pending_margins: Option<PageMargins>,
    pub pending_columns: Option<ColumnLayout>,
    pub(crate) section_break_type: Option<SectionBreakType>,
    /// Whether the section in force already opened a page before this one.
    pub section_started: bool,
    /// Whether the displayed number this page would continue from the page
    /// before it differs in parity from its physical one.
    pub continued_parity_offset: bool,
    pub section_page_float_bands: SharedPageFloatBands,
    pub footnote_reserved_heights: Option<Arc<std::collections::BTreeMap<String, f64>>>,
    pub(crate) has_note_refs: bool,
    /// Whether placement ran column balancing for this section, even on an earlier page.
    pub(crate) balanced_section: bool,
    /// Whether this page opened a column region that placement balances.
    pub balanced_region: bool,
    /// Whether the continuous section in force frames its text horizontally,
    /// which depends on the sections before it.
    pub(crate) continuous_horizontal_frame: bool,
    pub(crate) document_has_notes: Option<bool>,
}

/// Current state of a page being laid out.
#[derive(Debug, Clone)]
pub struct FlowState {
    pub page_index: usize,
    /// Current Y position (cursor) from page top.
    pub pen_y: f64,
    /// Current column index (0-based).
    pub column_index: usize,
    /// Top margin of content area.
    pub content_top: f64,
    /// Bottom boundary of content area (minus any footnote reservation).
    pub content_limit: f64,
    /// Accumulated trailing spacing (space after previous block).
    pub deferred_spacing: f64,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct OpeningFragmentGeometry {
    size: Size,
    margins: PageMargins,
    active_margins: PageMargins,
    body_margins: PageMargins,
    body_anchor_margins: PageMargins,
    content_width: f64,
    column_width: f64,
    columns: Option<ColumnLayout>,
    float_bands: Vec<PageFloatBand>,
    footnote_reserved_height: Option<f64>,
}

impl OpeningFragmentGeometry {
    fn capture(paginator: &Paginator, idx: usize) -> Self {
        let page = &paginator.pages[paginator.states[idx].page_index];
        Self {
            size: page.size.clone(),
            margins: page.margins.clone(),
            active_margins: paginator.margins.clone(),
            body_margins: page.body_margins.as_ref().unwrap_or(&page.margins).clone(),
            body_anchor_margins: page
                .body_anchor_margins
                .as_ref()
                .unwrap_or(&page.margins)
                .clone(),
            content_width: paginator.get_content_width(),
            column_width: paginator.get_column_width(paginator.states[idx].column_index),
            columns: page.columns.clone(),
            float_bands: page.float_bands.clone(),
            footnote_reserved_height: page.footnote_reserved_height,
        }
    }

    fn matches(&self, paginator: &Paginator, idx: usize) -> bool {
        let page = &paginator.pages[paginator.states[idx].page_index];
        self.size == page.size
            && self.margins == page.margins
            && self.active_margins == paginator.margins
            && &self.body_margins == page.body_margins.as_ref().unwrap_or(&page.margins)
            && &self.body_anchor_margins
                == page.body_anchor_margins.as_ref().unwrap_or(&page.margins)
            && self.content_width == paginator.get_content_width()
            && self.column_width == paginator.get_column_width(paginator.states[idx].column_index)
            && self.columns == page.columns
            && self.float_bands == page.float_bands
            && self.footnote_reserved_height == page.footnote_reserved_height
    }
}

/// Splits the content width evenly after subtracting the inter-column gaps.
fn calculate_column_width(
    page_width: f64,
    left_margin: f64,
    right_margin: f64,
    columns: &ColumnLayout,
) -> f64 {
    let content_width = page_width - left_margin - right_margin;
    let total_gaps = (columns.count - 1.0) * columns.gap;
    (content_width - total_gaps) / columns.count
}

pub(crate) fn unequal_column_rectangles(
    content_width: f64,
    count: usize,
    gap: f64,
    columns: impl Iterator<Item = (Option<f64>, Option<f64>)>,
) -> Vec<(f64, f64)> {
    let count = count.clamp(1, crate::types::MAX_COLUMNS);
    let mut widths = vec![0.0; count];
    let mut gaps = vec![if gap.is_finite() { gap.max(0.0) } else { 0.0 }; count];
    for (index, (width, space)) in columns.take(count).enumerate() {
        widths[index] = width
            .filter(|value| value.is_finite() && *value > 0.0)
            .unwrap_or(0.0);
        if let Some(space) = space.filter(|value| value.is_finite() && *value >= 0.0) {
            gaps[index] = space;
        }
    }
    let mut gap_total: f64 = gaps.iter().take(count.saturating_sub(1)).sum();
    if gap_total > content_width {
        for gap in &mut gaps {
            *gap *= content_width / gap_total;
        }
        gap_total = content_width;
    }
    let known_total: f64 = widths.iter().sum();
    let missing = widths.iter().filter(|width| **width <= 0.0).count();
    let fallback = if missing > 0 {
        (content_width - gap_total - known_total).max(0.0) / missing as f64
    } else {
        0.0
    };
    for width in &mut widths {
        if *width <= 0.0 {
            *width = fallback;
        }
    }
    let widths_total: f64 = widths.iter().sum();
    if widths_total + gap_total > content_width && widths_total > 0.0 {
        let scale = (content_width - gap_total).max(0.0) / widths_total;
        for width in &mut widths {
            *width *= scale;
        }
    }
    let mut x = 0.0;
    widths
        .into_iter()
        .zip(gaps)
        .map(|(width, gap)| {
            let rectangle = (x, width);
            x += width + gap;
            rectangle
        })
        .collect()
}

pub(crate) fn column_rectangle_at(
    page_width: f64,
    left_margin: f64,
    right_margin: f64,
    columns: &ColumnLayout,
    column_index: usize,
) -> (f64, f64) {
    if columns.count > 1.0 && columns.equal_width == Some(false) {
        let rectangles = unequal_column_rectangles(
            (page_width - left_margin - right_margin).max(0.0),
            columns.count as usize,
            columns.gap,
            columns
                .columns
                .iter()
                .flatten()
                .map(|col| (col.width, col.space)),
        );
        let (x, width) = rectangles[column_index.min(rectangles.len() - 1)];
        return (left_margin + x, width);
    }
    let width = calculate_column_width(page_width, left_margin, right_margin, columns);
    (
        left_margin + column_index as f64 * (width + columns.gap),
        width,
    )
}

fn column_width_at(
    page_width: f64,
    left_margin: f64,
    right_margin: f64,
    columns: &ColumnLayout,
    column_index: usize,
) -> f64 {
    column_rectangle_at(page_width, left_margin, right_margin, columns, column_index).1
}

fn column_x_at(
    page_width: f64,
    left_margin: f64,
    right_margin: f64,
    columns: &ColumnLayout,
    column_index: usize,
) -> f64 {
    column_rectangle_at(page_width, left_margin, right_margin, columns, column_index).0
}

/// The tallest stretch between `top` and `limit` that `bands` (sorted by top)
/// leave free.
fn band_free_capacity(mut top: f64, limit: f64, bands: &[PageFloatBand]) -> f64 {
    let mut capacity = f64::NEG_INFINITY;
    for band in bands {
        if band.bottom <= top || band.top >= limit {
            continue;
        }
        capacity = capacity.max(band.top.min(limit) - top);
        top = top.max(band.bottom);
    }
    capacity.max(limit - top)
}

pub(crate) fn effective_margins(margins: PageMargins) -> PageMargins {
    PageMargins {
        top: margins.top.abs(),
        bottom: margins.bottom.abs(),
        ..margins
    }
}

pub(crate) fn normalize_page_float_bands(mut bands: Vec<PageFloatBand>) -> Vec<PageFloatBand> {
    bands.retain(|band| band.top < band.bottom);
    bands.sort_by(|a, b| a.top.total_cmp(&b.top));
    let mut merged: Vec<PageFloatBand> = Vec::with_capacity(bands.len());
    for mut band in bands {
        band.odd_page = None;
        if let Some(last) = merged.last_mut().filter(|last| band.top <= last.bottom) {
            last.bottom = last.bottom.max(band.bottom);
        } else {
            merged.push(band);
        }
    }
    merged
}

fn overlaps_band(bands: &[PageFloatBand], top: f64, bottom: f64) -> bool {
    let first = bands.partition_point(|band| band.bottom <= top);
    bands
        .get(first)
        .is_some_and(|band| band.top < bottom && band.bottom > top)
}

pub(crate) fn exclude_bands(
    marks: &mut [bool],
    mut y: f64,
    lines: &[TypesetRow],
    bands: &[PageFloatBand],
) {
    if bands.is_empty() {
        return;
    }
    for (mark, line) in marks.iter_mut().zip(lines) {
        let top = y + line.float_skip_before.unwrap_or(0.0);
        y = top + line.line_height;
        *mark &= !overlaps_band(bands, top, y);
    }
}

/// The page/column cursor and the pages it has produced so far.
pub struct Paginator {
    /// Leading spacing already accounted for below the break the cursor just
    /// crossed; `f64::INFINITY` for a break that spends all of it.
    leading_spacing_spent: f64,
    /// `leading_spacing_spent` as of the current page's first fragment. Field
    /// resets to 0 once the fragment lands, so checkpoints taken after it are
    /// recorded against this preserved value.
    page_start_spacing_spent: f64,
    /// The column the current page's first fragment landed in.
    page_start_column: usize,
    numbering_parity_offset: bool,
    pub pages: Vec<Page>,
    pub(crate) fragment_column_widths: Option<Vec<(BlockId, f64)>>,
    states: Vec<FlowState>,
    section_mark_counts: Vec<usize>,
    page_size: Size,
    margins: PageMargins,
    columns: ColumnLayout,
    opening_margins: Vec<PageMargins>,
    opening_columns: Vec<ColumnLayout>,
    pub(crate) continuous_horizontal_frame: bool,
    pub(crate) document_has_notes: Option<bool>,
    pending_page_size: Option<Size>,
    pending_margins: Option<PageMargins>,
    pending_columns: Option<ColumnLayout>,
    column_width: f64,
    column_region_top: f64,
    column_region_bottom: f64,
    footnote_reserved_heights: Option<Arc<std::collections::BTreeMap<String, f64>>>,
    pub(crate) has_note_refs: bool,
    start_page_number: u32,
    section_index: usize,
    pub(crate) section_break_type: Option<SectionBreakType>,
    region_section_indices: Vec<usize>,
    section_page_margins: Vec<SectionPageMargins>,
    physical_section_page_margins: Vec<SectionPageMargins>,
    section_page_float_bands: SharedPageFloatBands,
    column_capacities: Vec<Option<f64>>,
    /// Whether the section in force has opened a page yet.
    section_started: bool,
    /// Per state, whether its page is the first of its section.
    opens_section: Vec<bool>,
    /// Whether the current page's displayed number differs in parity from
    /// its physical one, which selects its even band.
    displayed_parity_offset: bool,
    /// [`Self::displayed_parity_offset`] had the current page continued the
    /// previous page's numbering.
    continued_parity_offset: bool,
    /// The page whose column region placement balanced; on a resumed
    /// paginator, the checkpoint's page until placement balances it again.
    balanced_page: Option<usize>,
    balanced_section: bool,
    /// A resumed checkpoint's deferred geometry, which applies from the page
    /// after the checkpoint's own.
    resumed_pending: Option<(Option<Size>, Option<PageMargins>, Option<ColumnLayout>)>,
}

fn fit_request(height: f64, trailing: f64) -> (f64, f64) {
    let height = if height.is_finite() && height > 0.0 {
        height
    } else {
        0.0
    };
    (height, trailing.max(0.0).min(height))
}

impl Paginator {
    /// Constructs a paginator with the initial section geometry.
    pub fn new(
        page_size: Size,
        margins: PageMargins,
        columns: ColumnLayout,
        footnote_reserved_heights: Option<std::collections::BTreeMap<String, f64>>,
    ) -> Result<Self, LayoutError> {
        let columns = columns.clamped();
        let margins = effective_margins(margins);
        let content_height = (page_size.h - margins.bottom) - margins.top;
        if content_height <= 0.0 {
            return Err(LayoutError::Invalid(
                "Paginator: page size and margins yield no content area".into(),
            ));
        }
        let column_width =
            calculate_column_width(page_size.w, margins.left, margins.right, &columns);
        let column_region_top = margins.top;
        Ok(Paginator {
            leading_spacing_spent: 0.0,
            page_start_spacing_spent: 0.0,
            page_start_column: 0,
            numbering_parity_offset: false,
            pages: Vec::new(),
            fragment_column_widths: None,
            states: Vec::new(),
            section_mark_counts: Vec::new(),
            page_size,
            margins,
            columns,
            opening_margins: Vec::new(),
            opening_columns: Vec::new(),
            continuous_horizontal_frame: false,
            document_has_notes: None,
            pending_page_size: None,
            pending_margins: None,
            pending_columns: None,
            column_width,
            column_region_top,
            column_region_bottom: column_region_top,
            footnote_reserved_heights: footnote_reserved_heights.map(Arc::new),
            has_note_refs: false,
            start_page_number: 1,
            section_index: 0,
            section_break_type: None,
            region_section_indices: Vec::new(),
            section_page_margins: Vec::new(),
            physical_section_page_margins: Vec::new(),
            section_page_float_bands: SharedPageFloatBands::default(),
            column_capacities: Vec::new(),
            section_started: false,
            opens_section: Vec::new(),
            displayed_parity_offset: false,
            continued_parity_offset: false,
            balanced_page: None,
            balanced_section: false,
            resumed_pending: None,
        })
    }

    /// The margins of the pages that show a first-page or even-page band,
    /// per section; see [`SectionPageMargins`].
    pub fn set_section_page_margins(&mut self, margins: Vec<SectionPageMargins>) {
        self.section_page_margins = margins;
    }

    pub(crate) fn set_physical_section_page_margins(&mut self, margins: Vec<SectionPageMargins>) {
        self.physical_section_page_margins = margins;
    }

    pub(crate) fn set_region_section_indices(&mut self, indices: Vec<usize>) {
        self.region_section_indices = indices;
    }

    fn region_section_index(&self) -> usize {
        self.region_section_indices
            .get(self.section_index)
            .copied()
            .unwrap_or(self.section_index)
    }

    pub fn set_section_page_float_bands(&mut self, mut bands: Vec<SectionPageFloatBands>) {
        for section in &mut bands {
            for variant in std::iter::once(&mut section.default)
                .chain(section.first.iter_mut())
                .chain(section.even.iter_mut())
            {
                variant.retain(|band| {
                    band.top.is_finite() && band.bottom.is_finite() && band.top < band.bottom
                });
                variant.sort_by(|a, b| a.top.total_cmp(&b.top));
            }
        }
        let fingerprint = if bands.is_empty() {
            0
        } else {
            let mut hasher = DefaultHasher::new();
            serde_json::to_value(&bands)
                .expect("float bands serialize")
                .hash(&mut hasher);
            hasher.finish()
        };
        self.section_page_float_bands = SharedPageFloatBands {
            sections: bands.into(),
            fingerprint,
        };
    }

    /// Restore a paginator at a clean page start. The first lazily-created
    /// page uses `start_page_number`; no prefix pages are copied into this
    /// instance, so callers can splice the resulting suffix onto retained
    /// pages without walking them again.
    pub fn resume(
        geometry: &PageFlowGeometry,
        start_page_number: u32,
        footnote_reserved_heights: Option<std::collections::BTreeMap<String, f64>>,
    ) -> Result<Self, LayoutError> {
        Self::resume_in_section(geometry, start_page_number, 0, footnote_reserved_heights)
    }

    /// [`Paginator::resume`] with section `section_index` already in force.
    pub fn resume_in_section(
        geometry: &PageFlowGeometry,
        start_page_number: u32,
        section_index: usize,
        footnote_reserved_heights: Option<std::collections::BTreeMap<String, f64>>,
    ) -> Result<Self, LayoutError> {
        let previous = geometry.footnote_reserved_heights.as_deref();
        let next = footnote_reserved_heights.as_ref();
        let reservation = |heights: Option<&std::collections::BTreeMap<String, f64>>, page: u32| {
            heights
                .and_then(|heights| heights.get(&page.to_string()).copied())
                .unwrap_or(0.0)
        };
        if previous
            .into_iter()
            .flat_map(|heights| heights.keys())
            .chain(next.into_iter().flat_map(|heights| heights.keys()))
            .filter_map(|key| key.parse::<u32>().ok())
            .filter(|&page| page > 0 && page <= start_page_number)
            .any(|page| reservation(previous, page) != reservation(next, page))
        {
            return Err(LayoutError::Unsupported(
                "checkpoint note reservations changed".into(),
            ));
        }
        let mut paginator = Self::new(
            geometry.page_size.clone(),
            geometry.margins.clone(),
            geometry.columns.clone(),
            footnote_reserved_heights,
        )?;
        paginator.resumed_pending = Some((
            geometry.pending_page_size.clone(),
            geometry.pending_margins.clone(),
            geometry.pending_columns.clone().map(ColumnLayout::clamped),
        ));
        paginator.start_page_number = start_page_number;
        paginator.leading_spacing_spent = geometry.leading_spacing_spent;
        paginator.numbering_parity_offset = geometry.numbering_parity_offset;
        paginator.section_index = section_index;
        paginator.section_break_type = geometry.section_break_type;
        paginator.section_started = geometry.section_started;
        paginator.has_note_refs = geometry.has_note_refs;
        paginator.displayed_parity_offset = geometry.continued_parity_offset;
        paginator.section_page_float_bands = geometry.section_page_float_bands.clone();
        paginator.balanced_page = geometry.balanced_region.then_some(0);
        paginator.balanced_section = geometry.balanced_section;
        paginator.continuous_horizontal_frame = geometry.continuous_horizontal_frame;
        paginator.document_has_notes = geometry.document_has_notes;
        Ok(paginator)
    }

    /// Records that placement balances the column region on the current page.
    pub fn mark_balanced_region(&mut self) {
        let idx = self.get_current();
        self.balanced_page = Some(self.states[idx].page_index);
        self.balanced_section = true;
    }

    /// Whether the current page opened a column region placement balances.
    pub fn balances_region(&mut self) -> bool {
        let idx = self.get_current();
        self.balanced_page == Some(self.states[idx].page_index)
    }

    pub fn restart_page_numbering(&mut self, start: u64) {
        let idx = self.get_current();
        let number = self.pages[self.states[idx].page_index].number;
        self.numbering_parity_offset = start % 2 != u64::from(number % 2);
    }

    pub fn physical_parity_is_odd(&self, number: u64) -> bool {
        (number % 2 != 0) != self.numbering_parity_offset
    }

    /// Sets ownership for future pages and the untouched current page, which
    /// then opens the section.
    pub fn set_section_index(&mut self, section_index: usize) {
        let physical_changed = section_index != self.section_index;
        if physical_changed {
            self.balanced_section = false;
        }
        let previous_region = self.region_section_index();
        self.section_index = section_index;
        let entering = previous_region != self.region_section_index();
        if entering {
            self.section_started = false;
        }
        if let Some(idx) = self.pristine_page() {
            let page_index = self.states[idx].page_index;
            self.pages[page_index].region_section_index = self.region_section_index();
            if entering {
                self.opens_section[idx] = true;
                self.section_started = true;
                self.displayed_parity_offset =
                    self.page_parity_offset(true, self.pages[page_index].number);
            }
            if physical_changed {
                if self.states[idx].column_index == 0 && self.promote_pending_geometry() {
                    self.restamp_pristine_page();
                } else {
                    self.restamp_pristine_band();
                }
            }
        }
    }

    /// Snapshot the page-to-page state. This is sound as a resume bookmark
    /// only when [`Self::clean_page_start`] returns a page.
    pub fn snapshot_geometry(&self) -> PageFlowGeometry {
        PageFlowGeometry {
            leading_spacing_spent: self.leading_spacing_spent,
            numbering_parity_offset: self.numbering_parity_offset,
            page_size: self.page_size.clone(),
            margins: self.margins.clone(),
            columns: self.columns.clone(),
            pending_page_size: self.pending_page_size.clone(),
            pending_margins: self.pending_margins.clone(),
            pending_columns: self.pending_columns.clone(),
            section_break_type: self.section_break_type,
            section_started: self
                .opens_section
                .last()
                .map_or(self.section_started, |opens| !opens),
            continued_parity_offset: if self.states.is_empty() {
                self.displayed_parity_offset
            } else {
                self.continued_parity_offset
            },
            section_page_float_bands: self.section_page_float_bands.clone(),
            footnote_reserved_heights: self.footnote_reserved_heights.clone(),
            has_note_refs: self.has_note_refs,
            balanced_section: self.balanced_section,
            balanced_region: self
                .states
                .last()
                .is_some_and(|state| self.balanced_page == Some(state.page_index)),
            continuous_horizontal_frame: self.continuous_horizontal_frame,
            document_has_notes: self.document_has_notes,
        }
    }

    /// Ensure a current page exists and return its local index and number when
    /// placement is exactly at a resumable page start.
    pub fn clean_page_start(&mut self) -> Option<(usize, u32, PageFlowGeometry)> {
        let state_index = self.get_current();
        let state = &self.states[state_index];
        let page = &self.pages[state.page_index];
        (state.column_index == 0
            && state.pen_y == state.content_top
            && state.deferred_spacing == 0.0
            && page.fragments.is_empty())
        .then(|| (state.page_index, page.number, self.snapshot_geometry()))
    }

    pub(crate) fn truncate_pages(&mut self, len: usize) {
        self.pages.truncate(len);
        self.states.truncate(len);
        self.section_mark_counts.truncate(len);
        self.opens_section.truncate(len);
        self.column_capacities.truncate(len);
    }

    /// Fragment counts used by the placement walk to recognize a block that
    /// was moved wholesale onto a newly-created clean page.
    pub fn page_fragment_counts(&self) -> Vec<usize> {
        self.pages.iter().map(|page| page.fragments.len()).collect()
    }

    /// Geometry of the current page after it was created during placement.
    /// Checkpoint discovery only calls this for the current page.
    pub fn current_page_start(&self) -> Option<(usize, u32, PageFlowGeometry)> {
        let state = self.states.last()?;
        let page = self.pages.get(state.page_index)?;
        let mut flow = self.snapshot_geometry();
        if !page.fragments.is_empty() {
            if self.page_start_column != 0 {
                return None;
            }
            flow.leading_spacing_spent = self.page_start_spacing_spent;
        }
        Some((state.page_index, page.number, flow))
    }

    /// Parity offset of a page's displayed number: its section's numbering
    /// restart when it opens the section, else the previous page's plus one.
    fn page_parity_offset(&self, opens_section: bool, page_number: u32) -> bool {
        self.section_page_margins
            .get(self.region_section_index())
            .and_then(|margins| margins.restart)
            .filter(|_| opens_section)
            .map_or(self.continued_parity_offset, |start| {
                start % 2 != u64::from(page_number % 2)
            })
    }

    /// The margins of a page: its section's, unless the page shows the
    /// first-page or even-page band and that band reserves its own extent.
    fn page_margins(&self, opens_section: bool, page_number: u32) -> PageMargins {
        let variant = self
            .section_page_margins
            .get(self.region_section_index())
            .and_then(|variants| {
                let physical = self
                    .physical_section_page_margins
                    .get(self.section_index)
                    .unwrap_or(variants);
                if opens_section && variants.first.is_some() {
                    physical.first.as_ref()
                } else if (page_number % 2 == 0) != self.displayed_parity_offset {
                    physical.even.as_ref()
                } else {
                    None
                }
            });
        variant.map_or_else(
            || self.margins.clone(),
            |variant| effective_margins(variant.clone()),
        )
    }

    fn page_geometry(
        &self,
        opens_section: bool,
        page_number: u32,
        float_bands: &[PageFloatBand],
    ) -> (PageMargins, Option<PageMargins>, Option<PageMargins>) {
        let mut body_margins = self.page_margins(opens_section, page_number);
        let margins = self
            .section_page_float_bands
            .sections
            .get(self.section_index)
            .filter(|bands| {
                !bands.default.is_empty()
                    || [&bands.first, &bands.even]
                        .into_iter()
                        .flatten()
                        .any(|bands| !bands.is_empty())
            })
            .and_then(|bands| bands.anchor_margins.clone())
            .map(effective_margins)
            .unwrap_or_else(|| body_margins.clone());
        let body_anchor_margins = (body_margins != margins).then(|| body_margins.clone());
        self.fold_edge_float_bands(&mut body_margins, float_bands);
        let body_margins = (body_margins != margins).then_some(body_margins);
        (margins, body_margins, body_anchor_margins)
    }

    /// Moves a page's body edge past float bands that cover it, so a band at
    /// the top or bottom of the body reserves room as the band's own flow
    /// does; bands inside the body are cleared during placement.
    fn fold_edge_float_bands(&self, margins: &mut PageMargins, bands: &[PageFloatBand]) {
        let height = self.page_size.h;
        let mut top = margins.top;
        for band in bands {
            if band.top > top {
                break;
            }
            top = top.max(band.bottom);
        }
        let edge = height - margins.bottom;
        let mut bottom = edge;
        for band in bands.iter().rev() {
            if band.bottom < bottom {
                break;
            }
            bottom = bottom.min(band.top);
        }
        if top < bottom {
            margins.top = top;
            if bottom != edge {
                margins.bottom = height - bottom;
            }
        }
    }

    fn page_band_variant(&self, opens_section: bool, page_number: u32) -> &[PageFloatBand] {
        self.section_page_float_bands
            .sections
            .get(self.section_index)
            .map(|variants| {
                if let Some(first) = variants.first.as_ref().filter(|_| opens_section) {
                    first
                } else if (page_number % 2 == 0) != self.displayed_parity_offset {
                    variants.even.as_ref().unwrap_or(&variants.default)
                } else {
                    &variants.default
                }
            })
            .map_or(&[], Vec::as_slice)
    }

    fn page_float_bands(&self, opens_section: bool, page_number: u32) -> Vec<PageFloatBand> {
        let bands = self
            .page_band_variant(opens_section, page_number)
            .iter()
            .filter(|band| {
                band.odd_page
                    .is_none_or(|odd| odd == (page_number % 2 == 1))
            })
            .cloned()
            .collect();
        normalize_page_float_bands(bands)
    }

    pub fn active_margins(&self) -> &PageMargins {
        &self.margins
    }

    /// Returns the active section's content width.
    pub fn get_content_width(&self) -> f64 {
        self.page_size.w - self.margins.left - self.margins.right
    }

    pub fn get_column_width(&self, column_index: usize) -> f64 {
        if self.columns.count > 1.0 && self.columns.equal_width == Some(false) {
            return column_width_at(
                self.page_size.w,
                self.margins.left,
                self.margins.right,
                &self.columns,
                column_index,
            );
        }
        self.column_width
    }

    /// Returns the current column width.
    pub fn column_width(&self) -> f64 {
        let column_index = self.states.last().map_or(0, |state| state.column_index);
        self.get_column_width(column_index)
    }

    /// Returns the horizontal origin of a column.
    pub fn get_column_x(&self, column_index: usize) -> f64 {
        if self.columns.count > 1.0 && self.columns.equal_width == Some(false) {
            return column_x_at(
                self.page_size.w,
                self.margins.left,
                self.margins.right,
                &self.columns,
                column_index,
            );
        }
        self.margins.left + column_index as f64 * (self.column_width + self.columns.gap)
    }

    fn footnote_reservation(&self, page_number: u32) -> f64 {
        self.footnote_reserved_heights
            .as_ref()
            .and_then(|m| m.get(&page_number.to_string()).copied())
            .unwrap_or(0.0)
    }

    fn content_bottom(&self, bottom: f64, page_number: u32, bands: &[PageFloatBand]) -> (f64, f64) {
        let needed = self.footnote_reservation(page_number);
        if bands.is_empty() || needed <= 0.0 {
            return (bottom - needed, needed);
        }
        let limit = crate::footnotes::note_area_bottom(bottom, needed, bands);
        (limit - needed, needed + (bottom - limit))
    }

    /// Returns the untouched current page. Column index is excluded because a
    /// standalone column break can leave a blank sheet for a section to reclaim.
    fn pristine_page(&self) -> Option<usize> {
        let idx = self.states.len().checked_sub(1)?;
        let state = &self.states[idx];
        (self.page_fragment_count(idx) == 0 && state.pen_y == state.content_top).then_some(idx)
    }

    /// Re-forms a pristine page when a promoted break remains on the blank sheet.
    /// Callers must next call `update_columns` to refresh its columns and index.
    fn restamp_pristine_page(&mut self) {
        let Some(idx) = self.pristine_page() else {
            return;
        };
        let page_index = self.states[idx].page_index;
        let number = self.pages[page_index].number;
        let float_bands = self.page_float_bands(self.opens_section[idx], number);
        let (margins, body_margins, body_anchor_margins) =
            self.page_geometry(self.opens_section[idx], number, &float_bands);
        let flow_margins = body_margins.as_ref().unwrap_or(&margins);
        let content_top = flow_margins.top;
        let (content_limit, reserved) =
            self.content_bottom(self.page_size.h - flow_margins.bottom, number, &float_bands);
        if !float_bands.is_empty() || !self.pages[page_index].float_bands.is_empty() {
            self.pages[page_index].footnote_reserved_height = (reserved > 0.0).then_some(reserved);
        }
        self.pages[page_index].float_bands = float_bands;
        self.pages[page_index].unobstructed_lines.clear();
        self.column_capacities[idx] = None;
        self.pages[page_index].size = self.page_size.clone();
        self.pages[page_index].margins = margins;
        self.pages[page_index].body_margins = body_margins;
        self.pages[page_index].body_anchor_margins = body_anchor_margins;
        self.pages[page_index].columns = (self.columns.count > 1.0).then(|| self.columns.clone());
        self.opening_margins[page_index] = self.margins.clone();
        self.opening_columns[page_index] = self.columns.clone();
        self.pages[page_index].region_section_index = self.region_section_index();
        let state = &mut self.states[idx];
        state.pen_y = content_top;
        state.content_top = content_top;
        state.content_limit = content_limit;
        self.column_region_top = content_top;
        self.column_region_bottom = content_top;
    }

    /// Puts deferred page geometry in force; false when none was deferred.
    fn promote_pending_geometry(&mut self) -> bool {
        if self.pending_page_size.is_none()
            && self.pending_margins.is_none()
            && self.pending_columns.is_none()
        {
            return false;
        }
        if let Some(size) = self.pending_page_size.take() {
            self.page_size = size;
        }
        if let Some(margins) = self.pending_margins.take() {
            self.margins = margins;
        }
        if let Some(columns) = self.pending_columns.take() {
            self.columns = columns;
        }
        self.column_width = calculate_column_width(
            self.page_size.w,
            self.margins.left,
            self.margins.right,
            &self.columns,
        );
        true
    }

    /// Re-forms a pristine page whose band changed after it opened.
    fn restamp_pristine_band(&mut self) {
        let Some(idx) = self.pristine_page() else {
            return;
        };
        let page = &self.pages[self.states[idx].page_index];
        let float_bands = self.page_float_bands(self.opens_section[idx], page.number);
        if self.page_geometry(self.opens_section[idx], page.number, &float_bands)
            != (
                page.margins.clone(),
                page.body_margins.clone(),
                page.body_anchor_margins.clone(),
            )
            || float_bands != page.float_bands
        {
            self.restamp_pristine_page();
        }
    }

    /// Opens the next page, promoting any deferred geometry first, and returns
    /// its state index.
    fn create_new_page(&mut self) -> usize {
        self.promote_pending_geometry();
        let page_number = self.start_page_number + self.pages.len() as u32;
        let opens_section = !self.section_started;
        self.section_started = true;
        self.continued_parity_offset = self.displayed_parity_offset;
        self.displayed_parity_offset = self.page_parity_offset(opens_section, page_number);
        let float_bands = self.page_float_bands(opens_section, page_number);
        let (margins, body_margins, body_anchor_margins) =
            self.page_geometry(opens_section, page_number, &float_bands);
        let flow_margins = body_margins.as_ref().unwrap_or(&margins);
        let content_top = flow_margins.top;
        let (page_content_bottom, footnote_height) = self.content_bottom(
            self.page_size.h - flow_margins.bottom,
            page_number,
            &float_bands,
        );

        let page = Page {
            number: page_number,
            fragments: Vec::new(),
            float_bands,
            unobstructed_lines: Default::default(),
            opening_fragment_geometry: None,
            margins,
            body_margins,
            body_anchor_margins,
            size: self.page_size.clone(),
            orientation: None,
            section_index: None,
            region_section_index: self.region_section_index(),
            header_footer_refs: None,
            footnote_ids: None,
            footnote_reserved_height: if footnote_height > 0.0 {
                Some(footnote_height)
            } else {
                None
            },
            footnote_columns: None,
            // initial columns; may be overwritten by update_columns() for
            // continuous section breaks
            columns: if self.columns.count > 1.0 {
                Some(self.columns.clone())
            } else {
                None
            },
            section_id: None,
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
        };

        let state = FlowState {
            page_index: self.pages.len(),
            pen_y: content_top,
            column_index: 0,
            content_top,
            content_limit: page_content_bottom,
            deferred_spacing: 0.0,
        };

        self.pages.push(page);
        self.opening_margins.push(self.margins.clone());
        self.opening_columns.push(self.columns.clone());
        self.states.push(state);
        self.section_mark_counts.push(0);
        self.opens_section.push(opens_section);
        self.column_capacities.push(None);
        if let Some((size, margins, columns)) = self.resumed_pending.take() {
            self.pending_page_size = size;
            self.pending_margins = margins;
            self.pending_columns = columns;
        }

        // reset column region to page top on new page
        self.column_region_top = content_top;
        self.column_region_bottom = content_top;

        self.states.len() - 1
    }

    /// Returns the current state index, creating the first page if needed.
    pub fn get_current(&mut self) -> usize {
        if self.states.is_empty() {
            return self.create_new_page();
        }
        self.states.len() - 1
    }

    /// Read a state by index.
    pub fn state(&self, idx: usize) -> &FlowState {
        &self.states[idx]
    }

    /// Number of occupying fragments on the state's page.
    pub fn page_fragment_count(&self, idx: usize) -> usize {
        let page_index = self.states[idx].page_index;
        self.pages[page_index].fragments.len() - self.section_mark_counts[page_index]
    }

    fn float_bands(&self, idx: usize) -> &[PageFloatBand] {
        &self.pages[self.states[idx].page_index].float_bands
    }

    fn available_height_of(&self, idx: usize) -> f64 {
        let s = &self.states[idx];
        let bands = self.float_bands(idx);
        let first = bands.partition_point(|band| band.bottom <= s.pen_y);
        let limit = bands
            .get(first)
            .filter(|band| band.top < s.content_limit)
            .map_or(s.content_limit, |band| {
                s.content_limit.min(band.top.max(s.pen_y))
            });
        limit - s.pen_y
    }

    /// Clears float bands below the cursor, in one pass over the bands (sorted
    /// by top), until `height` fits: the new cursor and whether it fits there.
    fn clear_float_bands(&self, idx: usize, height: f64, trailing: f64) -> (f64, bool) {
        self.clear_float_bands_from(idx, self.states[idx].pen_y, height, trailing)
    }

    pub(crate) fn clear_float_bands_from(
        &self,
        idx: usize,
        mut pen_y: f64,
        height: f64,
        trailing: f64,
    ) -> (f64, bool) {
        let state = &self.states[idx];
        let bands = self.float_bands(idx);
        let first = bands.partition_point(|band| band.bottom <= pen_y);
        for band in &bands[first..] {
            if band.top >= state.content_limit {
                break;
            }
            if band.top.max(pen_y).min(state.content_limit) - pen_y >= height {
                return (pen_y, true);
            }
            pen_y = band.bottom;
        }
        (pen_y, state.content_limit - pen_y >= height - trailing)
    }

    fn column_capacity(&mut self, idx: usize) -> f64 {
        if let Some(capacity) = self.column_capacities[idx] {
            return capacity;
        }
        let state = &self.states[idx];
        let capacity = band_free_capacity(
            state.content_top,
            state.content_limit,
            self.float_bands(idx),
        );
        self.column_capacities[idx] = Some(capacity);
        capacity
    }

    pub(crate) fn allows_trailing_leading(&mut self) -> bool {
        let idx = self.get_current();
        self.available_height_of(idx) == self.states[idx].content_limit - self.states[idx].pen_y
    }

    /// Returns the current state's available height.
    pub fn get_available_height(&mut self) -> f64 {
        let idx = self.get_current();
        self.available_height_of(idx)
    }

    pub fn get_column_capacity(&mut self) -> f64 {
        let idx = self.get_current();
        self.column_capacity(idx)
    }

    pub(crate) fn get_column_capacity_with_trailing(&mut self, trailing: f64) -> f64 {
        let idx = self.get_current();
        if trailing == 0.0 {
            return self.column_capacity(idx);
        }
        let state = &self.states[idx];
        let bottom_top = self
            .float_bands(idx)
            .iter()
            .filter(|band| band.top < state.content_limit)
            .fold(state.content_top, |top, band| top.max(band.bottom));
        let bottom_capacity = (state.content_limit - bottom_top).max(0.0) + trailing;
        self.column_capacity(idx).max(bottom_capacity)
    }

    /// Whether a fresh page after the current one can give the flow less room
    /// than the current column: through pending section geometry, or its
    /// margins, page float bands or note reservation.
    pub fn next_page_may_be_shorter(&mut self) -> bool {
        if self.pending_page_size.is_some() || self.pending_margins.is_some() {
            return true;
        }
        let idx = self.get_current();
        let current = self.column_capacity(idx);
        let number = self.start_page_number + self.pages.len() as u32;
        let bands = self.page_float_bands(false, number);
        let (margins, body_margins, _) = self.page_geometry(false, number, &bands);
        let flow = body_margins.as_ref().unwrap_or(&margins);
        let (limit, _) = self.content_bottom(self.page_size.h - flow.bottom, number, &bands);
        band_free_capacity(flow.top, limit, &bands) < current - 1e-6
    }

    pub(crate) fn same_single_column_next_page(&self, idx: usize) -> bool {
        let state = &self.states[idx];
        let page = &self.pages[state.page_index];
        let next = page.number + 1;
        if self.columns.count != 1.0
            || !self.section_started
            || self.pending_page_size.is_some()
            || self.pending_margins.is_some()
            || self.pending_columns.is_some()
            || self.column_region_top != state.content_top
            || self.has_note_refs
            || self
                .footnote_reserved_heights
                .as_ref()
                .is_some_and(|map| !map.is_empty())
            || !page.float_bands.is_empty()
            || !self.page_band_variant(false, next).is_empty()
        {
            return false;
        }
        let (margins, body, anchor) = self.page_geometry(false, next, &[]);
        let flow = body.as_ref().unwrap_or(&margins);
        page.size == self.page_size
            && page.margins == margins
            && page.body_margins == body
            && page.body_anchor_margins == anchor
            && state.content_top == flow.top
            && state.content_limit == self.page_size.h - flow.bottom
    }

    pub fn has_float_bands(&mut self) -> bool {
        let idx = self.get_current();
        !self.float_bands(idx).is_empty()
    }

    fn fits_with_trailing(&self, height: f64, trailing: f64, idx: usize) -> bool {
        let available = self.available_height_of(idx);
        let allowance = if available == self.states[idx].content_limit - self.states[idx].pen_y {
            trailing
        } else {
            0.0
        };
        available >= height - allowance
    }

    /// Moves to the next column of the current region, or opens a new page once
    /// the region's columns are spent, reporting which of the two it did.
    fn advance_column(&mut self, idx: usize) -> (usize, bool) {
        self.leading_spacing_spent = f64::INFINITY;
        if (self.states[idx].column_index as f64) < self.columns.count - 1.0 {
            self.column_region_bottom = self.column_region_bottom.max(self.states[idx].pen_y);
            let region_top = self.column_region_top;
            let state = &mut self.states[idx];
            state.column_index += 1;
            state.pen_y = region_top;
            state.deferred_spacing = 0.0;
            self.column_capacities[idx] = None;
            return (idx, false);
        }
        (self.create_new_page(), true)
    }

    /// Advances until a height fits or an oversized fragment can overflow.
    pub fn ensure_fits(&mut self, height: f64) -> usize {
        self.ensure_fits_with_trailing(height, 0.0)
    }

    pub(crate) fn ensure_fits_with_trailing(&mut self, height: f64, trailing: f64) -> usize {
        let mut idx = self.get_current();
        let (safe_height, trailing) = fit_request(height, trailing);
        while !self.fits_with_trailing(safe_height, trailing, idx) {
            // oversized-fragment guard, re-checked per iteration because a
            // queued continuous-section geometry can change page capacity
            let column_capacity = self.get_column_capacity_with_trailing(trailing);
            if safe_height > column_capacity {
                if self.states[idx].pen_y != self.states[idx].content_top {
                    idx = self.advance_column(idx).0;
                }
                return idx;
            }
            let (pen_y, fits) = self.clear_float_bands(idx, safe_height, trailing);
            self.states[idx].pen_y = pen_y;
            if fits {
                return idx;
            }
            idx = self.advance_column(idx).0;
        }

        idx
    }

    /// Whether [`Self::ensure_fits_with_trailing`] would stay on this page.
    pub(crate) fn fits_on_current_page(&mut self, height: f64, trailing: f64) -> bool {
        let idx = self.get_current();
        let (safe_height, trailing) = fit_request(height, trailing);
        self.fits_with_trailing(safe_height, trailing, idx)
            || (safe_height <= self.get_column_capacity_with_trailing(trailing)
                && self.clear_float_bands(idx, safe_height, trailing).1)
    }

    /// Places a fragment at the cursor, collapsing adjacent spacing, and
    /// returns its resolved `(x, y)`.
    pub fn add_fragment(
        &mut self,
        fragment: Fragment,
        height: f64,
        space_before: f64,
        space_after: f64,
    ) -> (f64, f64) {
        self.add_fragment_with_trailing(fragment, height, space_before, space_after, 0.0, &[])
    }

    pub(crate) fn add_fragment_with_trailing(
        &mut self,
        mut fragment: Fragment,
        height: f64,
        space_before: f64,
        space_after: f64,
        trailing: f64,
        lines: &[TypesetRow],
    ) -> (f64, f64) {
        // Read deferred spacing before fitting can advance the state.
        let cur = self.get_current();
        let effective_space_before = self
            .leading_spacing(space_before)
            .max(self.states[cur].deferred_spacing);
        let total_height = effective_space_before + height;
        let opening_geometry = (!self.fits_with_trailing(total_height, trailing, cur))
            .then(|| Box::new(OpeningFragmentGeometry::capture(self, cur)));

        let idx = self.ensure_fits_with_trailing(total_height, trailing);

        let actual_space_before = self
            .leading_spacing(space_before)
            .max(self.states[idx].deferred_spacing);

        let column_index = self.states[idx].column_index;
        let x = self.get_column_x(column_index);
        let y = self.states[idx].pen_y + actual_space_before;

        fragment.set_xy(x, y);
        if let Fragment::Paragraph(paragraph) = &mut fragment {
            let page_index = self.states[idx].page_index;
            let page = &self.pages[page_index];
            let margins = &self.opening_margins[page_index];
            let (opening_x, opening_width) = column_rectangle_at(
                page.size.w,
                margins.left,
                margins.right,
                &self.opening_columns[page_index],
                column_index,
            );
            let opening_frame = crate::types::HorizontalFrame {
                margin_left: margins.left,
                content_width: page.size.w - margins.left - margins.right,
                column_x: opening_x,
                column_width: opening_width,
            };
            let frame = crate::types::HorizontalFrame {
                margin_left: self.margins.left,
                content_width: self.get_content_width(),
                column_x: x,
                column_width: self.get_column_width(column_index),
            };
            paragraph.horizontal_frame =
                (self.continuous_horizontal_frame || frame != opening_frame).then_some(frame);
        }
        if self.columns.count > 1.0
            && self.columns.equal_width == Some(false)
            && let Fragment::Paragraph(pf) = &mut fragment
        {
            pf.width = self.get_column_width(column_index);
        }
        let width = self.get_column_width(column_index);
        if self.columns.count > 1.0
            && self.columns.equal_width == Some(false)
            && let Fragment::Table(table) = &mut fragment
        {
            table.width = table.width.min(width);
        }
        if let Some(widths) = &mut self.fragment_column_widths {
            match &fragment {
                Fragment::Paragraph(paragraph) => widths.push((paragraph.block_id.clone(), width)),
                Fragment::Table(table) => widths.push((table.block_id.clone(), width)),
                _ => {}
            }
        }
        let page_index = self.states[idx].page_index;
        if self.pages[page_index].fragments.is_empty() {
            let opening_geometry = opening_geometry.filter(|geometry| !geometry.matches(self, idx));
            self.pages[page_index].opening_fragment_geometry = opening_geometry;
        }
        if let Fragment::Paragraph(paragraph) = &fragment
            && paragraph.width == width
            && !lines.is_empty()
        {
            let page = &mut self.pages[page_index];
            let mut marks: Vec<_> = lines
                .iter()
                .map(|line| {
                    line.left_offset.unwrap_or(0.0) == 0.0
                        && line.right_offset.unwrap_or(0.0) == 0.0
                        && line.segments.as_ref().is_none_or(Vec::is_empty)
                })
                .collect();
            exclude_bands(&mut marks, y, lines, &page.float_bands);
            page.unobstructed_lines.insert(paragraph.line_key(), marks);
        }
        self.pages[page_index].fragments.push(fragment);
        if self.pages[page_index].fragments.len() == 1 {
            self.page_start_spacing_spent = self.leading_spacing_spent;
            self.page_start_column = self.states[idx].column_index;
        }

        let state = &mut self.states[idx];
        state.pen_y = y + height;
        state.deferred_spacing = space_after;
        self.leading_spacing_spent = 0.0;

        (x, y)
    }

    /// Forces a page break and is idempotent on a pristine page.
    pub fn force_page_break(&mut self) -> usize {
        self.spend_deferred_spacing();
        match self.pristine_page() {
            Some(idx) => idx,
            None => self.create_new_page(),
        }
    }

    /// Forces an authored page. `keep_leading_spacing` is Word's break rule:
    /// a break authored on the paragraph itself carries its space-before to
    /// the new page, an automatic one spends it.
    pub fn force_authored_page_break(&mut self, keep_leading_spacing: bool) -> usize {
        let index = self.force_page_break();
        if !keep_leading_spacing {
            self.leading_spacing_spent = f64::INFINITY;
        }
        index
    }

    /// Charges the pending space-after against the space-before that follows,
    /// so a break keeps only what the collapsed gap left above it.
    fn spend_deferred_spacing(&mut self) {
        if let Some(state) = self.states.last() {
            self.leading_spacing_spent = self.leading_spacing_spent.max(state.deferred_spacing);
        }
    }

    pub fn leading_spacing(&self, spacing: f64) -> f64 {
        (spacing - self.leading_spacing_spent).max(0.0)
    }

    /// Non-idempotent page creation for the truly blank sheet required by an
    /// evenPage/oddPage section start.
    pub fn insert_blank_page(&mut self) -> usize {
        self.create_new_page()
    }

    /// Marks the current page as an automatic parity filler.
    pub fn mark_parity_filler(&mut self) {
        let idx = self.get_current();
        let page_index = self.states[idx].page_index;
        self.pages[page_index].parity_filler = Some(true);
    }

    /// Moves to the next column, or the next page from the last column.
    pub fn force_column_break(&mut self) -> usize {
        let idx = self.get_current();
        let spent = self.states[idx].deferred_spacing;
        let next = self.advance_column(idx).0;
        self.leading_spacing_spent = spent;
        next
    }

    pub fn advance_for_overflow(&mut self) -> usize {
        let idx = self.get_current();
        self.advance_column(idx).0
    }

    /// Applies a column layout below content already placed in the region.
    pub fn update_columns(&mut self, new_columns: ColumnLayout) {
        let pristine = self.pristine_page();
        self.pending_columns = None;
        self.balanced_page = None;
        self.columns = new_columns.clamped();
        self.column_width = calculate_column_width(
            self.page_size.w,
            self.margins.left,
            self.margins.right,
            &self.columns,
        );

        let idx = self.get_current();
        let page_index = self.states[idx].page_index;
        if pristine == Some(idx) {
            self.opening_columns[page_index] = self.columns.clone();
        }
        self.pages[page_index].columns = if self.columns.count > 1.0 {
            Some(self.columns.clone())
        } else {
            None
        };

        let page = &self.pages[page_index];
        let margins = page.body_margins.as_ref().unwrap_or(&page.margins);
        let (content_limit, _) =
            self.content_bottom(page.size.h - margins.bottom, page.number, &page.float_bands);
        self.column_region_top = self.column_region_bottom.max(self.states[idx].pen_y);
        self.column_region_bottom = self.column_region_top;
        let state = &mut self.states[idx];
        state.pen_y = self.column_region_top;
        state.column_index = 0;
        state.content_limit = content_limit;
        self.column_capacities[idx] = None;
    }

    /// Queues a column layout for the next page, leaving the band in force to
    /// finish the sheet in progress.
    pub fn queue_columns(&mut self, new_columns: ColumnLayout) {
        self.pending_columns = Some(new_columns.clamped());
    }

    /// Applies or queues page geometry for subsequently created pages.
    pub fn update_page_layout(
        &mut self,
        new_page_size: Option<Size>,
        new_margins: Option<PageMargins>,
        apply_immediately: bool,
    ) -> Result<(), LayoutError> {
        if !apply_immediately {
            if let Some(size) = new_page_size {
                self.pending_page_size = Some(size);
            }
            if let Some(margins) = new_margins {
                self.pending_margins = Some(effective_margins(margins));
            }
            return Ok(());
        }
        if let Some(size) = new_page_size {
            self.page_size = size;
        }
        if let Some(margins) = new_margins {
            self.margins = effective_margins(margins);
        }
        if (self.page_size.h - self.margins.bottom) - self.margins.top <= 0.0 {
            return Err(LayoutError::Invalid(
                "Paginator: section page size and margins yield no content area".into(),
            ));
        }
        self.column_width = calculate_column_width(
            self.page_size.w,
            self.margins.left,
            self.margins.right,
            &self.columns,
        );
        // a pending swap is superseded by this immediate swap
        self.pending_page_size = None;
        self.pending_margins = None;
        self.restamp_pristine_page();
        Ok(())
    }

    /// Pushes a fragment onto the current page without moving the pen.
    pub fn push_fragment_direct(&mut self, fragment: Fragment) {
        let idx = self.get_current();
        let page_index = self.states[idx].page_index;
        self.pages[page_index].fragments.push(fragment);
        if self.pages[page_index].fragments.len() == 1 {
            self.page_start_spacing_spent = self.leading_spacing_spent;
            self.page_start_column = self.states[idx].column_index;
        }
    }

    pub(crate) fn push_section_mark(&mut self, fragment: ParagraphFragment) {
        self.push_fragment_direct(Fragment::Paragraph(fragment));
        let idx = self.get_current();
        let page_index = self.states[idx].page_index;
        self.section_mark_counts[page_index] += 1;
    }

    #[allow(dead_code)] // reached once the floating-table hook is swapped in
    pub fn set_pen_y(&mut self, idx: usize, y: f64) {
        self.states[idx].pen_y = y;
    }

    /// The pending space-after and spent leading spacing a side-wrapped float
    /// sets aside while its rows lay out.
    pub(crate) fn spacing(&self, idx: usize) -> (f64, f64) {
        (
            self.states[idx].deferred_spacing,
            self.leading_spacing_spent,
        )
    }

    pub(crate) fn set_spacing(&mut self, idx: usize, (deferred, spent): (f64, f64)) {
        self.states[idx].deferred_spacing = deferred;
        self.leading_spacing_spent = spent;
    }

    /// Restarts flow meeting a floating table's band below it, since Word never
    /// paints a page-anchored float over flow content. Declines when the first
    /// fragment's lead clears the band, needing a split this cannot do, or when
    /// the shift would pass the content limit.
    pub fn clear_float_band(&mut self, idx: usize, top: f64, bottom: f64) -> Option<f64> {
        let page_index = self.states[idx].page_index;
        let limit = self.states[idx].content_limit;
        let boxes: Vec<(f64, f64, f64)> = self.pages[page_index]
            .fragments
            .iter()
            .filter_map(Fragment::flow_box)
            .collect();
        let (first, lead) = boxes
            .iter()
            .filter(|(y, height, _)| *y < bottom && y + height > top)
            .map(|(y, _, lead)| (*y, *lead))
            .reduce(|a, b| if b.0 < a.0 { b } else { a })?;
        let delta = bottom - first;
        if delta <= 0.0 || first + lead <= top {
            return None;
        }
        let deepest = boxes
            .iter()
            .filter(|(y, _, _)| *y >= first)
            .map(|(y, height, _)| y + height)
            .fold(f64::NEG_INFINITY, f64::max);
        if deepest + delta > limit || self.states[idx].pen_y + delta > limit {
            return None;
        }
        let page = &mut self.pages[page_index];
        for fragment in &mut page.fragments {
            if fragment.flow_box().is_some_and(|(y, _, _)| y >= first) {
                if let Fragment::Paragraph(p) = fragment {
                    page.unobstructed_lines.remove(&p.line_key());
                }
                fragment.shift_y(delta);
            }
        }
        self.states[idx].pen_y += delta;
        Some(delta)
    }
}

impl crate::section_breaks::SectionBreakPaginator for Paginator {
    fn update_page_layout(
        &mut self,
        page_size: Option<&Size>,
        margins: Option<&PageMargins>,
        apply_immediately: bool,
    ) -> Result<(), LayoutError> {
        Paginator::update_page_layout(
            self,
            page_size.cloned(),
            margins.cloned(),
            apply_immediately,
        )
    }

    fn update_horizontal_margins(&mut self, margins: &PageMargins) {
        let idx = self.get_current();
        if self.states[idx].pen_y >= self.states[idx].content_limit {
            return;
        }
        self.margins.left = margins.left;
        self.margins.right = margins.right;
        self.column_width = calculate_column_width(
            self.page_size.w,
            self.margins.left,
            self.margins.right,
            &self.columns,
        );
    }

    fn force_page_break(&mut self) -> u32 {
        let idx = Paginator::force_page_break(self);
        self.pages[self.states[idx].page_index].number
    }

    fn advance_to_next_column(&mut self) -> bool {
        let idx = self.get_current();
        // already at a fresh region start: advancing would only add a blank
        // page, exactly what force_page_break declines to do
        if self.pristine_page() == Some(idx) && self.states[idx].column_index == 0 {
            return true;
        }
        self.advance_column(idx).1
    }

    fn insert_blank_page(&mut self) -> u32 {
        let idx = Paginator::insert_blank_page(self);
        self.pages[self.states[idx].page_index].number
    }

    fn mark_parity_filler(&mut self) {
        Paginator::mark_parity_filler(self);
    }

    fn current_page_size(&mut self) -> Size {
        let idx = self.get_current();
        self.pages[self.states[idx].page_index].size.clone()
    }

    fn current_columns(&self) -> ColumnLayout {
        self.columns.clone()
    }

    fn update_columns(&mut self, columns: &ColumnLayout) {
        Paginator::update_columns(self, columns.clone());
    }

    fn queue_columns(&mut self, columns: &ColumnLayout) {
        Paginator::queue_columns(self, columns.clone());
    }
}

impl crate::column_balancing::ColumnBalancePaginator for Paginator {
    fn columns(&self) -> ColumnLayout {
        self.columns.clone()
    }

    fn pen_y(&mut self) -> f64 {
        let idx = self.get_current();
        self.states[idx].pen_y
    }

    fn content_limit(&mut self) -> f64 {
        let idx = self.get_current();
        self.states[idx].content_limit
    }

    fn set_content_limit(&mut self, value: f64) {
        let idx = self.get_current();
        self.states[idx].content_limit = value;
        self.column_capacities[idx] = None;
    }

    fn has_float_band_in_region(&mut self, top: f64, bottom: f64) -> bool {
        let idx = self.get_current();
        overlaps_band(self.float_bands(idx), top, bottom)
    }

    fn deferred_spacing(&mut self) -> f64 {
        let idx = self.get_current();
        self.states[idx].deferred_spacing
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn margins(top: f64, bottom: f64) -> PageMargins {
        PageMargins {
            top,
            right: 96.0,
            bottom,
            left: 96.0,
            header: Some(48.0),
            footer: Some(48.0),
        }
    }

    fn columns() -> ColumnLayout {
        ColumnLayout {
            count: 1.0,
            gap: 0.0,
            equal_width: None,
            separator: None,
            columns: None,
        }
    }

    #[test]
    fn a_resumed_checkpoint_keeps_the_continuous_section_frame() {
        for (frame, started) in [(true, true), (true, false), (false, true)] {
            let mut paginator = Paginator::new(
                Size { w: 600.0, h: 600.0 },
                margins(60.0, 80.0),
                columns(),
                None,
            )
            .unwrap();
            paginator.continuous_horizontal_frame = frame;
            paginator.section_started = started;
            let geometry = paginator.snapshot_geometry();
            let resumed = Paginator::resume_in_section(&geometry, 1, 0, None).unwrap();
            assert_eq!(resumed.continuous_horizontal_frame, frame);
            assert_eq!(resumed.section_started, started);
            assert_eq!(resumed.snapshot_geometry(), geometry);
        }
    }

    #[test]
    fn physical_section_change_refreshes_footer_bands_without_restarting_caller() {
        let initial = margins(60.0, 80.0);
        let next = PageMargins {
            top: 70.0,
            left: 120.0,
            ..initial.clone()
        };
        let band = |top, bottom| PageFloatBand {
            top,
            bottom,
            odd_page: None,
        };
        let mut paginator = Paginator::new(
            Size { w: 600.0, h: 600.0 },
            initial.clone(),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_region_section_indices(vec![0, 0]);
        paginator.set_section_page_margins(vec![SectionPageMargins {
            first: Some(margins(180.0, 80.0)),
            even: None,
            restart: Some(2),
        }]);
        paginator.set_section_page_float_bands(vec![
            SectionPageFloatBands {
                default: vec![band(400.0, 520.0)],
                anchor_margins: Some(initial),
                ..SectionPageFloatBands::default()
            },
            SectionPageFloatBands {
                default: vec![band(800.0, 920.0)],
                anchor_margins: Some(next.clone()),
                ..SectionPageFloatBands::default()
            },
        ]);
        let first = paginator.get_current();
        paginator.set_pen_y(first, 200.0);
        paginator
            .update_page_layout(
                Some(Size {
                    w: 600.0,
                    h: 1000.0,
                }),
                Some(next),
                true,
            )
            .unwrap();
        let following = paginator.force_authored_page_break(false);
        assert_eq!(
            paginator.pages[following].float_bands,
            vec![band(400.0, 520.0)]
        );
        let parity = paginator.displayed_parity_offset;

        paginator.set_section_index(1);

        let page = &paginator.pages[following];
        assert_eq!(page.float_bands, vec![band(800.0, 920.0)]);
        assert_eq!(page.margins.left, 120.0);
        assert_eq!(page.margins.top, 70.0);
        assert_eq!(page.body_margins.as_ref().unwrap().bottom, 200.0);
        assert_eq!(paginator.states[following].content_limit, 800.0);
        assert_eq!(page.region_section_index, 0);
        assert!(!paginator.opens_section[following]);
        assert_eq!(paginator.displayed_parity_offset, parity);
    }

    #[test]
    fn shared_caller_variants_use_each_physical_sections_margins() {
        let mut paginator = Paginator::new(
            Size { w: 600.0, h: 600.0 },
            margins(60.0, 80.0),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_region_section_indices(vec![0, 0]);
        paginator.set_section_page_margins(vec![SectionPageMargins {
            first: Some(margins(180.0, 80.0)),
            even: Some(margins(180.0, 80.0)),
            restart: Some(1),
        }]);
        paginator.set_physical_section_page_margins(vec![
            SectionPageMargins {
                first: Some(margins(100.0, 80.0)),
                even: Some(margins(120.0, 80.0)),
                restart: None,
            },
            SectionPageMargins {
                first: Some(margins(240.0, 80.0)),
                even: Some(margins(220.0, 80.0)),
                restart: None,
            },
        ]);
        let first = paginator.get_current();
        assert_eq!(paginator.state(first).content_top, 100.0);
        paginator.set_pen_y(first, 200.0);
        let even = paginator.force_authored_page_break(false);
        assert_eq!(paginator.state(even).content_top, 120.0);
        paginator.set_section_index(1);
        assert_eq!(paginator.state(even).content_top, 220.0);
        assert_eq!(paginator.pages[even].region_section_index, 0);
        assert!(!paginator.opens_section[even]);
    }

    #[test]
    fn page_bands_merge_after_parity_filtering_and_restamp_without_changing_geometry() {
        let band = |top, bottom, odd_page| PageFloatBand {
            top,
            bottom,
            odd_page,
        };
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: vec![
                band(250.0, 300.0, Some(false)),
                band(250.0, 280.0, Some(true)),
                band(220.0, 250.0, None),
                band(200.0, 230.0, Some(true)),
                band(180.0, 180.0, None),
                band(200.0, 190.0, None),
            ],
            ..Default::default()
        }]);
        let idx = paginator.get_current();
        assert_eq!(paginator.float_bands(idx), &[band(200.0, 280.0, None)]);
        assert_eq!(paginator.column_capacity(idx), 124.0);
        paginator.restamp_pristine_band();
        assert_eq!(paginator.column_capacities[idx], Some(124.0));
        let idx = paginator.insert_blank_page();
        assert_eq!(paginator.float_bands(idx), &[band(220.0, 300.0, None)]);
    }

    #[test]
    fn column_capacity_cache_tracks_limits_columns_and_restamped_bands_and_top() {
        let band = |top, bottom| PageFloatBand {
            top,
            bottom,
            odd_page: None,
        };
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: vec![band(200.0, 220.0)],
            ..Default::default()
        }]);
        let idx = paginator.get_current();
        assert_eq!(paginator.column_capacity(idx), 184.0);
        crate::column_balancing::ColumnBalancePaginator::set_content_limit(&mut paginator, 200.0);
        assert_eq!(paginator.column_capacity(idx), 104.0);
        assert_eq!(paginator.available_height_of(idx), 104.0);
        assert_eq!(paginator.clear_float_bands(idx, 104.0, 0.0), (96.0, true));
        let mut new_columns = columns();
        new_columns.count = 2.0;
        paginator.update_columns(new_columns);
        assert_eq!(paginator.column_capacity(idx), 184.0);
        assert_eq!(paginator.advance_column(idx), (idx, false));
        assert_eq!(paginator.column_capacities[idx], None);
        assert_eq!(paginator.column_capacity(idx), 184.0);
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: vec![band(200.0, 350.0)],
            ..Default::default()
        }]);
        paginator.restamp_pristine_band();
        assert_eq!(paginator.column_capacity(idx), 104.0);
        paginator
            .update_page_layout(None, Some(margins(120.0, 96.0)), true)
            .unwrap();
        assert_eq!(paginator.column_capacity(idx), 80.0);
        crate::column_balancing::ColumnBalancePaginator::set_content_limit(
            &mut paginator,
            f64::NEG_INFINITY,
        );
        assert_eq!(paginator.column_capacity(idx), f64::NEG_INFINITY);
    }

    #[test]
    fn folding_keeps_an_edge_no_band_covers_exact() {
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.1),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: vec![PageFloatBand {
                top: 90.0,
                bottom: 120.0,
                odd_page: None,
            }],
            ..Default::default()
        }]);
        let mut folded = margins(96.0, 96.1);
        paginator.fold_edge_float_bands(&mut folded, &paginator.page_float_bands(false, 1));
        assert_eq!((folded.top, folded.bottom), (120.0, 96.1));
    }

    #[test]
    fn folding_adjacent_bands_reaches_both_chain_ends() {
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: (0..64)
                .flat_map(|index| {
                    let offset = f64::from(index);
                    [
                        PageFloatBand {
                            top: 96.0 + offset,
                            bottom: 97.0 + offset,
                            odd_page: None,
                        },
                        PageFloatBand {
                            top: 403.0 - offset,
                            bottom: 404.0 - offset,
                            odd_page: None,
                        },
                    ]
                })
                .collect(),
            ..Default::default()
        }]);
        let mut folded = margins(96.0, 96.0);
        paginator.fold_edge_float_bands(&mut folded, &paginator.page_float_bands(false, 1));
        assert_eq!((folded.top, folded.bottom), (160.0, 160.0));
    }

    fn fit_below_bands(bands: Vec<PageFloatBand>, pen_y: f64, height: f64) -> (usize, f64) {
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: bands,
            ..Default::default()
        }]);
        let idx = paginator.get_current();
        paginator.states[idx].pen_y = pen_y;
        let idx = paginator.ensure_fits(height);
        (
            paginator.states[idx].page_index,
            paginator.states[idx].pen_y,
        )
    }

    #[test]
    fn an_inverted_content_area_keeps_its_negative_capacity() {
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        let idx = paginator.get_current();
        let state = &mut paginator.states[idx];
        (state.content_top, state.content_limit, state.pen_y) = (300.0, 200.0, 300.0);
        assert_eq!(paginator.column_capacity(idx), -100.0);
        let idx = paginator.ensure_fits(0.0);
        assert_eq!(paginator.states[idx].page_index, 0);
    }

    #[test]
    fn fitting_clears_interior_bands_until_the_first_gap_that_fits() {
        let band = |top, bottom| PageFloatBand {
            top,
            bottom,
            odd_page: None,
        };
        let bands = vec![band(100.0, 110.0), band(115.0, 130.0), band(125.0, 140.0)];
        assert_eq!(fit_below_bands(bands.clone(), 96.0, 5.0), (0, 110.0));
        assert_eq!(fit_below_bands(bands.clone(), 96.0, 10.0), (0, 140.0));
        assert_eq!(fit_below_bands(bands, 96.0, 0.0), (0, 96.0));
    }

    #[test]
    fn fitting_clears_a_long_overlapping_band_chain_in_one_pass() {
        let count = 50_000_u32;
        let bands = (1..=count)
            .map(|index| {
                let step = f64::from(index) / f64::from(count);
                PageFloatBand {
                    top: 200.0 + step,
                    bottom: 220.0 + 2.0 * step,
                    odd_page: None,
                }
            })
            .collect();
        assert_eq!(fit_below_bands(bands, 196.0, 20.0), (0, 222.0));
    }

    #[test]
    fn folding_keeps_margins_when_bands_close_the_body() {
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        paginator.set_section_page_float_bands(vec![SectionPageFloatBands {
            default: vec![PageFloatBand {
                top: 96.0,
                bottom: 404.0,
                odd_page: None,
            }],
            ..Default::default()
        }]);
        let mut folded = margins(96.0, 96.0);
        paginator.fold_edge_float_bands(&mut folded, &paginator.page_float_bands(false, 1));
        assert_eq!(folded, margins(96.0, 96.0));
    }

    #[test]
    fn float_band_fingerprints_normalize_signed_zero() {
        let mut paginator = Paginator::new(
            Size { w: 500.0, h: 500.0 },
            margins(96.0, 96.0),
            columns(),
            None,
        )
        .unwrap();
        let mut bands = vec![SectionPageFloatBands {
            default: vec![PageFloatBand {
                top: -0.0,
                bottom: 100.0,
                odd_page: None,
            }],
            first: Some(vec![PageFloatBand {
                top: -100.0,
                bottom: -0.0,
                odd_page: None,
            }]),
            anchor_margins: Some(margins(-0.0, -0.0)),
            ..Default::default()
        }];
        paginator.set_section_page_float_bands(bands.clone());
        let negative_zero = paginator.section_page_float_bands.clone();
        bands[0].default[0].top = 0.0;
        bands[0].first.as_mut().unwrap()[0].bottom = 0.0;
        bands[0].anchor_margins = Some(margins(0.0, 0.0));
        paginator.set_section_page_float_bands(bands);
        assert_eq!(paginator.section_page_float_bands, negative_zero);
    }

    #[test]
    fn checkpoints_share_float_bands_across_one_page_sections() {
        for section_count in [1, 32, 128] {
            let size = Size { w: 500.0, h: 500.0 };
            let mut bands = vec![SectionPageFloatBands::default(); section_count];
            for section in &mut bands {
                section.anchor_margins = Some(margins(96.0, 96.0));
            }
            bands[0].default.push(PageFloatBand {
                top: 96.0,
                bottom: 196.0,
                odd_page: None,
            });
            let mut paginator = Paginator::new(size, margins(96.0, 96.0), columns(), None).unwrap();
            paginator.set_section_page_float_bands(bands.clone());
            let mut checkpoints = Vec::new();
            for section_index in 0..section_count {
                if section_index > 0 {
                    paginator.force_authored_page_break(false);
                }
                paginator.set_section_index(section_index);
                let (page_index, page_number, flow) = paginator.clean_page_start().unwrap();
                checkpoints.push(crate::place::LayoutCheckpoint {
                    block_index: section_index,
                    section_index,
                    page_index,
                    page_number,
                    flow,
                });
                let idx = paginator.get_current();
                paginator.set_pen_y(idx, paginator.state(idx).content_top + 16.0);
            }
            assert_eq!(paginator.pages.len(), section_count);
            let shared = &paginator.section_page_float_bands.sections;
            assert_eq!(shared.len(), section_count);
            assert_eq!(Arc::strong_count(shared), section_count + 1);
            assert!(checkpoints.iter().all(|checkpoint| Arc::ptr_eq(
                shared,
                &checkpoint.flow.section_page_float_bands.sections,
            )));
            for checkpoint in [&checkpoints[0], &checkpoints[section_count - 1]] {
                let mut resumed = Paginator::resume_in_section(
                    &checkpoint.flow,
                    checkpoint.page_number,
                    checkpoint.section_index,
                    None,
                )
                .unwrap();
                assert!(Arc::ptr_eq(
                    shared,
                    &resumed.section_page_float_bands.sections,
                ));
                let idx = resumed.get_current();
                assert_eq!(resumed.pages[idx].margins, margins(96.0, 96.0));
                assert_eq!(
                    resumed.state(idx).content_top,
                    if checkpoint.section_index == 0 {
                        196.0
                    } else {
                        96.0
                    },
                );
                resumed.set_section_page_float_bands(bands.clone());
                assert_eq!(
                    resumed.section_page_float_bands,
                    checkpoint.flow.section_page_float_bands,
                );
                bands[0].anchor_margins.as_mut().unwrap().top = 80.0;
                resumed.set_section_page_float_bands(bands.clone());
                assert_ne!(
                    resumed.section_page_float_bands.fingerprint,
                    checkpoint.flow.section_page_float_bands.fingerprint,
                );
                bands[0].anchor_margins.as_mut().unwrap().top = 96.0;
                assert_eq!(shared[0].anchor_margins.as_ref().unwrap().top, 96.0);
            }
        }
    }

    #[test]
    fn a_pristine_page_entering_a_section_takes_its_geometry_as_a_resume_does() {
        let next = PageMargins {
            left: 144.0,
            ..margins(96.0, 96.0)
        };
        let bands = vec![
            SectionPageMargins::default(),
            SectionPageMargins {
                first: Some(PageMargins {
                    top: 180.0,
                    ..next.clone()
                }),
                even: None,
                restart: None,
            },
        ];
        let size = Size {
            w: 816.0,
            h: 1056.0,
        };
        let mut paginator = Paginator::new(size, margins(96.0, 96.0), columns(), None).unwrap();
        paginator.set_section_page_margins(bands.clone());
        paginator.get_current();
        paginator.force_authored_page_break(false);
        paginator
            .update_page_layout(None, Some(next), false)
            .unwrap();
        paginator.set_section_index(1);
        let (page_index, number, flow) = paginator.clean_page_start().unwrap();
        let full = (
            paginator.pages[page_index].margins.clone(),
            paginator.column_width(),
        );
        assert_eq!((full.0.top, full.0.left), (180.0, 144.0));

        let mut resumed = Paginator::resume_in_section(&flow, number, 1, None).unwrap();
        resumed.set_section_page_margins(bands);
        let idx = resumed.get_current();
        assert_eq!(
            (resumed.pages[idx].margins.clone(), resumed.column_width()),
            full
        );
        assert_eq!(resumed.state(idx).content_top, 180.0);
    }

    fn even_band_paginator() -> Paginator {
        let even = |restart| SectionPageMargins {
            first: None,
            even: Some(margins(180.0, 96.0)),
            restart,
        };
        let size = Size {
            w: 816.0,
            h: 1056.0,
        };
        let mut paginator = Paginator::new(size, margins(96.0, 96.0), columns(), None).unwrap();
        paginator.set_section_page_margins(vec![even(None), even(Some(3)), even(None)]);
        let first = paginator.get_current();
        paginator.set_pen_y(first, 200.0);
        paginator.set_section_index(1);
        paginator
    }

    #[test]
    fn a_restart_decides_even_bands_from_the_first_page_its_section_owns() {
        let mut paginator = even_band_paginator();
        let second = paginator.force_authored_page_break(false);
        assert_eq!(paginator.pages[second].margins.top, 96.0);
        paginator.set_pen_y(second, 200.0);
        let third = paginator.force_authored_page_break(false);
        assert_eq!(paginator.pages[third].margins.top, 180.0);
    }

    #[test]
    fn a_section_that_owns_no_page_does_not_restart_the_numbering() {
        let mut paginator = even_band_paginator();
        let second = paginator.force_authored_page_break(false);
        paginator.set_section_index(2);
        assert_eq!(paginator.pages[second].margins.top, 180.0);
    }

    #[test]
    fn paginator_normalizes_negative_margins_to_effective_origins() {
        let size = Size {
            w: 816.0,
            h: 1056.0,
        };
        let mut paginator = Paginator::new(
            size.clone(),
            margins(-1438.0 / 15.0, -1440.0 / 15.0),
            columns(),
            None,
        )
        .unwrap();
        let idx = paginator.get_current();
        assert_eq!(paginator.pages[idx].margins.top, 1438.0 / 15.0);
        assert_eq!(paginator.pages[idx].margins.bottom, 1440.0 / 15.0);
        assert_eq!(paginator.state(idx).content_top, 1438.0 / 15.0);

        paginator
            .update_page_layout(None, Some(margins(-60.0, 96.0)), true)
            .unwrap();
        let idx = paginator.get_current();
        assert_eq!(paginator.pages[idx].margins.top, 60.0);

        paginator
            .update_page_layout(None, Some(margins(96.0, -70.0)), false)
            .unwrap();
        assert_eq!(
            paginator
                .snapshot_geometry()
                .pending_margins
                .unwrap()
                .bottom,
            70.0
        );
    }
}
