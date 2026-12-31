//! Keep-with-next grouping (`w:keepNext`, ECMA-376 §17.3.1.15).
//!
//! Spacing follows the shared paragraph-spacing helpers used by placement.

use std::collections::{BTreeMap, BTreeSet};

use crate::line_fit::{page_break_paragraph, page_break_tail, slice_fit_height, trailing_leading};
use crate::measure_blocks::measured_section_break_marks;
use crate::paragraph_spacing::{get_spacing_after, get_spacing_before};
use crate::table_row_break::{RowBreaks, first_table_fragment_height};
use crate::types::{
    BlockExtent, LayoutBlock, MeasuredBlock, ParagraphBlock, ParagraphExtent, TableBlock,
    TableExtent,
};

/// Lines below which widow/orphan control forbids every internal break, since
/// each side of one needs two lines.
const WIDOW_CONTROL_MIN_LINES: usize = 2;

/// A maximal keep-with-next run and its follower.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct KeepWithNextGroup {
    /// Index of the run's leading paragraph.
    pub head_index: usize,
    /// Index of the run's final keep-with-next paragraph.
    pub tail_index: usize,
    /// Every block index that belongs to the run, in order.
    pub members: Vec<usize>,
    /// Index of the following flow block whose first unbreakable slice is the
    /// keep witness, or `None` at a forced/section break or EOF.
    pub follower: Option<usize>,
}

#[cfg(test)]
std::thread_local! {
    pub(crate) static KEEP_WORK: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static KEEP_REFERENCE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

struct KeepMember {
    before: f64,
    after: f64,
    trailing: f64,
    leading: f64,
    leading_tail: f64,
    tail: f64,
    continuation: f64,
    next_split: usize,
    next_nonzero: usize,
    nonnegative_suffix: bool,
}

pub(crate) struct KeepRun<'a> {
    group: &'a KeepWithNextGroup,
    members: Vec<KeepMember>,
    position: usize,
}

impl<'a> KeepRun<'a> {
    pub(crate) fn new(
        group: &'a KeepWithNextGroup,
        measured: &[MeasuredBlock],
    ) -> Result<Self, crate::LayoutError> {
        let mut members: Vec<KeepMember> = Vec::with_capacity(group.members.len());
        let mut splits = Vec::with_capacity(group.members.len());
        for &index in &group.members {
            #[cfg(test)]
            KEEP_WORK.with(|work| work.set(work.get() + 1));
            let (LayoutBlock::Paragraph(block), BlockExtent::Paragraph(measure)) =
                (&measured[index].block, &measured[index].measure)
            else {
                return Err(crate::LayoutError::Invalid(
                    "layoutParagraph: expected paragraph measure".into(),
                ));
            };
            let (before, tail) = member_spacing(measured, index, block, measure);
            let after = get_spacing_after(block);
            let trailing = paragraph_min_trailing_slice(block, measure);
            let owed = members.last().map_or(0.0, |member| member.after);
            members.push(KeepMember {
                before,
                after,
                trailing,
                leading: paragraph_min_leading_slice(block, measure),
                leading_tail: leading_slice_tail(block, measure),
                tail,
                continuation: before.max(owed) + trailing,
                next_split: group.members.len(),
                next_nonzero: group.members.len(),
                nonnegative_suffix: false,
            });
            splits.push(paragraph_can_split(block, measure));
        }
        let mut next_split = members.len();
        let mut next_nonzero = members.len();
        let mut nonnegative_suffix = true;
        for position in (0..members.len()).rev() {
            #[cfg(test)]
            KEEP_WORK.with(|work| work.set(work.get() + 1));
            let member = &mut members[position];
            member.next_split = next_split;
            member.next_nonzero = next_nonzero;
            if position + 1 == next_split {
                nonnegative_suffix = true;
            }
            member.nonnegative_suffix = nonnegative_suffix;
            nonnegative_suffix &= member.continuation.is_finite() && member.continuation >= 0.0;
            if member.continuation != 0.0 {
                next_nonzero = position;
            }
            if splits[position] {
                next_split = position;
            }
        }
        Ok(Self {
            group,
            members,
            position: 0,
        })
    }

    pub(crate) fn head_index(&self) -> usize {
        self.group.head_index
    }

    pub(crate) fn starting_at(&mut self, index: usize) {
        while self.group.members[self.position] < index {
            #[cfg(test)]
            KEEP_WORK.with(|work| work.set(work.get() + 1));
            self.position += 1;
        }
    }

    pub(crate) fn heights(
        &self,
        measured: &[MeasuredBlock],
        leading: impl Fn(f64) -> f64,
        deferred: f64,
        capacity: f64,
        split_first_row: bool,
        every_cell_starts: bool,
        lead_skip: f64,
        fresh_lead_skip: f64,
    ) -> Option<(f64, f64, f64)> {
        let start = self.position;
        let end = self.members[start].next_split;
        let follower = if end < self.members.len() {
            Some(self.group.members[end])
        } else {
            self.group.follower
        };
        let owed = self.members[end - 1].after;
        let witness = if end < self.members.len() {
            Some((
                self.members[end].before.max(owed) + self.members[end].leading,
                self.members[end].leading_tail,
            ))
        } else {
            follower_contribution(
                measured,
                follower,
                owed,
                capacity,
                split_first_row,
                every_cell_starts,
            )
        };
        let terminal_leading = witness.map_or(self.members[end - 1].tail, |(_, tail)| tail);
        #[cfg(test)]
        if KEEP_REFERENCE.with(|reference| reference.get()) {
            let index = self.group.members[start];
            let end = self.group.members.iter().copied().find(|&member| {
                KEEP_WORK.with(|work| work.set(work.get() + 1));
                member > index
                    && matches!(
                        (&measured[member].block, &measured[member].measure),
                        (LayoutBlock::Paragraph(block), BlockExtent::Paragraph(measure))
                            if paragraph_can_split(block, measure)
                    )
            });
            let members: Vec<_> = self
                .group
                .members
                .iter()
                .copied()
                .filter(|&member| {
                    KEEP_WORK.with(|work| work.set(work.get() + 1));
                    member >= index && end.is_none_or(|end| member < end)
                })
                .collect();
            let group = KeepWithNextGroup {
                head_index: index,
                tail_index: members.last().copied().unwrap_or(index),
                members,
                follower: end.or(self.group.follower),
            };
            let current = measure_keep_with_next_group_witnessing(
                &group,
                measured,
                leading,
                deferred,
                capacity,
                split_first_row,
                every_cell_starts,
            ) - lead_skip;
            let fresh = measure_keep_with_next_group_witnessing(
                &group,
                measured,
                |_| 0.0,
                0.0,
                capacity,
                split_first_row,
                every_cell_starts,
            ) - fresh_lead_skip;
            return Some((current, fresh, terminal_leading));
        }
        let head = &self.members[start];
        let measure = |first: f64, stop: bool| {
            let mut budget = 0.0;
            let mut position = start;
            while position < end {
                #[cfg(test)]
                KEEP_WORK.with(|work| work.set(work.get() + 1));
                let member = &self.members[position];
                budget += if position == start {
                    first
                } else {
                    member.continuation
                };
                if stop
                    && member.nonnegative_suffix
                    && witness.is_none_or(|(height, _)| height.is_finite() && height >= 0.0)
                    && budget - fresh_lead_skip - terminal_leading > capacity
                {
                    return None;
                }
                position = if budget.is_finite() {
                    member.next_nonzero.min(end)
                } else {
                    position + 1
                };
            }
            Some(witness.map_or(budget - terminal_leading, |(height, _)| budget + height))
        };
        let fresh = measure(0.0 + head.trailing, true)? - fresh_lead_skip;
        if fresh > capacity {
            return None;
        }
        let current =
            measure(leading(head.before).max(deferred) + head.trailing, false)? - lead_skip;
        Some((current, fresh, terminal_leading))
    }
}

/// The two indexes placement needs: groups by head block, and every non-head
/// member so the walk does not re-evaluate them. Both iterate in ascending
/// block order.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct KeepWithNextScan {
    /// Groups keyed by their leading block index.
    pub groups_by_head: BTreeMap<usize, KeepWithNextGroup>,
    /// Block indices that belong to a group but are not its head.
    pub interior_members: BTreeSet<usize>,
}

// true only for a paragraph block carrying a truthy keepNext flag
fn is_bound_paragraph(block: &LayoutBlock) -> bool {
    match block {
        LayoutBlock::Paragraph(p) => p.attrs.as_ref().and_then(|a| a.keep_next).unwrap_or(false),
        _ => false,
    }
}

/// Group every maximal run of consecutive keep-with-next paragraphs.
///
/// A run grows while the next block is another keep-with-next paragraph; it
/// ends at a break block, a non-paragraph block, a paragraph without keepNext,
/// a paragraph that starts a new page, or the end of the list. When the
/// terminator is a plain paragraph it becomes the run's follower, since the run
/// must land on the follower's page. A paragraph that starts a new page is
/// never a follower: Word lets the page break win over keepNext.
pub fn analyze_keep_with_next(measured: &[MeasuredBlock]) -> KeepWithNextScan {
    let marks = measured_section_break_marks(measured, None, None);
    analyze_keep_with_next_with_marks(measured, &marks)
}

pub(crate) fn analyze_keep_with_next_with_marks(
    measured: &[MeasuredBlock],
    section_marks: &[bool],
) -> KeepWithNextScan {
    let mut groups_by_head: BTreeMap<usize, KeepWithNextGroup> = BTreeMap::new();
    let mut interior_members: BTreeSet<usize> = BTreeSet::new();

    let mut cursor = 0usize;
    while cursor < measured.len() {
        if section_marks[cursor] || !is_bound_paragraph(&measured[cursor].block) {
            cursor += 1;
            continue;
        }

        let mut members: Vec<usize> = vec![cursor];
        let mut tail_index = cursor;
        let mut probe = cursor + 1;
        while probe < measured.len()
            && !section_marks[probe]
            && is_bound_paragraph(&measured[probe].block)
            && !paragraph_breaks_before(&measured[probe].block)
        {
            members.push(probe);
            tail_index = probe;
            probe += 1;
        }

        // A keep chain binds to the first unbreakable slice of any following
        // supported flow object. Forced/section breaks terminate it.
        let after_tail = tail_index + 1;
        let follower = if after_tail < measured.len()
            && !section_marks[after_tail]
            && !paragraph_breaks_before(&measured[after_tail].block)
            && match &measured[after_tail].block {
                LayoutBlock::Paragraph(_)
                | LayoutBlock::Table(_)
                | LayoutBlock::Image(_)
                | LayoutBlock::Shape(_)
                | LayoutBlock::Chart(_)
                | LayoutBlock::TextBox(_) => true,
                LayoutBlock::Reserved(reserved) => !crate::endnote_flow::is_flowed(reserved),
                _ => false,
            } {
            Some(after_tail)
        } else {
            None
        };

        for k in 1..members.len() {
            interior_members.insert(members[k]);
        }
        groups_by_head.insert(
            cursor,
            KeepWithNextGroup {
                head_index: cursor,
                tail_index,
                members,
                follower,
            },
        );

        cursor = tail_index + 1;
    }

    KeepWithNextScan {
        groups_by_head,
        interior_members,
    }
}

/// Whether widow/orphan control governs this paragraph: `w:widowControl`
/// (ECMA-376 §17.3.1.44) defaults on, and one line has nothing to protect.
pub fn paragraph_widow_control(block: &ParagraphBlock, measure: &ParagraphExtent) -> bool {
    measure.lines.len() >= WIDOW_CONTROL_MIN_LINES
        && block
            .attrs
            .as_ref()
            .and_then(|attrs| attrs.widow_control)
            .unwrap_or(true)
}

/// Whether a paragraph refuses every internal page break: `w:keepLines`, or
/// widow/orphan control on a paragraph too short to leave two lines on both
/// sides of one.
pub fn paragraph_is_unbreakable(block: &ParagraphBlock, measure: &ParagraphExtent) -> bool {
    block
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.keep_lines)
        .unwrap_or(false)
        || (paragraph_widow_control(block, measure)
            && measure.lines.len() < 2 * WIDOW_CONTROL_MIN_LINES)
}

pub(crate) fn paragraph_can_split(block: &ParagraphBlock, measure: &ParagraphExtent) -> bool {
    measure.lines.len() > 1 && !paragraph_is_unbreakable(block, measure)
}

/// Height (px) of the shortest leading slice a paragraph may legally place:
/// every line when it refuses to split, two under widow/orphan control, else
/// one. Placement and the keepNext witness both read this so they cannot
/// disagree about how much of a follower must come along.
pub fn paragraph_min_leading_slice(block: &ParagraphBlock, measure: &ParagraphExtent) -> f64 {
    slice_fit_height(block, &measure.lines[..minimum_slice_lines(block, measure)])
}

fn minimum_slice_lines(block: &ParagraphBlock, measure: &ParagraphExtent) -> usize {
    if paragraph_is_unbreakable(block, measure) {
        measure.lines.len()
    } else if paragraph_widow_control(block, measure) {
        WIDOW_CONTROL_MIN_LINES
    } else {
        measure.lines.len().min(1)
    }
}

fn leading_slice_tail(block: &ParagraphBlock, measure: &ParagraphExtent) -> f64 {
    measure.lines[..minimum_slice_lines(block, measure)]
        .last()
        .map_or(0.0, |line| trailing_leading(block, line))
}

fn member_spacing(
    measured: &[MeasuredBlock],
    index: usize,
    block: &ParagraphBlock,
    measure: &ParagraphExtent,
) -> (f64, f64) {
    let paragraph = page_break_paragraph(measured, index);
    if paragraph.is_some() {
        return (0.0, page_break_tail(paragraph));
    }
    let tail = measure
        .lines
        .last()
        .map_or(0.0, |line| trailing_leading(block, line));
    (get_spacing_before(block), tail)
}

pub(crate) fn paragraph_min_trailing_slice(
    block: &ParagraphBlock,
    measure: &ParagraphExtent,
) -> f64 {
    let lines = if paragraph_is_unbreakable(block, measure) {
        measure.lines.len()
    } else if paragraph_widow_control(block, measure) {
        WIDOW_CONTROL_MIN_LINES
    } else {
        1
    };
    measure
        .lines
        .iter()
        .rev()
        .take(lines)
        .map(|line| line.line_height + line.float_skip_before.unwrap_or(0.0))
        .sum()
}

/// Vertical space (px) the group needs for its keepNext contract to hold on a
/// single page, measured from a fresh cursor; see
/// [`measure_keep_with_next_group_at`].
pub fn measure_keep_with_next_group(group: &KeepWithNextGroup, measured: &[MeasuredBlock]) -> f64 {
    measure_keep_with_next_group_at(group, measured, |before| before, 0.0, f64::INFINITY)
}

/// Vertical space (px) the group needs below the cursor for its keepNext
/// contract to hold on a single page: the members' lines plus the follower's
/// witness slice, each gap collapsed to the larger of the space-after above
/// it and the space-before below it, as placement collapses them.
/// `leading` resolves the head's space-before at the cursor, `deferred` is
/// the space-after the cursor still owes the block above it, and `capacity`
/// is a blank page's content height, past which placement lets a table's
/// keep-with-next row chain split.
pub fn measure_keep_with_next_group_at(
    group: &KeepWithNextGroup,
    measured: &[MeasuredBlock],
    leading: impl Fn(f64) -> f64,
    deferred: f64,
    capacity: f64,
) -> f64 {
    measure_keep_with_next_group_witnessing(
        group, measured, leading, deferred, capacity, true, true,
    )
}

/// [`measure_keep_with_next_group_at`] with per-cell table witnesses only on
/// pages without float bands (`split_first_row`). Otherwise a headerless table
/// witnesses its whole first row unless taller than `capacity`.
/// `every_cell_starts` is [`RowBreaks::set_every_cell_starts`].
pub(crate) fn measure_keep_with_next_group_witnessing(
    group: &KeepWithNextGroup,
    measured: &[MeasuredBlock],
    leading: impl Fn(f64) -> f64,
    deferred: f64,
    capacity: f64,
    split_first_row: bool,
    every_cell_starts: bool,
) -> f64 {
    let mut budget = 0.0;
    let mut owed = deferred;
    let mut tail = 0.0;
    for (position, &index) in group.members.iter().enumerate() {
        #[cfg(test)]
        KEEP_WORK.with(|work| work.set(work.get() + 1));
        let MeasuredBlock { block, measure } = &measured[index];
        let (LayoutBlock::Paragraph(block), BlockExtent::Paragraph(measure)) = (block, measure)
        else {
            continue;
        };
        let (before, member_tail) = member_spacing(measured, index, block, measure);
        tail = member_tail;
        let before = if position == 0 {
            leading(before)
        } else {
            before
        };
        let lines = paragraph_min_trailing_slice(block, measure);
        budget += before.max(owed) + lines;
        owed = get_spacing_after(block);
    }

    match follower_contribution(
        measured,
        group.follower,
        owed,
        capacity,
        split_first_row,
        every_cell_starts,
    ) {
        Some((witness, _)) => budget + witness,
        None => budget - tail,
    }
}

fn follower_contribution(
    measured: &[MeasuredBlock],
    index: Option<usize>,
    owed: f64,
    capacity: f64,
    split_first_row: bool,
    every_cell_starts: bool,
) -> Option<(f64, f64)> {
    let index = index?;
    let paragraph = page_break_paragraph(measured, index);
    if let Some((_, line)) = paragraph {
        let tail = page_break_tail(paragraph);
        return Some((owed + (line.line_height - tail), tail));
    }
    let follower = measured.get(index);
    let witness = match follower.map(|mb| &mb.measure) {
        Some(BlockExtent::Paragraph(p)) if !p.lines.is_empty() => {
            match follower.map(|mb| &mb.block) {
                Some(LayoutBlock::Paragraph(block)) => paragraph_min_leading_slice(block, p),
                _ => p.lines[0].line_height,
            }
        }
        Some(BlockExtent::Table(table)) => match follower.map(|mb| &mb.block) {
            Some(LayoutBlock::Table(block)) => {
                table_leading_slice(block, table, capacity, split_first_row, every_cell_starts)
            }
            _ => 0.0,
        },
        Some(BlockExtent::Image(image)) => image.height,
        Some(BlockExtent::TextBox(text_box)) => text_box.height,
        _ => 0.0,
    };
    match follower.map(|mb| &mb.block) {
        Some(LayoutBlock::Paragraph(block)) => {
            let tail = match follower.map(|mb| &mb.measure) {
                Some(BlockExtent::Paragraph(measure)) => leading_slice_tail(block, measure),
                _ => 0.0,
            };
            Some((get_spacing_before(block).max(owed) + witness, tail))
        }
        _ if witness > 0.0 => Some((owed + witness, 0.0)),
        _ => None,
    }
}

/// Height (px) of the shortest first fragment placement gives a table: its
/// header band and first body slice (its first line when the paragraph rules
/// leave that row no break in the room under the band), or the smallest slice
/// of a headerless table's first row (the whole row when it cannot split, or
/// when `!split_first_row` and the row fits `capacity`), extended to the end
/// of any keep-with-next row chain starting in them that fits `capacity` along
/// with the rows above it. A floating table keeps its line slice, as it is not
/// placed in the flow.
/// Per-cell witnesses are used only when `split_first_row` (no float bands).
fn table_leading_slice(
    block: &TableBlock,
    measure: &TableExtent,
    capacity: f64,
    split_first_row: bool,
    every_cell_starts: bool,
) -> f64 {
    let breaks = RowBreaks::new(block, measure);
    breaks.set_every_cell_starts(every_cell_starts);
    if block.floating.is_some() {
        return first_table_fragment_height(block, measure, breaks.lines());
    }
    let mut first = first_table_fragment_height(block, measure, &breaks.kept);
    let headers = block
        .rows
        .iter()
        .take_while(|row| row.is_header.unwrap_or(false))
        .count();
    let oversized_first_row = measure
        .rows
        .first()
        .is_some_and(|row| row.height > capacity)
        && !block
            .rows
            .first()
            .is_some_and(|row| row.cant_split.unwrap_or(false) || row.is_exact_height());
    if headers == 0 && !measure.rows.is_empty() && (split_first_row || oversized_first_row) {
        first = breaks.fresh_slice(0, 0.0, capacity);
        if split_first_row {
            first = first.min(breaks.first_cell_slice(0, 0.0, capacity).unwrap_or(first));
        }
    } else if headers > 0
        && headers < measure.rows.len()
        && !block
            .rows
            .get(headers)
            .is_some_and(|row| row.cant_split.unwrap_or(false))
    {
        let band: f64 = measure.rows[..headers].iter().map(|row| row.height).sum();
        let body = if band <= capacity {
            capacity - band
        } else {
            capacity
        };
        if breaks.kept_oversized(headers, 0.0, body) {
            first = band + breaks.fresh_slice(headers, 0.0, body);
        }
        if split_first_row
            && band <= capacity
            && let Some(slice) = breaks.first_cell_slice(headers, 0.0, body)
        {
            first = first.min(band + slice);
        }
    }
    let band: f64 = measure
        .rows
        .iter()
        .take(headers)
        .map(|row| row.height)
        .sum();
    let mut top = 0.0;
    let mut slice = first;
    for (row, keep) in measure
        .rows
        .iter()
        .zip(crate::hooks::row_keep_chains(block, measure))
        .take(headers + 1)
    {
        let keep = crate::hooks::row_keep_height(
            keep,
            block,
            measure,
            &breaks,
            capacity,
            headers,
            if headers > 0 && band <= capacity {
                capacity - band
            } else {
                capacity
            },
            !split_first_row,
        );
        if keep > 0.0 && top + keep <= capacity {
            slice = slice.max(top + keep);
        }
        top += row.height;
    }
    slice
}

/// Whether a paragraph forbids splitting its own lines across a page (keepLines).
#[allow(dead_code)]
pub fn paragraph_keeps_lines(block: &LayoutBlock) -> bool {
    match block {
        LayoutBlock::Paragraph(p) => p.attrs.as_ref().and_then(|a| a.keep_lines) == Some(true),
        _ => false,
    }
}

/// Whether a paragraph must begin on a fresh page, and whether that is
/// because a hard `w:br w:type="page"` run opens it rather than
/// `w:pageBreakBefore`.
pub fn paragraph_breaks_before_run(block: &LayoutBlock) -> (bool, bool) {
    match block {
        LayoutBlock::Paragraph(p) => {
            let attrs = p.attrs.as_ref();
            (
                attrs.and_then(|a| a.page_break_before) == Some(true),
                attrs.and_then(|a| a.page_break_before_run) == Some(true),
            )
        }
        _ => (false, false),
    }
}

/// Whether a paragraph must begin on a fresh page, however it asked.
pub fn paragraph_breaks_before(block: &LayoutBlock) -> bool {
    let (property, run) = paragraph_breaks_before_run(block);
    property || run
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::break_policy::{KeepWithNextFit, keep_with_next_group_must_advance};
    use crate::types::{
        BlockId, ParagraphAttrs, ParagraphBlock, ParagraphExtent, ParagraphSpacing, Run,
        RunFormatting, SpacingExplicit, TextRun, TypesetRow,
    };

    fn text_run(text: &str) -> Run {
        Run::Text(TextRun {
            fmt: RunFormatting::default(),
            text: text.to_string(),
            pm_start: None,
            pm_end: None,
            inline_sdt_widget: None,
        })
    }

    fn paragraph(runs: Vec<Run>, attrs: Option<ParagraphAttrs>) -> LayoutBlock {
        LayoutBlock::Paragraph(ParagraphBlock {
            sdt_groups: None,
            id: BlockId::Num(0.0),
            para_id: None,
            runs,
            attrs,
            pm_start: None,
            pm_end: None,
        })
    }

    fn make_paragraph_block(text: &str, keep_next: bool) -> LayoutBlock {
        paragraph(
            vec![text_run(text)],
            Some(ParagraphAttrs {
                keep_next: if keep_next { Some(true) } else { None },
                ..Default::default()
            }),
        )
    }

    fn make_line(line_height: f64) -> TypesetRow {
        TypesetRow {
            line_height,
            marker_tab_offset: None,
            ..Default::default()
        }
    }

    fn make_paragraph_measure(lines: Vec<TypesetRow>) -> BlockExtent {
        let total_height = lines.iter().map(|l| l.line_height).sum();
        BlockExtent::Paragraph(ParagraphExtent {
            lines,
            total_height,
        })
    }

    fn make_empty_spaced_paragraph(
        spacing: (f64, f64),
        spacing_explicit: Option<(bool, bool)>,
    ) -> LayoutBlock {
        paragraph(
            vec![text_run("")],
            Some(ParagraphAttrs {
                keep_next: Some(true),
                spacing: Some(ParagraphSpacing {
                    before: Some(spacing.0),
                    after: Some(spacing.1),
                    ..Default::default()
                }),
                spacing_explicit: spacing_explicit.map(|(before, after)| SpacingExplicit {
                    before: Some(before),
                    after: Some(after),
                }),
                ..Default::default()
            }),
        )
    }

    fn to_measured_blocks(
        blocks: Vec<LayoutBlock>,
        measures: Vec<BlockExtent>,
    ) -> Vec<MeasuredBlock> {
        assert_eq!(blocks.len(), measures.len());
        blocks
            .into_iter()
            .zip(measures)
            .map(|(block, measure)| MeasuredBlock { block, measure })
            .collect()
    }

    #[test]
    fn a_paragraph_that_starts_a_new_page_ends_a_keep_with_next_run() {
        let page_break_before = |text: &str, keep_next: bool| {
            paragraph(
                vec![text_run(text)],
                Some(ParagraphAttrs {
                    keep_next: keep_next.then_some(true),
                    page_break_before: Some(true),
                    ..Default::default()
                }),
            )
        };
        let line = || make_paragraph_measure(vec![make_line(20.0)]);
        let measured = to_measured_blocks(
            vec![
                make_paragraph_block("Heading", true),
                page_break_before("Chapter", true),
                make_paragraph_block("Body", false),
                make_paragraph_block("Heading", true),
                page_break_before("Chapter", false),
                make_paragraph_block("Heading", true),
                paragraph(
                    vec![text_run("Chapter")],
                    Some(ParagraphAttrs {
                        page_break_before_run: Some(true),
                        ..Default::default()
                    }),
                ),
            ],
            vec![line(), line(), line(), line(), line(), line(), line()],
        );

        let scan = analyze_keep_with_next(&measured);
        let groups: Vec<(Vec<usize>, Option<usize>)> = scan
            .groups_by_head
            .values()
            .map(|group| (group.members.clone(), group.follower))
            .collect();
        assert_eq!(
            groups,
            vec![
                (vec![0], None),
                (vec![1], Some(2)),
                (vec![3], None),
                (vec![5], None)
            ]
        );
    }

    #[test]
    fn counts_inherited_after_spacing_on_an_empty_member_like_placement_does() {
        let blocks = vec![
            make_paragraph_block("Heading", true),
            make_empty_spaced_paragraph((150.0, 150.0), None),
            make_paragraph_block("Follower", false),
        ];
        let measures = vec![
            make_paragraph_measure(vec![make_line(20.0)]),
            make_paragraph_measure(vec![]),
            make_paragraph_measure(vec![make_line(20.0)]),
        ];
        let measured = to_measured_blocks(blocks, measures);

        let scan = analyze_keep_with_next(&measured);
        let group = scan.groups_by_head.get(&0);
        assert!(group.is_some());

        assert_eq!(
            measure_keep_with_next_group(group.unwrap(), &measured),
            190.0
        );
    }

    #[test]
    fn keeps_counting_explicit_spacing_on_an_empty_member() {
        let blocks = vec![
            make_paragraph_block("Heading", true),
            make_empty_spaced_paragraph((150.0, 150.0), Some((true, true))),
            make_paragraph_block("Follower", false),
        ];
        let measures = vec![
            make_paragraph_measure(vec![make_line(20.0)]),
            make_paragraph_measure(vec![]),
            make_paragraph_measure(vec![make_line(20.0)]),
        ];
        let measured = to_measured_blocks(blocks, measures);

        let scan = analyze_keep_with_next(&measured);
        let group = scan.groups_by_head.get(&0);
        assert!(group.is_some());

        // direct formatting survives on empty paragraphs: 20 + (150 + 0 + 150) + 20
        assert_eq!(
            measure_keep_with_next_group(group.unwrap(), &measured),
            340.0
        );
    }

    #[test]
    fn does_not_advance_a_group_that_fits_with_inherited_empty_after_spacing() {
        let blocks = vec![
            make_paragraph_block("Filler", false),
            make_paragraph_block("Heading", true),
            make_empty_spaced_paragraph((150.0, 150.0), None),
            make_paragraph_block("Follower", false),
        ];
        let measures = vec![
            make_paragraph_measure(vec![make_line(620.0)]),
            make_paragraph_measure(vec![make_line(20.0)]),
            make_paragraph_measure(vec![]),
            make_paragraph_measure(vec![make_line(20.0)]),
        ];
        let measured = to_measured_blocks(blocks, measures);

        let scan = analyze_keep_with_next(&measured);
        let group = scan
            .groups_by_head
            .get(&1)
            .expect("group headed at block 1");
        assert_eq!(group.members, vec![1, 2]);
        assert_eq!(group.follower, Some(3));

        let group_height = measure_keep_with_next_group(group, &measured);
        assert_eq!(group_height, 190.0);

        // content height 864 (1056 - 2*96); the 620px filler leaves 244 available
        assert!(!keep_with_next_group_must_advance(KeepWithNextFit {
            group_height,
            available_height: 244.0,
            page_content_height: 864.0,
            page_has_content: true,
        }));
    }

    fn make_heading_with_space_before(before: f64) -> LayoutBlock {
        paragraph(
            vec![text_run("Heading")],
            Some(ParagraphAttrs {
                keep_next: Some(true),
                keep_lines: Some(true),
                spacing: Some(ParagraphSpacing {
                    before: Some(before),
                    ..Default::default()
                }),
                ..Default::default()
            }),
        )
    }

    #[test]
    fn witnesses_a_follower_widow_control_refuses_to_split_in_full() {
        let blocks = vec![
            make_heading_with_space_before(18.6667),
            make_paragraph_block("Follower", false),
        ];
        let measures = vec![
            make_paragraph_measure(vec![make_line(18.4), make_line(18.4)]),
            make_paragraph_measure(vec![
                make_line(16.8667),
                make_line(16.8667),
                make_line(16.8667),
            ]),
        ];
        let measured = to_measured_blocks(blocks, measures);

        let scan = analyze_keep_with_next(&measured);
        let group = scan
            .groups_by_head
            .get(&0)
            .expect("group headed at block 0");

        // Three lines leave no legal internal break, so the witness is all of
        // them: 50.6001 + 18.6667 before + 36.8 heading.
        let group_height = measure_keep_with_next_group(group, &measured);
        assert!((group_height - 106.0668).abs() < 1e-3, "{group_height}");

        // oxi-en-legal-01 page 142: the pen stands at 885.68 px under a
        // 990 px content limit, so 104.32 px is left of an 835 px column.
        assert!(keep_with_next_group_must_advance(KeepWithNextFit {
            group_height,
            available_height: 104.32,
            page_content_height: 835.0,
            page_has_content: true,
        }));
    }

    #[test]
    fn witnesses_only_two_lines_of_a_follower_widow_control_can_split() {
        let blocks = vec![
            make_heading_with_space_before(18.6667),
            make_paragraph_block("Follower", false),
        ];
        let measures = vec![
            make_paragraph_measure(vec![make_line(18.4), make_line(18.4)]),
            make_paragraph_measure(vec![make_line(20.0); 4]),
        ];
        let measured = to_measured_blocks(blocks, measures);

        let scan = analyze_keep_with_next(&measured);
        let group = scan
            .groups_by_head
            .get(&0)
            .expect("group headed at block 0");

        let group_height = measure_keep_with_next_group(group, &measured);
        assert!((group_height - 95.4667).abs() < 1e-3, "{group_height}");
    }

    #[test]
    fn witnesses_one_line_when_the_follower_turns_widow_control_off() {
        let blocks = vec![
            make_heading_with_space_before(18.6667),
            paragraph(
                vec![text_run("Follower")],
                Some(ParagraphAttrs {
                    widow_control: Some(false),
                    ..Default::default()
                }),
            ),
        ];
        let measures = vec![
            make_paragraph_measure(vec![make_line(18.4), make_line(18.4)]),
            make_paragraph_measure(vec![make_line(16.8667); 3]),
        ];
        let measured = to_measured_blocks(blocks, measures);

        let scan = analyze_keep_with_next(&measured);
        let group = scan
            .groups_by_head
            .get(&0)
            .expect("group headed at block 0");

        let group_height = measure_keep_with_next_group(group, &measured);
        assert!((group_height - 72.3334).abs() < 1e-3, "{group_height}");
    }
}
