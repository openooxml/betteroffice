use crate::display_list::{
    BorderEdgeIn, CellPaint, DisplayBorderStyle, GridCell, TableBlockIn, TableCellIn, TableExtentIn,
    TableFragmentIn, TablePaintPlan, border_visible, borders_edge_equal, display_border_style,
};
use std::ops::Range;

fn border_number(b: &BorderEdgeIn) -> u8 {
    match b
        .ooxml_style
        .as_deref()
        .or(b.style.as_deref())
        .unwrap_or("single")
    {
        "single" | "solid" => 1,
        "thick" => 2,
        "double" => 3,
        "dotted" => 4,
        "dashed" => 5,
        "dotDash" => 6,
        "dotDotDash" => 7,
        "triple" => 8,
        "thinThickSmallGap" => 9,
        "thickThinSmallGap" => 10,
        "thinThickThinSmallGap" => 11,
        "thinThickMediumGap" => 12,
        "thickThinMediumGap" => 13,
        "thinThickThinMediumGap" => 14,
        "thinThickLargeGap" => 15,
        "thickThinLargeGap" => 16,
        "thinThickThinLargeGap" => 17,
        "wave" => 18,
        "doubleWave" => 19,
        "dashSmallGap" => 20,
        "dashDotStroked" => 21,
        "threeDEmboss" | "ridge" => 22,
        "threeDEngrave" | "groove" => 23,
        "outset" => 24,
        "inset" => 25,
        _ => 1,
    }
}

fn is_dot_dash_border(border_num: u8) -> bool {
    matches!(border_num, 4..=7 | 20 | 21)
}

fn border_brightness_key(edge: &BorderEdgeIn) -> (u32, u32, u32) {
    let (r, g, b) = edge
        .color
        .as_deref()
        .map(|raw| raw.strip_prefix('#').unwrap_or(raw))
        .filter(|hex| hex.len() == 6 && hex.bytes().all(|byte| byte.is_ascii_hexdigit()))
        .and_then(|hex| {
            Some((
                u32::from(u8::from_str_radix(&hex[0..2], 16).ok()?),
                u32::from(u8::from_str_radix(&hex[2..4], 16).ok()?),
                u32::from(u8::from_str_radix(&hex[4..6], 16).ok()?),
            ))
        })
        .unwrap_or((0, 0, 0));
    (r + b + 2 * g, b + 2 * g, g)
}

/// Resolves a shared cell edge from both neighbours per ECMA-376 Part 1 §17.4.66.
fn resolve_shared_border<'a>(
    first: Option<&'a BorderEdgeIn>,
    second: Option<&'a BorderEdgeIn>,
) -> Option<&'a BorderEdgeIn> {
    let first = first.filter(|edge| border_visible(edge));
    let second = second.filter(|edge| border_visible(edge));
    let (Some(a), Some(b)) = (first, second) else {
        return first.or(second);
    };
    let num_a = border_number(a);
    let num_b = border_number(b);
    let weight_a = a.width.unwrap_or(1.0) * f64::from(num_a);
    let weight_b = b.width.unwrap_or(1.0) * f64::from(num_b);
    if (weight_a - weight_b).abs() > 1e-9 {
        return if weight_a > weight_b {
            Some(a)
        } else {
            Some(b)
        };
    }
    let rank_a = (!is_dot_dash_border(num_a), num_a);
    let rank_b = (!is_dot_dash_border(num_b), num_b);
    if rank_a != rank_b {
        return if rank_a > rank_b { Some(a) } else { Some(b) };
    }
    if border_brightness_key(b) < border_brightness_key(a) {
        Some(b)
    } else {
        Some(a)
    }
}

impl TablePaintPlan {
    fn cell_at(&self, row: usize, col: usize) -> Option<&GridCell> {
        let cells = self.row_cells.get(row)?;
        let cell = cells.get(cells.partition_point(|cell| cell.end <= col))?;
        (cell.start <= col).then(|| &self.grid[cell.grid_index])
    }

    fn cell_starting_at(&self, row: usize, col: usize) -> Option<&GridCell> {
        self.cell_at(row, col).filter(|g| g.row_index == row)
    }

    /// The columns around `col` that the same cell holds in `row`, or the gap there.
    fn columns_held_with(&self, row: usize, col: usize) -> Range<usize> {
        let cells = self.row_cells.get(row).map_or(&[][..], Vec::as_slice);
        let next = cells.partition_point(|cell| cell.end <= col);
        match cells.get(next) {
            Some(cell) if cell.start <= col => cell.start..cell.end,
            after => {
                let start = cells[..next].last().map_or(0, |cell| cell.end);
                start..after.map_or(usize::MAX, |cell| cell.start)
            }
        }
    }

    fn right_neighbour(&self, g: &GridCell, row: usize, bidi: bool) -> Option<&GridCell> {
        let right_col = if bidi {
            g.column_index.checked_sub(1)?
        } else {
            g.column_index + g.col_span
        };
        let ng = self.cell_at(row, right_col)?;
        ((ng.x - (g.x + g.width)).abs() < 1e-4).then_some(ng)
    }

    /// The grid row this fragment paints directly below `g`: the next row in the same band, or
    /// the first body row under a repeated header band.
    fn row_painted_below(&self, g: &GridCell, frag: &TableFragmentIn) -> Option<usize> {
        let below_row = g.row_index + g.row_span;
        let body_end = frag.row_end.min(self.row_count);
        if g.row_index < self.header_row_count {
            if below_row < self.header_row_count {
                return Some(below_row);
            }
            return (below_row == self.header_row_count
                && frag.row_start >= self.header_row_count
                && frag.row_start < body_end
                && frag.clip_top.unwrap_or(0.0) == 0.0)
                .then_some(frag.row_start);
        }
        (below_row >= frag.row_start && below_row < body_end).then_some(below_row)
    }
}

/// Whether a grid cell is on the table's outer leading edge, whose border insets content.
pub(crate) fn is_first_grid_column(
    g: &GridCell,
    block: &TableBlockIn,
    measure: &TableExtentIn,
) -> bool {
    let row = &block.rows[g.row_index];
    if block.bidi == Some(true) {
        g.column_index + g.col_span + row.grid_after.unwrap_or(0).min(16_384) as usize
            >= measure.column_widths.len()
    } else {
        g.column_index == row.grid_before.unwrap_or(0).min(16_384) as usize
    }
}

pub(crate) struct FragmentBorders<'a> {
    pub(crate) plan: TablePaintPlan,
    frag: &'a TableFragmentIn,
    block: &'a TableBlockIn,
    measure: &'a TableExtentIn,
}

/// Resolves segments lazily in fragment paint order.
pub(crate) fn resolve_fragment_borders<'a>(
    frag: &'a TableFragmentIn,
    block: &'a TableBlockIn,
    measure: &'a TableExtentIn,
) -> FragmentBorders<'a> {
    FragmentBorders {
        plan: TablePaintPlan::new(frag, block, measure),
        frag,
        block,
        measure,
    }
}

pub(crate) struct CellBorders<'a> {
    fragment: &'a FragmentBorders<'a>,
    pub(crate) paint: &'a CellPaint,
    pub(crate) g: &'a GridCell,
    pub(crate) cell: &'a TableCellIn,
    pub(crate) cx: f64,
    pub(crate) cy: f64,
    pub(crate) clip_top_y: f64,
    pub(crate) is_first_col: bool,
}

impl FragmentBorders<'_> {
    pub(crate) fn cells(&self) -> impl Iterator<Item = CellBorders<'_>> {
        self.plan.paints.iter().map(move |paint| {
            let g = &self.plan.grid[paint.grid_index];
            let cell = &self.block.rows[g.row_index].cells[g.cell_index];
            let cx = self.frag.x + g.x;
            let cy = self.frag.y + paint.cell_y;
            let clip_top_y = self.plan.cell_clip_top(g);
            let is_first_col = is_first_grid_column(g, self.block, self.measure);
            CellBorders {
                fragment: self,
                paint,
                g,
                cell,
                cx,
                cy,
                clip_top_y,
                is_first_col,
            }
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Side {
    Top,
    Right,
    Bottom,
    Left,
}

pub(crate) struct Stroke<'a>(&'a BorderEdgeIn);

impl Stroke<'_> {
    pub(crate) fn style(&self) -> DisplayBorderStyle {
        display_border_style(self.0.style.as_deref())
    }

    pub(crate) fn width(&self) -> f64 {
        self.0.width.unwrap_or(1.0)
    }

    pub(crate) fn color(&self) -> String {
        self.0.color.clone().unwrap_or_else(|| "#000000".to_string())
    }
}

type Candidate<'a> = (&'a GridCell, &'a BorderEdgeIn);

fn winner<'a>(own: Option<Candidate<'a>>, facing: Option<Candidate<'a>>) -> Option<Candidate<'a>> {
    let edge = resolve_shared_border(own.map(|(_, e)| e), facing.map(|(_, e)| e))?;
    own.filter(|(_, e)| std::ptr::eq(*e, edge)).or(facing)
}

impl<'a> CellBorders<'a> {
    /// Visits clipped runs with their first winning cell, or no stroke for gridlines.
    pub(crate) fn for_each_segment<G>(
        &self,
        gridlines: Option<G>,
        mut visit: impl FnMut(Side, [f64; 4], Option<(&'a GridCell, Stroke<'a>)>),
    ) {
        let p = self;
        let plan = &self.fragment.plan;
        let frag = self.fragment.frag;
        let block = self.fragment.block;
        let measure = self.fragment.measure;
        let row_tops = &plan.row_tops;
        let carried = plan.carried;
        let (cx, cy) = (p.cx, p.cy);
        let (clip_top_y, clip_bottom_y) = (p.clip_top_y, plan.clip_bottom_y);
        let borders = p.cell.borders.as_ref();
        let bidi = block.bidi == Some(true);
        let gridlines = gridlines.filter(|_| block.gridlines == Some(true));
        let mut push_edge = |side, x1, y1: f64, x2, y2: f64, e: Option<Candidate<'a>>| {
            let visible = e.filter(|(_, e)| border_visible(e));
            if visible.is_none() && gridlines.is_none() {
                return;
            }
            let (y1c, y2c) = (y1.max(clip_top_y), y2.min(clip_bottom_y));
            if y1 != y2 && y2c - y1c <= 0.0 {
                return;
            }
            if y1 == y2 && (y1 < clip_top_y || y1 > clip_bottom_y) {
                return;
            }
            let (y1, y2) = if y1 == y2 { (y1, y2) } else { (y1c, y2c) };
            visit(side, [x1, y1, x2, y2], visible.map(|(g, e)| (g, Stroke(e))));
        };
        let right = |row| {
            plan.right_neighbour(p.g, row, bidi).and_then(|ng| {
                block.rows[ng.row_index].cells[ng.cell_index]
                    .borders
                    .as_ref()
                    .and_then(|b| b.left.as_ref())
                    .map(|e| (ng, e))
            })
        };
        if p.paint.is_first_row {
            let e = borders.and_then(|b| b.top.as_ref());
            let starts_table = if carried {
                plan.header_row_count > 0
            } else {
                frag.clip_top.unwrap_or(0.0) == 0.0
            };
            let inset = match e {
                Some(e) if p.g.row_index == 0 && starts_table => e.width.unwrap_or(1.0) / 2.0,
                _ => 0.0,
            };
            push_edge(
                Side::Top,
                cx,
                cy + inset,
                cx + p.g.width,
                cy + inset,
                e.map(|e| (p.g, e)),
            );
        }
        let own_right = borders.and_then(|b| b.right.as_ref()).map(|e| (p.g, e));
        let span_end_row = (p.g.row_index + p.g.row_span).min(block.rows.len());
        if p.g.row_span <= 1 || span_end_row <= p.g.row_index + 1 {
            let neighbour_left = right(p.g.row_index);
            let e = winner(own_right, neighbour_left);
            push_edge(
                Side::Right,
                cx + p.g.width,
                cy,
                cx + p.g.width,
                cy + p.paint.cell_h,
                e,
            );
        } else {
            let base_top = row_tops.get(p.g.row_index).copied().unwrap_or(0.0);
            let mut run_start_row = p.g.row_index;
            let first_left = right(p.g.row_index);
            let mut run_resolved = winner(own_right, first_left);
            let mut uniform = true;
            for r in (p.g.row_index + 1)..span_end_row {
                let next_left = right(r);
                let next_resolved = winner(own_right, next_left);
                if !borders_edge_equal(
                    run_resolved.map(|(_, e)| e),
                    next_resolved.map(|(_, e)| e),
                ) {
                    uniform = false;
                    let y1 =
                        cy + (row_tops.get(run_start_row).copied().unwrap_or(base_top) - base_top);
                    let y2 = cy + (row_tops.get(r).copied().unwrap_or(base_top) - base_top);
                    push_edge(
                        Side::Right,
                        cx + p.g.width,
                        y1,
                        cx + p.g.width,
                        y2,
                        run_resolved,
                    );
                    run_start_row = r;
                    run_resolved = next_resolved;
                }
            }
            let y1 = if uniform {
                cy
            } else {
                cy + (row_tops.get(run_start_row).copied().unwrap_or(base_top) - base_top)
            };
            push_edge(
                Side::Right,
                cx + p.g.width,
                y1,
                cx + p.g.width,
                cy + p.paint.cell_h,
                run_resolved,
            );
        }
        let own_bottom = borders.and_then(|b| b.bottom.as_ref()).map(|e| (p.g, e));
        let bottom_y = |e: Option<Candidate<'_>>| {
            if plan.full_bottom_border && p.g.row_index + p.g.row_span >= block.rows.len() {
                frag.y + frag.height - e.map_or(0.0, |(_, e)| e.width.unwrap_or(1.0)) / 2.0
            } else {
                cy + p.paint.cell_h
            }
        };
        let below_row = plan.row_painted_below(p.g, frag);
        let below = |col| {
            below_row
                .and_then(|row| plan.cell_starting_at(row, col))
                .and_then(|ng| {
                    block.rows[ng.row_index].cells[ng.cell_index]
                        .borders
                        .as_ref()
                        .and_then(|b| b.top.as_ref())
                        .map(|e| (ng, e))
                })
        };
        if below_row.is_none() {
            let y = bottom_y(own_bottom);
            push_edge(Side::Bottom, cx, y, cx + p.g.width, y, own_bottom);
        } else if p.g.col_span <= 1 {
            let neighbour_top = below(p.g.column_index);
            let e = winner(own_bottom, neighbour_top);
            let y = bottom_y(e);
            push_edge(Side::Bottom, cx, y, cx + p.g.width, y, e);
        } else {
            let col_at = |offset: usize| {
                if bidi {
                    p.g.column_index + p.g.col_span - 1 - offset
                } else {
                    p.g.column_index + offset
                }
            };
            let col_width = |col: usize| measure.column_widths.get(col).copied().unwrap_or(0.0);
            let first_col = col_at(0);
            let first_top = below(first_col);
            let mut run_resolved = winner(own_bottom, first_top);
            let mut run_x1 = cx;
            let mut cursor_x = cx + col_width(first_col);
            let mut uniform = true;
            let held_with = |col| below_row.map_or(0..0, |row| plan.columns_held_with(row, col));
            let mut resolved_columns = held_with(first_col);
            for offset in 1..p.g.col_span {
                let c = col_at(offset);
                if resolved_columns.contains(&c) {
                    cursor_x += col_width(c);
                    continue;
                }
                resolved_columns = held_with(c);
                let next_top = below(c);
                let next_resolved = winner(own_bottom, next_top);
                if !borders_edge_equal(
                    run_resolved.map(|(_, e)| e),
                    next_resolved.map(|(_, e)| e),
                ) {
                    uniform = false;
                    let y = bottom_y(run_resolved);
                    push_edge(Side::Bottom, run_x1, y, cursor_x, y, run_resolved);
                    run_x1 = cursor_x;
                    run_resolved = next_resolved;
                }
                cursor_x += col_width(c);
            }
            let y = bottom_y(run_resolved);
            let x2 = if uniform { cx + p.g.width } else { cursor_x };
            push_edge(Side::Bottom, run_x1, y, x2, y, run_resolved);
        }
        if p.is_first_col {
            push_edge(
                Side::Left,
                cx,
                cy,
                cx,
                cy + p.paint.cell_h,
                borders.and_then(|b| b.left.as_ref()).map(|e| (p.g, e)),
            );
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn shared_border_resolver_matches_word_conflict_and_equal_weight_rules() {
        let edge = |ooxml: &str, sz: u32, color: &str| -> BorderEdgeIn {
            let style = match ooxml {
                "double" | "triple" | "thinThickSmallGap" => "double",
                "dotted" => "dotted",
                "dashed" => "dashed",
                "nil" | "none" => "none",
                _ => "solid",
            };
            serde_json::from_value(json!({
                "color": format!("#{color}"),
                "style": style,
                "ooxmlStyle": ooxml,
                "width": f64::from(sz) / 6.0,
            }))
            .unwrap()
        };
        let (red, blue, gray, black) = ("FF0000", "0000FF", "808080", "000000");
        let cases: &[((&str, u32, &str), (&str, u32, &str), bool)] = &[
            (("single", 4, red), ("single", 24, blue), false),
            (("double", 4, red), ("single", 8, blue), true),
            (("single", 12, gray), ("single", 12, black), false),
            (("single", 24, red), ("single", 4, blue), true),
            (("single", 12, red), ("double", 4, blue), false),
            (("double", 4, red), ("single", 12, blue), true),
            (("dotted", 6, red), ("double", 8, blue), false),
            (("dotted", 3, red), ("single", 12, blue), false),
            (("single", 12, red), ("dotted", 3, blue), true),
            (("dashed", 6, red), ("double", 10, blue), false),
            (("dotted", 6, red), ("thick", 12, blue), false),
            (("thick", 6, red), ("single", 12, blue), true),
            (("triple", 3, red), ("double", 8, blue), true),
            (("thinThickSmallGap", 4, red), ("double", 12, blue), true),
            (("dashed", 4, red), ("dotted", 5, blue), true),
            (("single", 12, red), ("single", 12, blue), true),
            (("nil", 0, black), ("single", 6, black), false),
            (("single", 6, black), ("nil", 0, black), true),
        ];
        for &(left, right, left_wins) in cases {
            let l = edge(left.0, left.1, left.2);
            let r = edge(right.0, right.1, right.2);
            let expected = if left_wins { &l } else { &r };
            let resolved = resolve_shared_border(Some(&l), Some(&r)).expect("visible winner");
            assert_eq!(resolved, expected, "{left:?} vs {right:?}");
        }
        let odd = edge("single", 12, "\u{20ac}\u{20ac}");
        assert!(resolve_shared_border(Some(&odd), Some(&odd)).is_some());
        let nil = edge("nil", 0, black);
        assert!(resolve_shared_border(Some(&nil), None).is_none());
        assert!(resolve_shared_border(None, Some(&nil)).is_none());
    }

    #[test]
    fn identical_edges_keep_the_first_edge() {
        let red: BorderEdgeIn = serde_json::from_value(json!({
            "style": "single", "width": 2.0, "color": "#FF0000"
        }))
        .unwrap();
        let same = red.clone();
        let selected = resolve_shared_border(Some(&red), Some(&same)).unwrap();
        assert!(std::ptr::eq(selected, &red));
    }

    #[test]
    fn merged_cell_splits_its_right_edge_and_clips_the_first_run() {
        let block = serde_json::from_value(json!({
            "id": 0, "gridlines": true,
            "rows": [
                {"cells": [
                    {"rowSpan": 2, "borders": {"right": {"width": 2}}},
                    {"borders": {"left": {"width": 3}}}
                ]},
                {"cells": [{"borders": {"left": {"width": 1}}}]}
            ]
        }))
        .unwrap();
        let measure = serde_json::from_value(json!({
            "columnWidths": [20, 30], "rows": [{"height": 10}, {"height": 12}]
        }))
        .unwrap();
        let frag = serde_json::from_value(json!({
            "blockId": 0, "rowStart": 0, "rowEnd": 2, "clipTop": 4
        }))
        .unwrap();
        let borders = resolve_fragment_borders(&frag, &block, &measure);
        let merged = borders.cells().next().unwrap();
        let mut segments = Vec::new();
        merged.for_each_segment(Some(()), |side, coords, visible| {
            let source =
                visible.map(|(cell, stroke)| (cell.row_index, cell.cell_index, stroke.width()));
            segments.push((side, coords, source));
        });
        assert_eq!(
            segments,
            [
                (Side::Right, [20.0, 0.0, 20.0, 6.0], Some((0, 1, 3.0))),
                (Side::Right, [20.0, 6.0, 20.0, 18.0], Some((0, 0, 2.0))),
                (Side::Bottom, [0.0, 18.0, 20.0, 18.0], None),
                (Side::Left, [0.0, 0.0, 0.0, 18.0], None),
            ]
        );
    }

    #[test]
    fn repeated_header_resolves_bottom_segments_in_visual_order() {
        let block = serde_json::from_value(json!({
            "id": 0, "bidi": true,
            "rows": [
                {"cells": [{"colSpan": 2, "borders": {"bottom": {"width": 1}}}]},
                {"cells": []},
                {"cells": [
                    {"borders": {"top": {"style": "double", "width": 2, "color": "#123456"}}},
                    {"borders": {"top": {"style": "triple", "width": 3}}}
                ]}
            ]
        }))
        .unwrap();
        let measure = serde_json::from_value(json!({
            "columnWidths": [30, 20],
            "rows": [{"height": 10}, {"height": 10}, {"height": 10}]
        }))
        .unwrap();
        let mut frag: TableFragmentIn = serde_json::from_value(json!({
            "blockId": 0, "rowStart": 2, "rowEnd": 3,
            "carriedFromPrev": true, "headerRowCount": 1
        }))
        .unwrap();
        let segments = |frag: &TableFragmentIn| {
            let borders = resolve_fragment_borders(frag, &block, &measure);
            let header = borders.cells().next().unwrap();
            let mut bottom = Vec::new();
            header.for_each_segment(None::<()>, |side, coords, visible| {
                if side == Side::Bottom {
                    let (source, stroke) = visible.unwrap();
                    bottom.push((
                        coords,
                        (source.row_index, source.cell_index),
                        stroke.style(),
                        stroke.width(),
                        stroke.color(),
                    ));
                }
            });
            bottom
        };
        assert_eq!(
            segments(&frag),
            [
                (
                    [0.0, 10.0, 20.0, 10.0],
                    (2, 1),
                    DisplayBorderStyle::Triple,
                    3.0,
                    "#000000".to_string(),
                ),
                (
                    [20.0, 10.0, 50.0, 10.0],
                    (2, 0),
                    DisplayBorderStyle::Double,
                    2.0,
                    "#123456".to_string(),
                ),
            ]
        );
        frag.clip_top = Some(2.0);
        assert_eq!(
            segments(&frag),
            [(
                [0.0, 10.0, 50.0, 10.0],
                (0, 0),
                DisplayBorderStyle::Solid,
                1.0,
                "#000000".to_string(),
            )]
        );
    }
}
