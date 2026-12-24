use super::*;
use xlsx_model::styles::Border;
use xlsx_model::workbook::{ColStyle, FreezePane};

fn workbook(merge: &str) -> Workbook {
    let mut sheet = Sheet::new("Merged");
    sheet.merges.push(CellRange::parse_a1(merge).unwrap());
    for index in 0..8 {
        sheet.col_widths.insert(index, 10.0);
        sheet.row_heights.insert(index, 15.0);
    }
    let mut wb = Workbook::default();
    wb.sheets.push(sheet);
    wb
}

fn viewport(geom: &GridGeometry) -> Viewport {
    Viewport {
        x: 0.0,
        y: 0.0,
        width: geom.col_x(7),
        height: geom.row_y(7),
    }
}

fn original_grid_commands(
    rows: &AxisLayout,
    cols: &AxisLayout,
    print: Option<(&PrintMetrics, bool)>,
) -> Vec<DrawCmd> {
    let gridline_color: Arc<str> = if print.is_some() {
        TEXT_COLOR
    } else {
        GRIDLINE_COLOR
    }
    .into();
    let mut grid_commands = Vec::new();
    let grid_offset = print.map_or(0.0, |(m, _)| 48.0 / m.dpi);
    let row_offsets = rows.offsets();
    let col_offsets = cols.offsets();
    let top = row_offsets.first().copied().unwrap_or(0.0);
    let bottom = row_offsets.last().copied().unwrap_or(0.0);
    let left = col_offsets.first().copied().unwrap_or(0.0);
    let right = col_offsets.last().copied().unwrap_or(0.0);
    for &x in &col_offsets {
        grid_commands.push(DrawCmd::Line {
            x1: x + grid_offset,
            y1: top + grid_offset,
            x2: x + grid_offset,
            y2: bottom + grid_offset,
            width: print.map_or(GRIDLINE_WIDTH, |(m, _)| 96.0 / m.dpi),
            color: gridline_color.clone(),
            style: None,
            rail: None,
            clip: None,
        });
    }
    for &y in &row_offsets {
        grid_commands.push(DrawCmd::Line {
            x1: left + grid_offset,
            y1: y + grid_offset,
            x2: right + grid_offset,
            y2: y + grid_offset,
            width: print.map_or(GRIDLINE_WIDTH, |(m, _)| 96.0 / m.dpi),
            color: gridline_color.clone(),
            style: None,
            rail: None,
            clip: None,
        });
    }
    grid_commands
}

fn frame_lines(wb: &Workbook, vp: &Viewport, print: Option<(&PrintMetrics, bool)>) -> Vec<DrawCmd> {
    build_frame(
        wb,
        SheetId(0),
        vp,
        &[],
        &[],
        |chart| {
            Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                part: chart.part.clone(),
            })
        },
        print,
    )
    .unwrap()
    .commands
    .into_iter()
    .filter(|command| matches!(command, DrawCmd::Line { .. }))
    .collect()
}

fn append_frame_edges(
    commands: &mut Vec<DrawCmd>,
    rows: &AxisLayout,
    cols: &AxisLayout,
    vp: &Viewport,
    print: Option<(&PrintMetrics, bool)>,
) {
    if let Some((metrics, true)) = print {
        let width = 96.0 / metrics.dpi;
        let offset = width / 2.0;
        for (x1, y1, x2, y2) in [
            (offset, offset, vp.width + offset, offset),
            (offset, offset, offset, vp.height + offset),
            (
                offset,
                vp.height + offset,
                vp.width + offset,
                vp.height + offset,
            ),
            (
                vp.width + offset,
                offset,
                vp.width + offset,
                vp.height + offset,
            ),
        ] {
            commands.push(DrawCmd::Line {
                x1,
                y1,
                x2,
                y2,
                width,
                color: TEXT_COLOR.into(),
                style: None,
                rail: None,
                clip: None,
            });
        }
    }
    if let Some(x) = cols.divider {
        commands.push(DrawCmd::Line {
            x1: x,
            y1: 0.0,
            x2: x,
            y2: vp.height,
            width: PANE_DIVIDER_WIDTH,
            color: PANE_DIVIDER_COLOR.into(),
            style: None,
            rail: None,
            clip: None,
        });
    }
    if let Some(y) = rows.divider {
        commands.push(DrawCmd::Line {
            x1: 0.0,
            y1: y,
            x2: vp.width,
            y2: y,
            width: PANE_DIVIDER_WIDTH,
            color: PANE_DIVIDER_COLOR.into(),
            style: None,
            rail: None,
            clip: None,
        });
    }
}

fn print_metrics(dpi: f32) -> PrintMetrics {
    PrintMetrics {
        dpi,
        max_digit_width: 6.0,
        default_row_height_pt: 15.0,
        default_column_width: None,
        font_size_pt: 11.0,
        font_family: "Calibri".into(),
        font_ascent: 10.0,
        font_descent: 3.0,
    }
}

fn assert_original_grid(wb: &Workbook, vp: &Viewport, print: Option<(&PrintMetrics, bool)>) {
    let geom = print.map_or_else(
        || GridGeometry::new(&wb.sheets[0], &wb.styles),
        |(metrics, _)| GridGeometry::for_print(&wb.sheets[0], &wb.styles, metrics),
    );
    let (rows, cols, _, _) = viewport_axes(&wb.sheets[0], vp, &geom, print.is_some(), None);
    let mut expected = if print.is_some_and(|(_, gridlines)| !gridlines) {
        Vec::new()
    } else {
        original_grid_commands(&rows, &cols, print)
    };
    append_frame_edges(&mut expected, &rows, &cols, vp, print);
    assert_eq!(frame_lines(wb, vp, print), expected);
}

#[test]
fn no_merges_match_original_grid_order_extents_and_multiplicity() {
    for (frozen_rows, frozen_cols) in [(0, 0), (2, 0), (0, 2), (2, 2)] {
        for hidden in [false, true] {
            let mut wb = workbook("B2:D4");
            wb.sheets[0].merges.clear();
            if frozen_rows > 0 || frozen_cols > 0 {
                wb.sheets[0].freeze_pane = Some(FreezePane::new(
                    frozen_rows,
                    frozen_cols,
                    CellRef::new(4, 4),
                ));
            }
            if hidden {
                wb.sheets[0].col_widths.insert(5, 0.0);
                wb.sheets[0].row_heights.insert(5, 0.0);
            }
            let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
            for (x, y) in [(0.25, 0.25), (geom.col_x(3) + 0.25, geom.row_y(3) + 0.25)] {
                let vp = Viewport {
                    x,
                    y,
                    width: geom.col_x(7) - 0.5,
                    height: geom.row_y(7) - 0.5,
                };
                assert_original_grid(&wb, &vp, None);
                for (width, height) in [(0.0, vp.height), (vp.width, 0.0), (0.0, 0.0)] {
                    assert_original_grid(
                        &wb,
                        &Viewport {
                            width,
                            height,
                            ..vp
                        },
                        None,
                    );
                }
            }
        }
    }
}

#[test]
fn no_merges_match_original_print_grid_at_two_dpis() {
    let mut wb = workbook("B2:D4");
    wb.sheets[0].merges.clear();
    wb.sheets[0].freeze_pane = Some(FreezePane::new(2, 2, CellRef::new(4, 4)));
    wb.sheets[0].col_widths.insert(3, 0.0);
    wb.sheets[0].row_heights.insert(1, 0.0);
    for dpi in [72.0, 144.0] {
        let metrics = print_metrics(dpi);
        for gridlines in [false, true] {
            let vp = Viewport {
                x: 0.25,
                y: 0.25,
                width: 400.0,
                height: 40.0,
            };
            assert_original_grid(&wb, &vp, Some((&metrics, gridlines)));
            for (width, height) in [(0.0, vp.height), (vp.width, 0.0), (0.0, 0.0)] {
                assert_original_grid(
                    &wb,
                    &Viewport {
                        width,
                        height,
                        ..vp
                    },
                    Some((&metrics, gridlines)),
                );
            }
        }
    }
}

fn assert_merge_subtraction(
    wb: &Workbook,
    vp: &Viewport,
    geom: &GridGeometry,
    print: Option<(&PrintMetrics, bool)>,
    interior: [(f32, f32); 2],
) {
    let (rows, cols, _, _) = viewport_axes(&wb.sheets[0], vp, geom, print.is_some(), None);
    let reference = original_grid_commands(&rows, &cols, print);
    let col_boundaries: Vec<_> = std::iter::once(cols.tracks[0].index)
        .chain(cols.tracks.iter().map(|track| track.index + 1))
        .collect();
    let row_boundaries = std::iter::once(rows.tracks[0].index)
        .chain(rows.tracks.iter().map(|track| track.index + 1));
    let boundaries = col_boundaries
        .iter()
        .map(|&index| (true, index))
        .chain(row_boundaries.map(|index| (false, index)));
    let offset = print.map_or(0.0, |(metrics, _)| 48.0 / metrics.dpi);
    let mut expected = Vec::new();
    for (command, (vertical, index)) in reference.into_iter().zip(boundaries) {
        let position = match &command {
            DrawCmd::Line { x1, y1, .. } => {
                if vertical {
                    *x1
                } else {
                    *y1
                }
            }
            _ => unreachable!(),
        };
        let (axis_start, axis_end) = interior[usize::from(!vertical)];
        if !(2..=3).contains(&index)
            || position <= axis_start + offset
            || position >= axis_end + offset
        {
            expected.push(command);
            continue;
        }
        let (lower, upper) = interior[usize::from(vertical)];
        let (lower, upper) = (lower + offset, upper + offset);
        let mut before = command.clone();
        let mut after = command;
        if let DrawCmd::Line { x1, y1, x2, y2, .. } = &mut before {
            let start = if vertical { *y1 } else { *x1 };
            if lower > start {
                if vertical {
                    *y2 = lower;
                } else {
                    *x2 = lower;
                }
                expected.push(before);
            }
        }
        if let DrawCmd::Line { x1, y1, x2, y2, .. } = &mut after {
            let end = if vertical { *y2 } else { *x2 };
            if upper < end {
                if vertical {
                    *y1 = upper;
                } else {
                    *x1 = upper;
                }
                expected.push(after);
            }
        }
    }
    append_frame_edges(&mut expected, &rows, &cols, vp, print);
    assert_eq!(frame_lines(wb, vp, print), expected);
}

#[test]
fn merge_changes_only_crossing_strokes_by_exact_interval_subtraction() {
    for frozen in [false, true] {
        let mut wb = workbook("B2:D4");
        wb.sheets[0].col_widths.insert(2, 0.0);
        wb.sheets[0].row_heights.insert(2, 0.0);
        if frozen {
            wb.sheets[0].freeze_pane = Some(FreezePane::new(2, 2, CellRef::new(2, 2)));
        }
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        for (x, y) in [(0.25, 0.25), (geom.col_x(2) + 0.25, geom.row_y(2) + 0.25)]
            .into_iter()
            .take(if frozen { 1 } else { 2 })
        {
            let vp = Viewport {
                x,
                y,
                ..viewport(&geom)
            };
            let left = geom.col_x(1) - if frozen { 0.0 } else { vp.x };
            let top = geom.row_y(1) - if frozen { 0.0 } else { vp.y };
            assert_merge_subtraction(
                &wb,
                &vp,
                &geom,
                None,
                [(left, geom.col_x(4) - vp.x), (top, geom.row_y(4) - vp.y)],
            );
        }
    }
    let wb = workbook("B2:D4");
    for dpi in [72.0, 144.0] {
        let metrics = print_metrics(dpi);
        let geom = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
        let vp = Viewport {
            x: 0.25,
            y: 0.25,
            width: geom.col_x(5) - 0.5,
            height: geom.row_y(5) - 0.5,
        };
        assert_merge_subtraction(
            &wb,
            &vp,
            &geom,
            Some((&metrics, true)),
            [
                (geom.col_x(1) - vp.x, geom.col_x(4) - vp.x),
                (geom.row_y(1) - vp.y, geom.row_y(4) - vp.y),
            ],
        );
        assert!(frame_lines(&wb, &vp, Some((&metrics, false))).is_empty());
    }
}

fn line_covers(dl: &DisplayList, x: f32, y: f32) -> bool {
    dl.commands.iter().any(|cmd| match cmd {
        DrawCmd::Line { x1, y1, x2, y2, .. } => {
            let vertical = (x1 - x2).abs() < 0.01 && (x - x1).abs() < 0.01;
            let horizontal = (y1 - y2).abs() < 0.01 && (y - y1).abs() < 0.01;
            (vertical || horizontal)
                && x >= x1.min(*x2) - 0.01
                && x <= x1.max(*x2) + 0.01
                && y >= y1.min(*y2) - 0.01
                && y <= y1.max(*y2) + 0.01
        }
        _ => false,
    })
}

fn assert_merge_edges(dl: &DisplayList, left: f32, top: f32, right: f32, bottom: f32) {
    let x = (left + right) / 2.0;
    let y = (top + bottom) / 2.0;
    for (x, y) in [(left, y), (right, y), (x, top), (x, bottom)] {
        assert!(line_covers(dl, x, y), "missing merge edge at ({x}, {y})");
    }
}

#[test]
fn empty_merge_preserves_outer_edges_and_grid_continuations() {
    let wb = workbook("B2:C3");
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let dl = build_display_list(&wb, SheetId(0), &viewport(&geom)).unwrap();
    for row in [1.25, 1.75, 2.25, 2.75] {
        assert!(!line_covers(&dl, geom.col_x(2), geom.row_y(1) * row));
    }
    for col in [1.25, 1.75, 2.25, 2.75] {
        assert!(!line_covers(&dl, geom.col_x(1) * col, geom.row_y(2)));
    }
    assert_merge_edges(
        &dl,
        geom.col_x(1),
        geom.row_y(1),
        geom.col_x(3),
        geom.row_y(3),
    );
    for (x, y) in [
        (geom.col_x(2), geom.row_y(1) / 2.0),
        (geom.col_x(2), (geom.row_y(3) + geom.row_y(4)) / 2.0),
        (geom.col_x(1) / 2.0, geom.row_y(2)),
        ((geom.col_x(3) + geom.col_x(4)) / 2.0, geom.row_y(2)),
    ] {
        assert!(line_covers(&dl, x, y));
    }
}

#[test]
fn adjacent_merges_union_their_blocked_grid_intervals() {
    let mut wb = workbook("B2:C3");
    wb.sheets[0]
        .merges
        .push(CellRange::parse_a1("B4:C5").unwrap());
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let dl = build_display_list(&wb, SheetId(0), &viewport(&geom)).unwrap();
    for row in 1..5 {
        let y = (geom.row_y(row) + geom.row_y(row + 1)) / 2.0;
        assert!(!line_covers(&dl, geom.col_x(2), y));
    }
    assert!(!line_covers(&dl, geom.col_x(2), geom.row_y(3) - 0.1));
    assert!(!line_covers(&dl, geom.col_x(2), geom.row_y(3) + 0.1));
    assert!(line_covers(&dl, geom.col_x(2), geom.row_y(1) / 2.0));
    assert!(line_covers(
        &dl,
        geom.col_x(2),
        (geom.row_y(5) + geom.row_y(6)) / 2.0,
    ));
    assert!(line_covers(
        &dl,
        (geom.col_x(1) + geom.col_x(2)) / 2.0,
        geom.row_y(3),
    ));
}

#[test]
fn scrolled_out_merge_anchor_suppresses_grid_with_fractional_scroll() {
    let wb = workbook("B2:D4");
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let mut vp = viewport(&geom);
    vp.x = geom.col_x(2) + 0.25;
    vp.y = geom.row_y(2) + 0.75;
    let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
    let x = geom.col_x(3) - vp.x;
    let y = geom.row_y(3) - vp.y;
    assert!(!line_covers(&dl, x, y / 2.0));
    assert!(!line_covers(&dl, x / 2.0, y));
    assert!(line_covers(
        &dl,
        x,
        (geom.row_y(4) + geom.row_y(5)) / 2.0 - vp.y,
    ));
    assert!(line_covers(
        &dl,
        (geom.col_x(4) + geom.col_x(5)) / 2.0 - vp.x,
        y,
    ));
    assert!(line_covers(&dl, geom.col_x(4) - vp.x, y / 2.0));
    assert!(line_covers(&dl, x / 2.0, geom.row_y(4) - vp.y));
}

#[test]
fn merge_crossing_frozen_splits_suppresses_each_pane_band() {
    let mut wb = workbook("A1:F6");
    wb.sheets[0].freeze_pane = Some(FreezePane::new(2, 2, CellRef::new(4, 4)));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let mut vp = viewport(&geom);
    vp.x = geom.col_x(1) * 2.25;
    vp.y = geom.row_y(1) * 2.25;
    let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
    let body_x = geom.col_x(5) - vp.x;
    let body_y = geom.row_y(5) - vp.y;
    for x in [geom.col_x(1), body_x] {
        for y in [
            geom.row_y(1) / 2.0,
            (geom.row_y(5) + geom.row_y(6)) / 2.0 - vp.y,
        ] {
            assert!(!line_covers(&dl, x, y));
        }
    }
    for y in [geom.row_y(1), body_y] {
        for x in [
            geom.col_x(1) / 2.0,
            (geom.col_x(5) + geom.col_x(6)) / 2.0 - vp.x,
        ] {
            assert!(!line_covers(&dl, x, y));
        }
    }
    assert!(line_covers(&dl, geom.col_x(2), geom.row_y(1) / 2.0));
    assert!(line_covers(&dl, geom.col_x(1) / 2.0, geom.row_y(2)));
    assert!(line_covers(
        &dl,
        body_x,
        (geom.row_y(6) + geom.row_y(7)) / 2.0 - vp.y,
    ));
    assert!(line_covers(
        &dl,
        (geom.col_x(6) + geom.col_x(7)) / 2.0 - vp.x,
        body_y,
    ));
    for (x, y) in [
        (0.0, (geom.row_y(5) + geom.row_y(6)) / 2.0 - vp.y),
        (
            geom.col_x(6) - vp.x,
            (geom.row_y(5) + geom.row_y(6)) / 2.0 - vp.y,
        ),
        ((geom.col_x(5) + geom.col_x(6)) / 2.0 - vp.x, 0.0),
        (
            (geom.col_x(5) + geom.col_x(6)) / 2.0 - vp.x,
            geom.row_y(6) - vp.y,
        ),
    ] {
        assert!(line_covers(&dl, x, y));
    }
}

#[test]
fn merge_spanning_hidden_tracks_preserves_collapsed_outer_edges() {
    for hidden in 1..=3 {
        let mut wb = workbook("B2:D4");
        wb.sheets[0].col_widths.insert(hidden, 0.0);
        wb.sheets[0].row_heights.insert(hidden, 0.0);
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let dl = build_display_list(&wb, SheetId(0), &viewport(&geom)).unwrap();
        let interior = if hidden == 1 { 3 } else { 2 };
        let x = (geom.col_x(1) + geom.col_x(4)) / 2.0;
        let y = (geom.row_y(1) + geom.row_y(4)) / 2.0;
        assert!(!line_covers(&dl, geom.col_x(interior), y));
        assert!(!line_covers(&dl, x, geom.row_y(interior)));
        assert_merge_edges(
            &dl,
            geom.col_x(1),
            geom.row_y(1),
            geom.col_x(4),
            geom.row_y(4),
        );
        assert!(dl.commands.iter().all(|cmd| match cmd {
            DrawCmd::Line { x1, y1, x2, y2, .. } => x1 != x2 || y1 != y2,
            _ => true,
        }));
    }
}

#[test]
fn hidden_leading_and_trailing_merge_tracks_preserve_exact_grid_commands() {
    for (hidden_col, hidden_row) in [
        (Some(1), None),
        (Some(3), None),
        (None, Some(1)),
        (None, Some(3)),
    ] {
        for frozen in [0, 2, 4] {
            let mut wb = workbook("B2:D4");
            if let Some(col) = hidden_col {
                wb.sheets[0].col_widths.insert(col, 0.0);
            }
            if let Some(row) = hidden_row {
                wb.sheets[0].row_heights.insert(row, 0.0);
            }
            if frozen > 0 {
                wb.sheets[0].freeze_pane =
                    Some(FreezePane::new(frozen, frozen, CellRef::new(4, 4)));
            }
            let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
            for scroll in [0.0, 0.25] {
                let vp = Viewport {
                    x: scroll,
                    y: scroll,
                    ..viewport(&geom)
                };
                let leading_scroll = if frozen > 1 { 0.0 } else { scroll };
                let trailing_scroll = if frozen >= 4 { 0.0 } else { scroll };
                assert_merge_subtraction(
                    &wb,
                    &vp,
                    &geom,
                    None,
                    [
                        (
                            geom.col_x(1) - leading_scroll,
                            geom.col_x(4) - trailing_scroll,
                        ),
                        (
                            geom.row_y(1) - leading_scroll,
                            geom.row_y(4) - trailing_scroll,
                        ),
                    ],
                );
            }
        }
    }
}

#[test]
fn print_grid_suppresses_merge_interiors_and_keeps_region_perimeter() {
    let wb = workbook("B2:D4");
    let metrics = PrintMetrics {
        dpi: 72.0,
        max_digit_width: 6.0,
        default_row_height_pt: 15.0,
        default_column_width: None,
        font_size_pt: 11.0,
        font_family: "Calibri".into(),
        font_ascent: 10.0,
        font_descent: 3.0,
    };
    let geom = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
    for partial in [false, true] {
        let mut vp = viewport(&geom);
        if partial {
            vp.x = geom.col_x(2) + 0.25;
            vp.y = geom.row_y(2) + 0.75;
        }
        let dl = build_print_display_list_with_charts(
            &wb,
            SheetId(0),
            &vp,
            &metrics,
            true,
            &[],
            |chart| {
                Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                    part: chart.part.clone(),
                })
            },
        )
        .unwrap();
        let offset = 48.0 / metrics.dpi;
        let x = geom.col_x(3) - vp.x + offset;
        let y = geom.row_y(3) - vp.y + offset;
        assert!(!line_covers(
            &dl,
            x,
            (geom.row_y(2) + geom.row_y(3)) / 2.0 - vp.y + offset,
        ));
        assert!(!line_covers(
            &dl,
            (geom.col_x(2) + geom.col_x(3)) / 2.0 - vp.x + offset,
            y,
        ));
        if !partial {
            assert_merge_edges(
                &dl,
                geom.col_x(1) + offset,
                geom.row_y(1) + offset,
                geom.col_x(4) + offset,
                geom.row_y(4) + offset,
            );
        }
        assert_merge_edges(&dl, offset, offset, vp.width + offset, vp.height + offset);
        assert!(
            dl.commands
                .iter()
                .filter_map(|cmd| match cmd {
                    DrawCmd::Line { width, .. } => Some(*width),
                    _ => None,
                })
                .all(|width| (width - 96.0 / metrics.dpi).abs() < 0.01)
        );
    }
}

fn colored_line_covers(dl: &DisplayList, x: f32, y: f32, expected_color: &str) -> bool {
    dl.commands.iter().any(|cmd| match cmd {
        DrawCmd::Line {
            x1,
            y1,
            x2,
            y2,
            color,
            ..
        } if &**color == expected_color => {
            let vertical = (x1 - x2).abs() < 0.01 && (x - x1).abs() < 0.01;
            let horizontal = (y1 - y2).abs() < 0.01 && (y - y1).abs() < 0.01;
            (vertical || horizontal)
                && x >= x1.min(*x2) - 0.01
                && x <= x1.max(*x2) + 0.01
                && y >= y1.min(*y2) - 0.01
                && y <= y1.max(*y2) + 0.01
        }
        _ => false,
    })
}

fn styled_merge_workbook(merge: &str, text: &str, fill_hex: &str, border_hex: &str) -> Workbook {
    let mut wb = workbook(merge);
    let range = CellRange::parse_a1(merge).unwrap();
    let mut format = wb.styles.cell_format(None);
    format.fill = Fill::Solid(xlsx_model::Color::Rgb(fill_hex.into()));
    let edge = xlsx_model::BorderEdge {
        style: BorderStyle::Thin,
        color: Some(xlsx_model::Color::Rgb(border_hex.into())),
    };
    format.border.top = Some(edge.clone());
    format.border.left = Some(edge.clone());
    format.border.bottom = Some(edge.clone());
    format.border.right = Some(edge);
    format.alignment.h = Some(HAlign::Center);
    format.alignment.v = Some(VAlign::Center);
    let style = wb.styles.intern_cell_format(&format).unwrap();
    wb.sheets[0].set_cell(
        range.start,
        xlsx_model::Cell {
            value: CellValue::Text { value: text.into() },
            style,
            ..xlsx_model::Cell::default()
        },
    );
    wb
}

fn bordered_pane_workbook(merge: &str, pane: FreezePane) -> Workbook {
    let mut wb = styled_merge_workbook(merge, "Banner", "#1f4e79", "#ff0000");
    let mut format = wb.styles.cell_format(None);
    let edge = xlsx_model::BorderEdge {
        style: BorderStyle::Thick,
        color: Some(xlsx_model::Color::Rgb("#123456".into())),
    };
    if wb.sheets[0].merges[0].start.col == 1 {
        format.border.right = Some(edge);
    } else {
        format.border.bottom = Some(edge);
    }
    let style = wb.styles.intern_cell_format(&format).unwrap();
    wb.sheets[0].freeze_pane = Some(pane);
    wb.sheets[0].set_cell(
        CellRef::new(0, 0),
        xlsx_model::Cell {
            style,
            ..xlsx_model::Cell::default()
        },
    );
    wb
}

#[test]
fn frozen_column_keeps_right_border_when_merge_anchor_scrolls_out() {
    let wb = bordered_pane_workbook("B1:F1", FreezePane::new(0, 1, CellRef::new(0, 1)));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        x: geom.col_x(3) - geom.col_x(1),
        ..viewport(&geom)
    };
    let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
    let x = dl.grid.divider_x.unwrap();
    assert!(dl.commands.iter().any(|cmd| matches!(
        cmd,
        DrawCmd::Line { x1, y1, x2, y2, width, color, .. }
            if (*x1, *y1, *x2, *y2) == (x, 0.0, x, geom.row_y(1))
                && *width == 3.0 && &**color == "#123456"
    )));
}

#[test]
fn frozen_row_keeps_bottom_border_when_merge_anchor_scrolls_out() {
    let wb = bordered_pane_workbook("A2:A6", FreezePane::new(1, 0, CellRef::new(1, 0)));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        y: geom.row_y(3) - geom.row_y(1),
        ..viewport(&geom)
    };
    let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
    let y = dl.grid.divider_y.unwrap();
    assert!(dl.commands.iter().any(|cmd| matches!(
        cmd,
        DrawCmd::Line { x1, y1, x2, y2, width, color, .. }
            if (*x1, *y1, *x2, *y2) == (0.0, y, geom.col_x(1), y)
                && *width == 3.0 && &**color == "#123456"
    )));
}

fn edge(style: BorderStyle, color: &str) -> BorderEdge {
    BorderEdge {
        style,
        color: Some(xlsx_model::Color::Rgb(color.into())),
    }
}

fn set_bordered_cell(wb: &mut Workbook, at: CellRef, border: Border) {
    let mut format = wb.styles.cell_format(None);
    format.border = border;
    let style = wb.styles.intern_cell_format(&format).unwrap();
    wb.sheets[0].set_cell(
        at,
        xlsx_model::Cell {
            value: CellValue::Text { value: at.to_a1() },
            style,
            ..Default::default()
        },
    );
}

#[test]
fn scrolled_merge_yields_bottom_border_to_visible_cells_below() {
    let mut wb = workbook("A1:D2");
    set_bordered_cell(
        &mut wb,
        CellRef::new(0, 0),
        Border {
            bottom: Some(edge(BorderStyle::Thick, "#ff0000")),
            ..Default::default()
        },
    );
    for col in 0..4 {
        set_bordered_cell(
            &mut wb,
            CellRef::new(2, col),
            Border {
                top: Some(edge(BorderStyle::Thin, "#000000")),
                ..Default::default()
            },
        );
    }
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    for first in [0, 1] {
        let vp = Viewport {
            x: geom.col_x(first),
            ..viewport(&geom)
        };
        let frame = frame_with_geometry(&wb, &vp, &geom);
        assert!(frame.commands.iter().any(|cmd| matches!(
            cmd, DrawCmd::Text { text, .. } if &**text == "A1"
        )));
        for col in first..4 {
            let x = (geom.col_x(col) + geom.col_x(col + 1)) / 2.0 - vp.x;
            let y = geom.row_y(2);
            assert!(colored_line_covers(&frame, x, y, "#000000"));
            assert!(!colored_line_covers(&frame, x, y, "#ff0000"));
        }
    }
}

#[test]
fn scrolled_border_yields_to_a_hidden_neighbor_only_if_its_merge_has_a_box() {
    let mut wb = workbook("A1:D2");
    wb.sheets[0]
        .merges
        .push(CellRange::parse_a1("B3:D67").unwrap());
    set_bordered_cell(
        &mut wb,
        CellRef::new(0, 0),
        Border {
            bottom: Some(edge(BorderStyle::Thick, "#ff0000")),
            ..Default::default()
        },
    );
    set_bordered_cell(
        &mut wb,
        CellRef::new(2, 1),
        Border {
            top: Some(edge(BorderStyle::Thin, "#000000")),
            ..Default::default()
        },
    );
    for hidden in [1, 65] {
        for row in 2..2 + hidden {
            wb.sheets[0].row_heights.insert(row, 0.0);
        }
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let vp = Viewport {
            x: geom.col_x(1),
            ..viewport(&geom)
        };
        let frame = frame_with_geometry(&wb, &vp, &geom);
        let y = geom.row_y(2);
        assert_eq!(
            colored_line_covers(&frame, 10.0, y, "#ff0000"),
            hidden == 65
        );
        assert_eq!(colored_line_covers(&frame, 10.0, y, "#000000"), hidden == 1);
    }
}

#[test]
fn scrolled_merge_yields_right_border_to_visible_merge_beside_it() {
    let mut wb = workbook("A5:B20");
    wb.sheets[0]
        .merges
        .push(CellRange::parse_a1("C1:D20").unwrap());
    set_bordered_cell(
        &mut wb,
        CellRef::new(4, 0),
        Border {
            right: Some(edge(BorderStyle::Thin, "#0000ff")),
            ..Default::default()
        },
    );
    set_bordered_cell(
        &mut wb,
        CellRef::new(0, 2),
        Border {
            left: Some(edge(BorderStyle::Thin, "#ff0000")),
            ..Default::default()
        },
    );
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    for first in [0, 9] {
        let vp = Viewport {
            y: geom.row_y(first),
            height: geom.row_y(21),
            ..viewport(&geom)
        };
        let frame = frame_with_geometry(&wb, &vp, &geom);
        let x = geom.col_x(2);
        let y = geom.row_y(10) - vp.y;
        assert!(colored_line_covers(&frame, x, y, "#ff0000"));
        assert!(!colored_line_covers(&frame, x, y, "#0000ff"));
    }
}

#[test]
fn scrolled_out_merge_anchor_paints_fill_borders_and_centered_text_horizontally() {
    for frozen_cols in [0u32, 2] {
        let merge = if frozen_cols == 0 { "A1:F1" } else { "C1:G1" };
        let range = CellRange::parse_a1(merge).unwrap();
        let mut wb = styled_merge_workbook(merge, "Banner", "#1f4e79", "#ff0000");
        if frozen_cols > 0 {
            wb.sheets[0].freeze_pane = Some(FreezePane::new(
                0,
                frozen_cols,
                CellRef::new(0, frozen_cols),
            ));
        }
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let scroll_x = if frozen_cols == 0 {
            geom.col_x(2) + 12.0
        } else {
            geom.col_x(4) - geom.col_x(frozen_cols) + 12.0
        };
        let vp = Viewport {
            x: scroll_x,
            y: 0.0,
            ..viewport(&geom)
        };
        let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
        let expected_clip_x = if frozen_cols == 0 {
            dl.grid.col_offsets[0]
        } else {
            dl.grid.divider_x.unwrap()
        };
        let expected_right = geom.col_x(range.end.col + 1) - scroll_x;
        let expected_clip_w = expected_right - expected_clip_x;

        let fills: Vec<Rect> = dl
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::FillRect {
                    x, y, w, h, color, ..
                } if &**color == "#1f4e79" => Some(Rect {
                    x: *x,
                    y: *y,
                    w: *w,
                    h: *h,
                }),
                _ => None,
            })
            .collect();
        assert_eq!(fills.len(), 1);
        assert!((fills[0].x - expected_clip_x).abs() < 0.01);
        assert!((fills[0].w - expected_clip_w).abs() < 0.01);
        if frozen_cols > 0 {
            assert!(fills[0].x >= dl.grid.divider_x.unwrap() - 0.01);
        }

        let texts: Vec<(f32, &str, Rect)> = dl
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text { x, text, clip, .. } if &**text == "Banner" => {
                    Some((*x, &**text, *clip))
                }
                _ => None,
            })
            .collect();
        assert_eq!(texts.len(), 1);
        let full_left = geom.col_x(range.start.col) - scroll_x;
        let expected_center = (full_left + expected_right) / 2.0;
        assert!((texts[0].0 - expected_center).abs() < 0.01);
        assert!((texts[0].2.x - expected_clip_x).abs() < 0.01);
        assert!((texts[0].2.w - expected_clip_w).abs() < 0.01);

        let mid_y = geom.row_y(1) / 2.0;
        let mid_x = (expected_clip_x + expected_right) / 2.0;
        assert!(colored_line_covers(&dl, mid_x, geom.row_y(0), "#ff0000"));
        assert!(colored_line_covers(&dl, mid_x, geom.row_y(1), "#ff0000"));
        assert!(colored_line_covers(&dl, expected_right, mid_y, "#ff0000"));
        assert!(!colored_line_covers(&dl, expected_clip_x, mid_y, "#ff0000",));
    }
}

#[test]
fn scrolled_out_merge_anchor_clips_behind_frozen_rows_and_cols_diagonally() {
    let mut wb = styled_merge_workbook("C3:F6", "FrozenBlock", "#225588", "#00aa00");
    wb.sheets[0].freeze_pane = Some(FreezePane::new(1, 1, CellRef::new(1, 1)));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        x: geom.col_x(4) - geom.col_x(1) + 5.0,
        y: geom.row_y(4) - geom.row_y(1) + 4.0,
        ..viewport(&geom)
    };
    let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
    let grid = &dl.grid;
    let divider_x = grid.divider_x.unwrap();
    let divider_y = grid.divider_y.unwrap();
    let expected_right = geom.col_x(6) - vp.x;
    let expected_bottom = geom.row_y(6) - vp.y;

    let fills: Vec<Rect> = dl
        .commands
        .iter()
        .filter_map(|cmd| match cmd {
            DrawCmd::FillRect {
                x, y, w, h, color, ..
            } if &**color == "#225588" => Some(Rect {
                x: *x,
                y: *y,
                w: *w,
                h: *h,
            }),
            _ => None,
        })
        .collect();
    assert_eq!(fills.len(), 1);
    assert!((fills[0].x - divider_x).abs() < 0.01);
    assert!((fills[0].y - divider_y).abs() < 0.01);
    assert!((fills[0].x + fills[0].w - expected_right).abs() < 0.01);
    assert!((fills[0].y + fills[0].h - expected_bottom).abs() < 0.01);

    let texts: Vec<(f32, Rect)> = dl
        .commands
        .iter()
        .filter_map(|cmd| match cmd {
            DrawCmd::Text { x, text, clip, .. } if &**text == "FrozenBlock" => Some((*x, *clip)),
            _ => None,
        })
        .collect();
    assert_eq!(texts.len(), 1);
    assert!((texts[0].1.x - divider_x).abs() < 0.01);
    assert!((texts[0].1.y - divider_y).abs() < 0.01);
    let expected_center = (geom.col_x(2) - vp.x + expected_right) / 2.0;
    assert!((texts[0].0 - expected_center).abs() < 0.01);

    assert!(colored_line_covers(
        &dl,
        expected_right,
        (divider_y + expected_bottom) / 2.0,
        "#00aa00",
    ));
    assert!(colored_line_covers(
        &dl,
        (divider_x + expected_right) / 2.0,
        expected_bottom,
        "#00aa00",
    ));
    assert!(!colored_line_covers(
        &dl,
        divider_x,
        (divider_y + expected_bottom) / 2.0,
        "#00aa00",
    ));
    assert!(!colored_line_covers(
        &dl,
        (divider_x + expected_right) / 2.0,
        divider_y,
        "#00aa00",
    ));
}

#[test]
fn row_group_in_frozen_column_a_scrolls_vertically() {
    let wb = bordered_pane_workbook("A2:A6", FreezePane::new(1, 1, CellRef::new(1, 1)));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        y: geom.row_y(3) - geom.row_y(1) + 2.0,
        ..viewport(&geom)
    };
    let frame = frame_with_geometry(&wb, &vp, &geom);
    let bottom = geom.row_y(6) - vp.y;
    let x = geom.col_x(1) / 2.0;
    assert!(frame.commands.iter().any(|cmd| matches!(
        cmd, DrawCmd::Text { text, clip, .. }
            if &**text == "Banner" && (clip.x, clip.y, clip.w, clip.y + clip.h)
                == (0.0, geom.row_y(1), geom.col_x(1), bottom)
    )));
    assert!(colored_line_covers(&frame, x, geom.row_y(1), "#123456"));
    assert!(colored_line_covers(&frame, x, bottom, "#ff0000"));
}

#[test]
fn header_in_frozen_row_scrolls_horizontally() {
    let wb = bordered_pane_workbook("B1:F1", FreezePane::new(1, 1, CellRef::new(1, 1)));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        x: geom.col_x(3) - geom.col_x(1) + 2.0,
        ..viewport(&geom)
    };
    let frame = frame_with_geometry(&wb, &vp, &geom);
    let right = geom.col_x(6) - vp.x;
    let y = geom.row_y(1) / 2.0;
    assert!(frame.commands.iter().any(|cmd| matches!(
        cmd, DrawCmd::Text { text, clip, .. }
            if &**text == "Banner" && (clip.x, clip.y, clip.x + clip.w, clip.h)
                == (geom.col_x(1), 0.0, right, geom.row_y(1))
    )));
    assert!(colored_line_covers(&frame, geom.col_x(1), y, "#123456"));
    assert!(colored_line_covers(&frame, right, y, "#ff0000"));
}

#[test]
fn distant_merge_keeps_bottom_border_after_fractional_rounding() {
    let mut wb = styled_merge_workbook("A2:A26216", "Banner", "#123456", "#ff0000");
    wb.sheets[0].row_heights.insert(0, 15.0234375);
    wb.sheets[0].format.default_row_height_pt = Some(15.0);
    wb.sheets[0].format.custom_height = true;
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        y: 524_200.0,
        ..viewport(&geom)
    };
    let top = geom.row_y(1) - vp.y;
    let bottom = geom.row_y(26216) - vp.y;
    assert!(top + (bottom - top) > bottom);
    let frame = frame_with_geometry(&wb, &vp, &geom);
    assert!(colored_line_covers(&frame, 10.0, bottom, "#ff0000"));
}

#[test]
fn inverted_ranges_block_a_scrolled_merge_only_when_column_lookup_is_disabled() {
    let mut wb = styled_merge_workbook("A1:F10", "Banner", "#123456", "#ff0000");
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        y: geom.row_y(4),
        ..viewport(&geom)
    };
    let original = frame_with_geometry(&wb, &vp, &geom);
    assert!(original.commands.iter().any(|cmd| matches!(
        cmd, DrawCmd::Text { text, .. } if &**text == "Banner"
    )));
    wb.sheets[0].merges.push(CellRange {
        start: CellRef::new(7, 1),
        end: CellRef::new(6, 3),
    });
    assert_eq!(frame_with_geometry(&wb, &vp, &geom), original);
    wb.sheets[0].merges.push(CellRange {
        start: CellRef::new(5, 3),
        end: CellRef::new(7, 2),
    });
    let frame = frame_with_geometry(&wb, &vp, &geom);
    wb.sheets[0].set_cell(CellRef::new(0, 0), xlsx_model::Cell::default());
    assert_eq!(frame, frame_with_geometry(&wb, &vp, &geom));
}

#[test]
fn hidden_anchor_with_stale_sizes_keeps_unscrolled_paint() {
    for vertical in [true, false] {
        let mut wb = styled_merge_workbook("A1:D4", "Banner", "#123456", "#ff0000");
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        if vertical {
            wb.sheets[0].row_heights.insert(0, 0.0);
        } else {
            wb.sheets[0].col_widths.insert(0, 0.0);
        }
        let vp = viewport(&geom);
        let frame = frame_with_geometry(&wb, &vp, &geom);
        wb.sheets[0].set_cell(CellRef::new(0, 0), xlsx_model::Cell::default());
        assert_eq!(frame, frame_with_geometry(&wb, &vp, &geom));
    }
}

fn banner_ghost(at: CellRef) -> GhostEdit {
    GhostEdit {
        row: at.row,
        col: at.col,
        old_text: "Banner".into(),
        new_text: "Updated".into(),
        alignment_value: CellValue::Text {
            value: "Updated".into(),
        },
    }
}

#[test]
fn hostile_merges_preserve_every_cell_outside_validated_scrolled_anchors() {
    let mut seed = 3371u32;
    let mut random = |bound: u32| {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        (seed >> 8) % bound
    };
    for iteration in 0..48 {
        let row = 2 + random(3);
        let col = 2 + random(3);
        let at = CellRef::new(row, col);
        let end = CellRef::new(9 + random(3), 9 + random(3));
        let target = CellRange::new(at, end);
        let mut wb = styled_merge_workbook(&target.to_a1(), "Banner", "#123456", "#ff0000");
        let sheet = &mut wb.sheets[0];
        sheet.freeze_pane = Some(FreezePane::new(1, 1, CellRef::new(1, 1)));
        let label = CellRange::parse_a1("A2:A12").unwrap();
        let header = CellRange::parse_a1("B1:L1").unwrap();
        sheet.merges.extend([label, header]);
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::Cell {
                value: CellValue::Text {
                    value: "Corner".into(),
                },
                ..Default::default()
            },
        );
        let case = iteration % 10;
        match case {
            0 => sheet.merges.insert(
                0,
                CellRange::new(CellRef::new(row - 1, col - 1), CellRef::new(row + 1, col)),
            ),
            1 => sheet.merges.push(target),
            2 => sheet.merges.push(CellRange::new(CellRef::new(7, 7), end)),
            3 => sheet.merges[0].end = at,
            4 => sheet.merges[0].end.row = MAX_ROWS,
            5 => sheet.merges[0].end.col = MAX_COLS,
            6 => sheet.merges[0].end.col = col - 1,
            7 => {
                let width = if iteration % 20 == 7 { 0.0 } else { 0.01 };
                sheet.col_widths.insert(col, width);
            }
            8 => sheet
                .merges
                .insert(0, CellRange::new(CellRef::new(7, 7), CellRef::new(100, 8))),
            _ => {}
        }
        let geom = GridGeometry::new(sheet, &wb.styles);
        let first_col = 5 + random(2);
        let first_row = 5 + random(2);
        let vp = Viewport {
            x: geom.col_x(first_col) - geom.col_x(1),
            y: geom.row_y(first_row) - geom.row_y(1),
            width: geom.col_x(10),
            ..viewport(&geom)
        };
        let mut expected = Vec::new();
        let conflicting_rows = matches!(case, 1 | 2) || (case == 0 && row + 1 >= first_row);
        if !conflicting_rows {
            expected.push(label);
        }
        expected.push(header);
        let accepted = case == 9 || (case == 0 && !conflicting_rows);
        if case == 9 {
            sheet.merges[0].end.row += 1;
            expected.push(sheet.merges[0]);
        } else if accepted {
            expected.push(target);
        }
        if accepted {
            sheet.set_cell(at, xlsx_model::Cell::default());
        }
        sheet.hyperlinks = vec![
            display_link("A2"),
            display_link("B1"),
            display_link(&at.to_a1()),
        ];
        let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
        let mut baseline = wb.clone();
        baseline.sheets[0].hyperlinks.clear();
        baseline.sheets[0].set_cell(at, xlsx_model::Cell::default());
        let original = frame_with_geometry(&baseline, &vp, &geom);
        let ghost = banner_ghost(at);
        for ghosts in [&[][..], std::slice::from_ref(&ghost)] {
            if accepted && !ghosts.is_empty() {
                continue;
            }
            let mut frame = build_display_list_with_geometry_and_formats(
                &wb,
                SheetId(0),
                &vp,
                ghosts,
                &geom,
                None,
                &[],
                None,
                |_| -> Result<ChartSpace, _> { unreachable!() },
                |requested_rows, requested_cols| {
                    assert_eq!(requested_rows, rows.ranges.as_slice());
                    assert_eq!(requested_cols, cols.ranges.as_slice());
                    CellFormats::new()
                },
            )
            .unwrap();
            for merge in &expected {
                let region = frame.hyperlinks.remove(0);
                assert_eq!(
                    (region.top, region.left),
                    (merge.start.row, merge.start.col)
                );
                assert_eq!(
                    (region.bottom, region.right),
                    (merge.end.row, merge.end.col)
                );
                let (x, dx) = if *merge == label {
                    (0.0, 0.0)
                } else {
                    (geom.col_x(1), vp.x)
                };
                let (y, dy) = if *merge == header {
                    (0.0, 0.0)
                } else {
                    (geom.row_y(1), vp.y)
                };
                let right = geom.col_x(merge.end.col + 1) - dx;
                let bottom = geom.row_y(merge.end.row + 1) - dy;
                let index = frame.commands.iter().position(|cmd| {
                    matches!(
                        cmd, DrawCmd::Text { text, clip, .. }
                            if &**text == "Jump" && (clip.x, clip.y, clip.w, clip.h)
                                == (x, y, right - x, bottom - y)
                    )
                });
                frame.commands.remove(index.unwrap());
            }
            assert_eq!(frame, original, "{:?}", wb.sheets[0].merges);
        }
    }
}

#[test]
fn offscreen_overlap_preserves_the_visible_merges_own_range() {
    for (first, target, row) in [("A2:C3", "B2:D10", 5), ("A1:C65", "B2:D100", 70)] {
        let mut wb = styled_merge_workbook(target, "Banner", "#123456", "#ff0000");
        let sheet = &mut wb.sheets[0];
        sheet.hyperlinks.push(display_link("B2"));
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(row),
            ..viewport(&geom)
        };
        let expected = frame_with_geometry(&wb, &vp, &geom);
        let banner =
            |cmd: &&DrawCmd| matches!(cmd, DrawCmd::Text { text, .. } if &**text == "Banner");
        assert_eq!(expected.commands.iter().filter(banner).count(), 1);
        let range = wb.sheets[0].merges[0];
        let link = &expected.hyperlinks[0];
        assert_eq!((link.bottom, link.right), (range.end.row, range.end.col));
        wb.sheets[0]
            .merges
            .insert(0, CellRange::parse_a1(first).unwrap());
        assert_eq!(frame_with_geometry(&wb, &vp, &geom), expected);
    }
}

#[test]
fn conflicting_scrolled_anchors_reject_duplicates_and_visible_overlaps() {
    let at = CellRef::new(1, 1);
    let ghost = banner_ghost(at);
    for (first, last, accepted) in [
        ("B2:D3", "B2:B10", true),
        ("B2:B10", "B2:D3", true),
        ("B2:C10", "B2:E10", false),
        ("B2:B10", "B2:B10", false),
        ("B2:B100", "B2:B100", false),
    ] {
        for mut wb in [
            styled_merge_workbook(first, "Banner", "#123456", "#ff0000"),
            workbook(first),
        ] {
            wb.sheets[0].hyperlinks.push(display_link("B2"));
            let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
            let vp = Viewport {
                y: geom.row_y(5),
                ..viewport(&geom)
            };
            wb.sheets[0].merges.push(CellRange::parse_a1(last).unwrap());
            let mut baseline = wb.clone();
            if accepted {
                baseline.sheets[0].merges.retain(|m| m.end.row >= 5);
            } else {
                baseline.sheets[0].hyperlinks.clear();
                baseline.sheets[0].set_cell(at, xlsx_model::Cell::default());
            }
            for ghosts in [&[][..], std::slice::from_ref(&ghost)] {
                let render = |book, edits| {
                    build_display_list_with_geometry(
                        book,
                        SheetId(0),
                        &vp,
                        edits,
                        &geom,
                        None,
                        &[],
                        |_| -> Result<ChartSpace, _> { unreachable!() },
                    )
                    .unwrap()
                };
                let original = render(&baseline, if accepted { ghosts } else { &[] });
                assert_eq!(original.hyperlinks.len(), usize::from(accepted));
                assert_eq!(render(&wb, ghosts), original, "{first} {last}");
            }
        }
    }
}

#[test]
fn inherited_style_paints_only_the_visible_range_at_a_shared_anchor() {
    let mut wb = styled_merge_workbook("A1:B20", "Banner", "#123456", "#ff0000");
    let sheet = &mut wb.sheets[0];
    let at = CellRef::new(0, 0);
    let xf = sheet.cell(at).unwrap().style.unwrap();
    sheet.set_cell(at, xlsx_model::Cell::default());
    sheet.col_styles.push(ColStyle {
        first: 0,
        last: 0,
        xf,
    });
    sheet.format.hide_gridlines = true;
    let geom = GridGeometry::new(sheet, &wb.styles);
    let vp = Viewport {
        y: geom.row_y(10),
        height: geom.row_y(20) - geom.row_y(10) - 1.0,
        ..viewport(&geom)
    };
    let expected = frame_with_geometry(&wb, &vp, &geom);
    let mut fills = 0;
    let mut edges = 0;
    for cmd in &expected.commands {
        match cmd {
            DrawCmd::FillRect { color, .. } if &**color == "#123456" => fills += 1,
            DrawCmd::Line { color, .. } if &**color == "#ff0000" => edges += 1,
            _ => {}
        }
    }
    assert_eq!((fills, edges), (1, 3));
    wb.sheets[0]
        .merges
        .resize(10_001, CellRange::parse_a1("A1:A3").unwrap());
    let repeated = frame_with_geometry(&wb, &vp, &geom);
    assert_eq!(repeated.commands.len(), expected.commands.len());
    assert_eq!(repeated, expected);
}

#[test]
fn duplicate_scrolled_merges_do_not_repeat_inherited_fill_or_borders() {
    for range in ["A1:D4", "A1:D100"] {
        for row_style in [true, false] {
            let mut wb = styled_merge_workbook(range, "Banner", "#123456", "#ff0000");
            let sheet = &mut wb.sheets[0];
            let merge = sheet.merges[0];
            let xf = sheet.cell(merge.start).unwrap().style.unwrap();
            sheet.set_cell(merge.start, xlsx_model::Cell::default());
            sheet.format.hide_gridlines = true;
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                x: geom.col_x(1),
                y: geom.row_y(1),
                width: geom.col_x(3) - geom.col_x(1),
                height: geom.row_y(3) - geom.row_y(1),
            };
            let plain = frame_with_geometry(&wb, &vp, &geom);
            if row_style {
                wb.sheets[0].row_styles.insert(0, xf);
            } else {
                wb.sheets[0].col_styles.push(ColStyle {
                    first: 0,
                    last: 0,
                    xf,
                });
            }
            let single = frame_with_geometry(&wb, &vp, &geom);
            assert!(single.commands.iter().any(|cmd| matches!(
                cmd, DrawCmd::FillRect { color, .. } if &**color == "#123456"
            )));
            assert!(single.commands.iter().any(|cmd| matches!(
                cmd, DrawCmd::Line { color, .. } if &**color == "#ff0000"
            )));
            wb.sheets[0].merges.resize(10_000, merge);
            let repeated = frame_with_geometry(&wb, &vp, &geom);
            assert_eq!(repeated.commands.len(), plain.commands.len());
            assert_eq!(repeated.commands, plain.commands);
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum MergeCase {
    Current,
    StaleAxis,
    EditedEnd,
    Duplicate,
    EditedDuplicate,
}

fn merge_frames(
    (frozen_rows, frozen_cols): (u32, u32),
    (hidden_row, hidden_col): (bool, bool),
    vertical: bool,
    first: u32,
    case: MergeCase,
) -> [DisplayList; 3] {
    let mut wb = styled_merge_workbook("B2:F6", "Banner", "#123456", "#ff0000");
    let sheet = &mut wb.sheets[0];
    sheet.format.hide_gridlines = true;
    sheet.hyperlinks.push(display_link("B2"));
    if frozen_rows + frozen_cols > 0 {
        sheet.freeze_pane = Some(FreezePane::new(
            frozen_rows,
            frozen_cols,
            CellRef::new(frozen_rows, frozen_cols),
        ));
    }
    if hidden_row {
        sheet.row_heights.insert(1, 0.0);
    }
    if hidden_col {
        sheet.col_widths.insert(1, 0.0);
    }
    let target = sheet.merges[0];
    let indexed = match case {
        MergeCase::StaleAxis => {
            CellRange::parse_a1(if vertical { "B2:F2" } else { "B2:B6" }).unwrap()
        }
        MergeCase::EditedEnd => CellRange::parse_a1("B2:G7").unwrap(),
        _ => target,
    };
    let geom = GridGeometry::new(sheet, &wb.styles);
    let mut vp = Viewport {
        x: 0.0,
        y: 0.0,
        width: geom.col_x(9),
        height: geom.row_y(9),
    };
    let other = if vertical {
        vp.y = geom.row_y(first) - geom.row_y(frozen_rows) + 1.0;
        "H3:H6"
    } else {
        vp.x = geom.col_x(first) - geom.col_x(frozen_cols) + 1.0;
        "C8:F8"
    };
    let pinned = if vertical {
        frozen_rows > 1
    } else {
        frozen_cols > 1
    };
    let mut baseline = wb.clone();
    if pinned {
        let end = &mut baseline.sheets[0].merges[0].end;
        if vertical {
            end.row = 1;
        } else {
            end.col = 1;
        }
    } else if hidden_row
        || hidden_col
        || (!vertical && matches!(case, MergeCase::Duplicate | MergeCase::EditedDuplicate))
    {
        baseline.sheets[0].set_cell(target.start, xlsx_model::Cell::default());
        baseline.sheets[0].hyperlinks.clear();
    }
    let original = frame_with_geometry(&baseline, &vp, &geom);
    let mut render = |extra: &str| {
        let sheet = &mut wb.sheets[0];
        sheet.merges = vec![indexed, CellRange::parse_a1(extra).unwrap()];
        if matches!(case, MergeCase::Duplicate | MergeCase::EditedDuplicate) {
            let range = if case == MergeCase::Duplicate {
                "B2:C3"
            } else {
                "J2:K3"
            };
            sheet.merges.push(CellRange::parse_a1(range).unwrap());
        }
        let geom = GridGeometry::new(sheet, &wb.styles);
        sheet.merges[0] = target;
        if case == MergeCase::EditedDuplicate {
            sheet.merges[2] = CellRange::parse_a1("B2:C3").unwrap();
        }
        frame_with_geometry(&wb, &vp, &geom)
    };
    let visible = if vertical { "H6:H8" } else { "F8:H8" };
    [render(visible), render(other), original]
}

#[test]
fn frozen_anchors_keep_original_paint_unless_the_other_axis_scrolls() {
    for (rows, cols) in [(2, 0), (0, 2)] {
        for hidden in [false, true] {
            for vertical in [false, true] {
                let tracks = (hidden && rows > 0, hidden && cols > 0);
                let [alone, together, original] =
                    merge_frames((rows, cols), tracks, vertical, 4, MergeCase::Current);
                assert_eq!(alone, together);
                assert_eq!(alone, original);
                if hidden {
                    assert!(alone.hyperlinks.is_empty());
                } else {
                    let link = &alone.hyperlinks[0];
                    let pinned = vertical == (rows > 0);
                    let end = if pinned { (1, 1) } else { (5, 5) };
                    assert_eq!((link.bottom, link.right), end);
                    assert!(alone.commands.iter().any(|cmd| matches!(
                        cmd, DrawCmd::Text { text, .. } if &**text == "Banner"
                    )));
                }
            }
        }
    }
}

#[test]
fn stale_same_count_merge_keeps_its_paint_when_another_anchor_scrolls_out() {
    for vertical in [false, true] {
        let hidden = (vertical, !vertical);
        let [visible, scrolled, original] =
            merge_frames((0, 0), hidden, vertical, 4, MergeCase::StaleAxis);
        assert_eq!(scrolled, visible);
        assert_eq!(visible, original);
    }
}

#[test]
fn unrelated_scrolled_merge_preserves_cell_paint_across_panes() {
    let mut seed = 3371u32;
    let mut random = |bound: u32| {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        (seed >> 8) % bound
    };
    for _ in 0..48 {
        let frozen = (random(3), random(3));
        let hidden = (random(2) == 1, random(2) == 1);
        let vertical = random(2) == 1;
        let first = 3 + random(3);
        for case in [
            MergeCase::Current,
            MergeCase::StaleAxis,
            MergeCase::EditedEnd,
            MergeCase::Duplicate,
            MergeCase::EditedDuplicate,
        ] {
            let [alone, together, original] = merge_frames(frozen, hidden, vertical, first, case);
            assert_eq!(
                alone, together,
                "frozen {frozen:?} hidden {hidden:?} vertical {vertical} first {first} {case:?}"
            );
            assert_eq!(alone, original);
        }
    }
}

fn display_link(address: &str) -> Hyperlink {
    Hyperlink {
        range: CellRange::parse_a1(address).unwrap(),
        external_target: None,
        location: Some("Merged!G7".into()),
        tooltip: None,
        display: Some("Jump".into()),
    }
}

#[test]
fn edited_merge_does_not_hide_an_unchanged_scrolled_anchor() {
    let mut wb = styled_merge_workbook("C3:D10", "Banner", "#123456", "#ff0000");
    wb.sheets[0].merges = ["A1:A2", "B2:B3", "C3:D10"]
        .map(|range| CellRange::parse_a1(range).unwrap())
        .to_vec();
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        y: geom.row_y(5),
        ..viewport(&geom)
    };
    let before = frame_with_geometry(&wb, &vp, &geom);
    assert_eq!(before.grid.start_row, 5);
    assert!(before.commands.iter().any(|cmd| matches!(
        cmd, DrawCmd::Text { text, .. } if &**text == "Banner"
    )));
    wb.sheets[0].merges[1] = CellRange::parse_a1("B20:B21").unwrap();
    assert_eq!(frame_with_geometry(&wb, &vp, &geom), before);
}

#[test]
fn stale_geometry_after_merge_removal_keeps_the_visible_frame() {
    let mut wb = styled_merge_workbook("A1:D1", "Banner", "#123456", "#ff0000");
    wb.sheets[0]
        .merges
        .push(CellRange::parse_a1("B2:F2").unwrap());
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    wb.sheets[0].merges.remove(1);
    let vp = Viewport {
        x: geom.col_x(2) + 1.0,
        ..viewport(&geom)
    };
    let (rows, cols, _, _) = viewport_axes(&wb.sheets[0], &vp, &geom, false, None);
    let frame = build_display_list_with_geometry_and_formats(
        &wb,
        SheetId(0),
        &vp,
        &[],
        &geom,
        None,
        &[],
        None,
        |_| -> Result<ChartSpace, _> { unreachable!() },
        |requested_rows, requested_cols| {
            assert_eq!(requested_rows, rows.ranges.as_slice());
            assert_eq!(requested_cols, cols.ranges.as_slice());
            CellFormats::new()
        },
    )
    .unwrap();
    assert!(frame.commands.iter().any(|cmd| matches!(
        cmd, DrawCmd::Text { text, .. } if &**text == "Banner"
    )));
    assert_eq!(frame, build_display_list(&wb, SheetId(0), &vp).unwrap());
}

#[test]
fn scrolled_merges_keep_static_fill_and_visible_format_ranges() {
    for large in [true, false] {
        let mut wb = styled_merge_workbook("A1:D1", "Original", "#123456", "#000000");
        if large {
            wb.sheets[0].merges = (0..1024)
                .map(|row| CellRange::new(CellRef::new(row, row), CellRef::new(row, 1024)))
                .collect();
        }
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let mut vp = viewport(&geom);
        if large {
            vp.x = geom.col_x(1024) + 1.0;
            vp.height = geom.row_y(1024) - 1.0;
        } else {
            vp.x = geom.col_x(1) + 10.0;
        }
        let render = |geometry: &GridGeometry| {
            let mut request = None;
            let frame = build_display_list_with_geometry_and_formats(
                &wb,
                SheetId(0),
                &vp,
                &[],
                geometry,
                None,
                &[],
                None,
                |_| -> Result<ChartSpace, _> { unreachable!() },
                |rows, cols| {
                    request = Some((rows.to_vec(), cols.to_vec()));
                    let cf = Arc::new(DifferentialFormat {
                        fill: Some("#abcdef".into()),
                        font_color: Some("#654321".into()),
                        bold: Some(true),
                        ..DifferentialFormat::default()
                    });
                    CellFormats::from([((0, 0), cf)])
                },
            )
            .unwrap();
            (frame, request.unwrap())
        };
        let (rows, cols, _, _) = viewport_axes(&wb.sheets[0], &vp, &geom, false, None);
        let (frame, request) = render(&geom);
        assert_eq!(request, (rows.ranges, cols.ranges));
        assert_eq!(frame, frame_with_geometry(&wb, &vp, &geom));
        assert!(frame.commands.iter().any(|cmd| matches!(
            cmd, DrawCmd::FillRect { color, .. } if &**color == "#123456"
        )));
        assert!(frame.commands.iter().any(|cmd| matches!(
            cmd, DrawCmd::Text { text, .. } if &**text == "Original"
        )));
    }
}

#[test]
fn print_ignores_ghosts_on_merge_anchors_from_an_earlier_page() {
    let wb = workbook("A3:B6");
    let metrics = print_metrics(96.0);
    let geom = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
    let vp = region::viewport_for_range_with_geometry(&geom, CellRange::parse_a1("A5:C8").unwrap());
    let ghost = GhostEdit {
        row: 2,
        col: 0,
        old_text: String::new(),
        new_text: "Proposed".into(),
        alignment_value: CellValue::Text {
            value: "Proposed".into(),
        },
    };
    let render = |ghosts: &[GhostEdit]| {
        build_frame_with_geometry(
            &wb,
            SheetId(0),
            &vp,
            ghosts,
            &[],
            |_| -> Result<ChartSpace, _> { unreachable!() },
            Some((&metrics, false)),
            Some(&geom),
            None,
            None,
            &FormatConventions::default(),
            |_, _| CellFormats::new(),
        )
        .unwrap()
    };
    let original = render(&[]);
    assert_eq!(original.grid.start_row, 4);
    assert_eq!(render(&[ghost]), original);
}

#[test]
fn print_page_keeps_visible_format_ranges_and_links_across_a_merge() {
    let mut wb = workbook("A3:B6");
    wb.sheets[0].hyperlinks = vec![display_link("A3"), display_link("C5")];
    let metrics = print_metrics(96.0);
    let geom = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
    let ranges = xlsx_parse::SheetPrintRanges {
        print_area: vec![CellRange::parse_a1("A1:C8").unwrap()],
        ..Default::default()
    };
    let pages = with_print_layout_input(
        &Default::default(),
        &ranges,
        &track_sizes_pt((0..=8).map(|r| geom.row_y(r))),
        &track_sizes_pt((0..=3).map(|c| geom.col_x(c))),
        2,
        |mut input| {
            input.row_breaks = &[4];
            paginate(&input).unwrap()
        },
    );
    let page = &pages[1];
    assert_eq!(page.rows, (4, 7));
    let range = CellRange::new(
        CellRef::new(page.rows.0, page.cols.0),
        CellRef::new(page.rows.1, page.cols.1),
    );
    let vp = region::viewport_for_range_with_geometry(&geom, range);
    let render = |geometry: &GridGeometry| {
        let mut request = None;
        let frame = build_frame_with_geometry(
            &wb,
            SheetId(0),
            &vp,
            &[],
            &[],
            |_| -> Result<ChartSpace, _> { unreachable!() },
            Some((&metrics, false)),
            Some(geometry),
            None,
            None,
            &FormatConventions::default(),
            |rows, cols| {
                request = Some((rows.to_vec(), cols.to_vec()));
                CellFormats::new()
            },
        )
        .unwrap();
        (request.unwrap(), frame.hyperlinks)
    };
    let printed = render(&geom);
    let (rows, cols, _, _) = viewport_axes(&wb.sheets[0], &vp, &geom, true, None);
    assert_eq!(printed.0, (rows.ranges, cols.ranges));
    assert_eq!(printed.1.len(), 1);
    assert_eq!(printed.1[0].top, 4);
}

fn frame_with_geometry(wb: &Workbook, vp: &Viewport, geom: &GridGeometry) -> DisplayList {
    build_display_list_with_geometry(
        wb,
        SheetId(0),
        vp,
        &[],
        geom,
        None,
        &[],
        |_| -> Result<ChartSpace, _> { unreachable!() },
    )
    .unwrap()
}

#[test]
fn hidden_last_frozen_column_does_not_make_an_anchor_scrolled() {
    let mut wb = styled_merge_workbook("B1:F1", "Banner", "#123456", "#ff0000");
    wb.sheets[0].freeze_pane = Some(FreezePane::new(0, 2, CellRef::new(0, 2)));
    wb.sheets[0].col_widths.insert(1, 0.0);
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        x: geom.col_x(4) - geom.col_x(2) + 1.0,
        ..viewport(&geom)
    };
    let frame = build_display_list(&wb, SheetId(0), &vp).unwrap();
    wb.sheets[0].set_cell(CellRef::new(0, 1), xlsx_model::Cell::default());
    assert_eq!(frame, build_display_list(&wb, SheetId(0), &vp).unwrap());
}

#[test]
fn hidden_anchor_skips_formats_ghosts_and_link_label() {
    for hide_row in [false, true] {
        let mut wb = workbook("A1:D4");
        if hide_row {
            wb.sheets[0].row_heights.insert(0, 0.0);
        } else {
            wb.sheets[0].col_widths.insert(0, 0.0);
        }
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let vp = viewport(&geom);
        let plain = build_display_list(&wb, SheetId(0), &vp).unwrap();
        wb.sheets[0].hyperlinks.push(display_link("A1"));
        let ghost = GhostEdit {
            row: 0,
            col: 0,
            old_text: "Old".into(),
            new_text: "New".into(),
            alignment_value: CellValue::Text {
                value: "New".into(),
            },
        };
        let dl = build_display_list_with_geometry_and_formats(
            &wb,
            SheetId(0),
            &vp,
            &[ghost],
            &geom,
            None,
            &[],
            None,
            |chart| {
                Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                    part: chart.part.clone(),
                })
            },
            |rows, cols| {
                let mut formats = CellFormats::new();
                if rows.iter().any(|r| r.contains(&0)) && cols.iter().any(|c| c.contains(&0)) {
                    formats.insert(
                        (0, 0),
                        Arc::new(DifferentialFormat {
                            fill: Some("#abcdef".into()),
                            ..DifferentialFormat::default()
                        }),
                    );
                }
                formats
            },
        )
        .unwrap();
        assert_eq!(dl, plain);
    }
}

#[test]
fn scrolled_link_region_covers_merged_box() {
    let mut wb = workbook("A1:D4");
    wb.sheets[0].hyperlinks.push(display_link("A1"));
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        x: geom.col_x(1) + 1.0,
        y: geom.row_y(1) + 1.0,
        ..viewport(&geom)
    };
    let dl = build_display_list(&wb, SheetId(0), &vp).unwrap();
    assert!(dl.commands.iter().any(|cmd| matches!(
        cmd, DrawCmd::Text { text, .. } if &**text == "Jump"
    )));
    assert_eq!(dl.hyperlinks.len(), 1);
    let region = &dl.hyperlinks[0];
    assert_eq!(
        (region.top, region.left, region.bottom, region.right),
        (0, 0, 3, 3)
    );
    assert_eq!(region.location.as_deref(), Some("Merged!G7"));
}

#[test]
fn scrolled_out_merge_anchor_paints_ghosts() {
    let wb = styled_merge_workbook("A1:D1", "Original", "#123456", "#000000");
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    let vp = Viewport {
        x: geom.col_x(1) + 10.0,
        y: 0.0,
        ..viewport(&geom)
    };
    let ghost = GhostEdit {
        row: 0,
        col: 0,
        old_text: "Original".into(),
        new_text: "Updated".into(),
        alignment_value: CellValue::Text {
            value: "Updated".into(),
        },
    };
    let ghost_dl = build_display_list_with_ghosts(&wb, SheetId(0), &vp, &[ghost]).unwrap();
    assert!(ghost_dl.commands.iter().any(|cmd| matches!(
        cmd,
        DrawCmd::Text {
            text,
            ghost: true,
            ..
        } if &**text == "Updated"
    )));
}

mod lookup_bounds {
    use super::*;

    fn store(sheet: &mut Sheet, at: CellRef) {
        sheet.set_calculated_value(at, CellValue::Number { value: 1.0 });
    }

    fn frame_index<'a>(
        sheet: &'a Sheet,
        geom: &GridGeometry,
        rows: &AxisLayout,
        cols: &AxisLayout,
    ) -> MergeIndex<'a> {
        let last = rows.tracks.last().unwrap().index;
        let mut index = MergeIndex::new(&sheet.merges, rows.start()..=last);
        let styles = Stylesheet::default();
        let conventions = FormatConventions::default();
        let mut fx = FrameStyles::new(&styles, sheet, &[], SheetId(0), &conventions);
        index.index_scrolled(sheet, geom, rows, cols, &mut fx, &[]);
        index
    }

    #[test]
    fn intersects_matches_a_scan_even_for_inverted_ranges() {
        let mut wb = workbook("A1:A2");
        let sheet = &mut wb.sheets[0];
        for row in (3..1000).step_by(4) {
            sheet.row_heights.insert(row, 0.0);
        }
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            height: geom.row_y(1000),
            ..viewport(&geom)
        };
        let (rows, _, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
        for i in 0u32..512 {
            let start = (i * 73) % 1024;
            let end = (i * 31 + 1) % 1024;
            for end in [end, start, start.saturating_sub(1), start + 1] {
                let scan = rows.ranges.iter().any(|r| r.start <= end && r.end > start);
                assert_eq!(rows.intersects_sorted(start, end), scan, "{start}..={end}");
            }
        }
    }

    #[test]
    fn hidden_rows_between_visible_tracks_keep_no_tall_merges() {
        let mut wb = workbook("A4:B68");
        let sheet = &mut wb.sheets[0];
        store(sheet, CellRef::new(0, 0));
        for row in 3..68 {
            sheet.row_heights.insert(row, 0.0);
        }
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(1),
            ..viewport(&geom)
        };
        let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
        assert!(rows.contains(2) && rows.contains(68));
        let index = frame_index(sheet, &geom, &rows, &cols);
        assert!(index.tall.is_empty());
    }

    #[test]
    fn bordered_banners_do_not_probe_offscreen_tall_merges_during_paint() {
        let mut wb = workbook("A1:Z1");
        wb.sheets[0].merges.clear();
        for row in 0..40 {
            let at = CellRef::new(row, 0);
            wb.sheets[0]
                .merges
                .push(CellRange::new(at, CellRef::new(row, 25)));
            set_bordered_cell(
                &mut wb,
                at,
                Border {
                    bottom: Some(edge(BorderStyle::Thin, "#ff0000")),
                    right: Some(edge(BorderStyle::Thin, "#ff0000")),
                    ..Default::default()
                },
            );
        }
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let vp = Viewport {
            x: geom.col_x(1),
            width: geom.col_x(27),
            height: geom.row_y(41),
            ..viewport(&geom)
        };
        let counts = |wb: &Workbook| {
            MERGE_LOOKUPS.set(0);
            MERGE_PROBES.set(0);
            let frame = frame_with_geometry(wb, &vp, &geom);
            let red = |cmd: &&DrawCmd| matches!(cmd, DrawCmd::Line { color, .. } if &**color == "#ff0000");
            assert_eq!(frame.commands.iter().filter(red).count(), 80);
            (MERGE_LOOKUPS.get(), MERGE_PROBES.get())
        };
        let baseline = counts(&wb);
        wb.sheets[0].merges.extend((1..=10_000).map(|i| {
            let row = i * 65;
            CellRange::new(CellRef::new(row, 0), CellRef::new(row + 64, 25))
        }));
        assert_eq!(counts(&wb), baseline);
    }

    #[test]
    fn blank_tall_merges_check_each_offscreen_link_once() {
        let mut wb = workbook("A1:A65");
        let sheet = &mut wb.sheets[0];
        sheet.merges = (0..50)
            .map(|c| CellRange::new(CellRef::new(0, c), CellRef::new(64, c)))
            .collect();
        sheet.hyperlinks = (1..=10_000)
            .map(|i| Hyperlink {
                range: CellRange::new(CellRef::new(i * 65, 0), CellRef::new(i * 65 + 64, 0)),
                ..display_link("A1")
            })
            .collect();
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(1),
            width: geom.col_x(50) - 1.0,
            ..viewport(&geom)
        };
        let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
        LINK_PROBES.set(0);
        let index = frame_index(sheet, &geom, &rows, &cols);
        assert_eq!(index.tall.len(), 50);
        assert!(index.scrolled.is_empty());
        assert_eq!(LINK_PROBES.get(), 10_000);
        for col in 0..50 {
            store(sheet, CellRef::new(0, col));
        }
        LINK_PROBES.set(0);
        assert_eq!(frame_index(sheet, &geom, &rows, &cols).scrolled.len(), 50);
        assert_eq!(LINK_PROBES.get(), 0);
    }

    #[test]
    fn inverted_link_still_paints_at_its_scrolled_start() {
        let mut wb = workbook("B2:D70");
        let sheet = &mut wb.sheets[0];
        let mut link = display_link("B2");
        link.range.end = CellRef::new(1, 0);
        sheet.hyperlinks.push(link);
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(3),
            ..viewport(&geom)
        };
        let frame = frame_with_geometry(&wb, &vp, &geom);
        assert_eq!(frame.hyperlinks.len(), 1);
        let region = &frame.hyperlinks[0];
        assert_eq!(
            (region.top, region.left, region.bottom, region.right),
            (1, 1, 69, 3)
        );
        assert!(frame.commands.iter().any(|cmd| matches!(
            cmd, DrawCmd::Text { text, .. } if &**text == "Jump"
        )));
    }

    #[test]
    fn crossing_tall_stacks_paint_with_linear_probes() {
        for count in [32, 512] {
            let mut wb = workbook("A1:D65");
            let sheet = &mut wb.sheets[0];
            sheet.format.hide_gridlines = true;
            sheet.merges.clear();
            for i in 0..count {
                let at = CellRef::new(i * 65, i % 2);
                sheet
                    .merges
                    .push(CellRange::new(at, CellRef::new(at.row + 64, 4)));
                sheet.hyperlinks.push(display_link(&at.to_a1()));
            }
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                x: geom.col_x(2),
                height: geom.row_y(count * 65) - 1.0,
                ..viewport(&geom)
            };
            MERGE_PROBES.set(0);
            let frame = frame_with_geometry(&wb, &vp, &geom);
            let labels = frame
                .commands
                .iter()
                .filter(|cmd| matches!(cmd, DrawCmd::Text { text, .. } if &**text == "Jump"));
            assert_eq!(labels.count(), count as usize);
            assert!(MERGE_PROBES.get() <= 4 * count as usize);
        }
    }

    #[test]
    fn nonadjacent_tall_overlap_disables_the_whole_search() {
        let mut wb = workbook("A1:A3");
        let sheet = &mut wb.sheets[0];
        store(sheet, CellRef::new(0, 0));
        let visible_tall = ["B1:F65", "C70:E134", "D2:G66"];
        for range in visible_tall {
            sheet.merges.push(CellRange::parse_a1(range).unwrap());
        }
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(1),
            height: geom.row_y(80),
            ..viewport(&geom)
        };
        MERGE_PROBES.set(0);
        let expected = without_search(&wb, &vp, &geom);
        let baseline = MERGE_PROBES.replace(0);
        let frame = frame_with_geometry(&wb, &vp, &geom);
        assert_eq!(frame.commands, expected.commands);
        const FILTER_AND_SWEEP: usize = 1 + 2;
        assert!(MERGE_PROBES.get() <= baseline + FILTER_AND_SWEEP * visible_tall.len());
    }

    #[test]
    fn offscreen_links_skip_merge_lookups() {
        let mut wb = workbook("A1:D100");
        store(&mut wb.sheets[0], CellRef::new(100, 25));
        store(&mut wb.sheets[0], CellRef::new(100, 26));
        let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
        let vp = Viewport {
            x: geom.col_x(2) + 1.0,
            ..viewport(&geom)
        };
        let lookups = |wb: &Workbook| {
            MERGE_LOOKUPS.set(0);
            MERGE_PROBES.set(0);
            build_display_list(wb, SheetId(0), &vp).unwrap();
            (MERGE_LOOKUPS.get(), MERGE_PROBES.get())
        };
        let baseline = lookups(&wb);
        wb.sheets[0].hyperlinks.push(display_link("A1"));
        wb.sheets[0].hyperlinks.push(display_link("B101"));
        assert_eq!(lookups(&wb), baseline);
    }

    #[test]
    fn scrolled_merge_lookups_are_bounded_by_visible_tracks() {
        let mut wb = workbook("A1:A2");
        let sheet = &mut wb.sheets[0];
        sheet.merges =
            (0..100)
                .map(|col| CellRange::new(CellRef::new(0, col), CellRef::new(MAX_ROWS - 1, col)))
                .chain((0..2000).map(|i| {
                    CellRange::new(CellRef::new(2 * i, 100), CellRef::new(2 * i + 1, 110))
                }))
                .collect();
        for col in 0..100 {
            store(sheet, CellRef::new(0, col));
        }
        store(sheet, CellRef::new(2000, 100));
        let geom = GridGeometry::new(sheet, &wb.styles);
        for col in [50, 97, 102] {
            let vp = Viewport {
                x: geom.col_x(col),
                y: geom.row_y(2001),
                ..viewport(&geom)
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            MERGE_LOOKUPS.set(0);
            MERGE_PROBES.set(0);
            let anchors = frame_index(sheet, &geom, &rows, &cols).scrolled;
            assert!(!anchors.is_empty());
            assert_eq!(MERGE_LOOKUPS.get(), 0);
            let probes = MERGE_PROBES.get();
            assert!(probes >= anchors.len());
            assert!(probes <= 16 * (rows.tracks.len() + cols.tracks.len()));
        }
    }

    #[test]
    fn first_body_row_seeks_visible_merges_and_finds_content_after_a_gap() {
        let mut wb = workbook("A1:A2");
        let sheet = &mut wb.sheets[0];
        sheet.merges = (0..8192)
            .map(|col| CellRange::new(CellRef::new(0, col), CellRef::new(1, col)))
            .collect();
        store(sheet, CellRef::new(0, 4100));
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            x: geom.col_x(4096),
            y: geom.row_y(1),
            width: geom.col_x(4104) - geom.col_x(4096) - 1.0,
            ..viewport(&geom)
        };
        let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
        MERGE_PROBES.set(0);
        let index = frame_index(sheet, &geom, &rows, &cols);
        assert_eq!(index.scrolled.len(), 1);
        assert!(index.scrolled.contains_key(&(0, 4100)));
        assert!(MERGE_PROBES.get() < 100);
    }

    #[test]
    fn visible_full_height_merges_probe_at_most_one_tall_range_per_lookup() {
        let mut wb = workbook("A1:A2");
        let sheet = &mut wb.sheets[0];
        for count in [50, 500] {
            sheet.merges = (0..count)
                .rev()
                .map(|col| CellRange::new(CellRef::new(0, col), CellRef::new(MAX_ROWS - 1, col)))
                .collect();
            for col in 0..count {
                store(sheet, CellRef::new(0, col));
            }
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                y: geom.row_y(1),
                width: geom.col_x(count) - 1.0,
                ..viewport(&geom)
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            assert_eq!(cols.tracks.len(), count as usize);
            MERGE_LOOKUPS.set(0);
            MERGE_PROBES.set(0);
            let anchors = frame_index(sheet, &geom, &rows, &cols).scrolled;
            assert_eq!(anchors.len(), cols.tracks.len());
            assert_eq!(MERGE_LOOKUPS.get(), 0);
            assert_eq!(MERGE_PROBES.get(), anchors.len());
        }
    }

    #[test]
    fn frozen_row_skips_tall_merges_between_the_panes() {
        let mut wb = workbook("A1:A65");
        let sheet = &mut wb.sheets[0];
        sheet.freeze_pane = Some(FreezePane::new(1, 0, CellRef::new(1, 0)));
        sheet.merges = (0..256)
            .flat_map(|i| {
                let row = i * 65;
                (0..50).map(move |col| {
                    CellRange::new(CellRef::new(row, col), CellRef::new(row + 64, col))
                })
            })
            .collect();
        let geom = GridGeometry::new(sheet, &wb.styles);
        for stack in [2, 240] {
            for col in 0..50 {
                store(sheet, CellRef::new(stack * 65, col));
            }
            let vp = Viewport {
                y: geom.row_y(stack * 65 + 10) - geom.row_y(1),
                width: geom.col_x(50) - 1.0,
                ..viewport(&geom)
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            assert_eq!(cols.tracks.len(), 50);
            MERGE_PROBES.set(0);
            let index = frame_index(sheet, &geom, &rows, &cols);
            assert_eq!(index.scrolled.len(), 50);
            assert_eq!(index.tall.len(), 100);
            assert_eq!(MERGE_PROBES.get(), 100);
        }
    }

    #[test]
    fn conflicting_row_groups_and_tall_duplicates_stop_early() {
        for (range, repeated) in [("A1:A4", "B1:B4"), ("A1:A65", "A1:A65")] {
            let mut wb = workbook(range);
            let sheet = &mut wb.sheets[0];
            store(sheet, CellRef::new(0, 0));
            let duplicate = CellRange::parse_a1(repeated).unwrap();
            sheet.merges.resize(10_001, duplicate);
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                y: geom.row_y(1),
                width: geom.col_x(1) - 1.0,
                ..viewport(&geom)
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            MERGE_PROBES.set(0);
            let index = frame_index(sheet, &geom, &rows, &cols);
            assert!(index.scrolled.is_empty());
            assert_eq!(MERGE_PROBES.get(), 0);
        }
    }

    fn without_search(wb: &Workbook, vp: &Viewport, geom: &GridGeometry) -> DisplayList {
        SKIP_SCROLLED.set(true);
        let frame = frame_with_geometry(wb, vp, geom);
        SKIP_SCROLLED.set(false);
        frame
    }

    fn compare_frame(wb: &Workbook, vp: &Viewport, geom: &GridGeometry) -> usize {
        MERGE_PROBES.set(0);
        let expected = without_search(wb, vp, geom);
        let baseline = MERGE_PROBES.replace(0);
        assert_eq!(frame_with_geometry(wb, vp, geom), expected);
        assert!(MERGE_PROBES.get() <= baseline);
        baseline
    }

    #[test]
    fn duplicate_frames_do_no_extra_merge_lookups() {
        for range in ["Z1:AA2", "A1:D2", "A1:D65", "A5:D69"] {
            let mut wb = workbook(range);
            let sheet = &mut wb.sheets[0];
            sheet.format.hide_gridlines = true;
            let merge = sheet.merges[0];
            sheet.merges.resize(100_000, merge);
            store(sheet, merge.start);
            store(sheet, CellRef::new(1, 4));
            store(sheet, CellRef::new(4, 4));
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                x: geom.col_x(1),
                y: geom.row_y(1),
                width: geom.col_x(6) - geom.col_x(1) - 1.0,
                height: geom.row_y(5) - geom.row_y(1) - 1.0,
            };
            let (rows, _, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            assert_eq!(rows.tracks.last().unwrap().index, 4);
            assert!(compare_frame(&wb, &vp, &geom) >= 100_000);
        }
    }

    #[test]
    fn adjacent_tall_overlap_disables_the_whole_search() {
        let mut wb = workbook("A1:A3");
        let sheet = &mut wb.sheets[0];
        store(sheet, CellRef::new(0, 0));
        sheet.merges.push(CellRange::parse_a1("B1:D65").unwrap());
        sheet.merges.push(CellRange::parse_a1("D2:F66").unwrap());
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(1),
            ..viewport(&geom)
        };
        compare_frame(&wb, &vp, &geom);
    }

    #[test]
    fn unpainted_merge_preserves_neighbor_spill_links_and_frozen_border() {
        let mut wb = workbook("C2:C80");
        set_bordered_cell(
            &mut wb,
            CellRef::new(0, 2),
            Border {
                bottom: Some(edge(BorderStyle::Thick, "#ff0000")),
                ..Default::default()
            },
        );
        let sheet = &mut wb.sheets[0];
        sheet.freeze_pane = Some(FreezePane::new(1, 0, CellRef::new(1, 0)));
        sheet.hyperlinks.push(display_link("A4:C5"));
        sheet.set_calculated_value(
            CellRef::new(3, 0),
            CellValue::Text {
                value: "A long label ending at the merged column".into(),
            },
        );
        let geom = GridGeometry::new(sheet, &wb.styles);
        let vp = Viewport {
            y: geom.row_y(3) - geom.row_y(1),
            ..viewport(&geom)
        };
        let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
        assert!(frame_index(sheet, &geom, &rows, &cols).scrolled.is_empty());
        let expected = without_search(&wb, &vp, &geom);
        assert_eq!(frame_with_geometry(&wb, &vp, &geom), expected);
    }

    #[test]
    fn unpainted_full_height_merges_need_at_most_one_probe_each() {
        for (count, outside) in [(500, 1000), (1000, 100_000)] {
            let mut wb = workbook("A1:A2");
            let sheet = &mut wb.sheets[0];
            sheet.merges = (0..count)
                .map(|c| CellRange::new(CellRef::new(0, c), CellRef::new(MAX_ROWS - 1, c)))
                .chain((0..outside).map(|r| {
                    CellRange::new(CellRef::new(r + 20, count), CellRef::new(r + 20, count + 1))
                }))
                .collect();
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                y: geom.row_y(1),
                width: geom.col_x(count) - 1.0,
                ..viewport(&geom)
            };
            assert_eq!(compare_frame(&wb, &vp, &geom), 0);
            for cells in [1, 4000] {
                for row in 0..cells {
                    let at = CellRef::new(MAX_ROWS - 1 - row, MAX_COLS - 1);
                    store(&mut wb.sheets[0], at);
                }
                let expected = without_search(&wb, &vp, &geom);
                MERGE_PROBES.set(0);
                assert_eq!(frame_with_geometry(&wb, &vp, &geom), expected);
                assert!(MERGE_PROBES.get() <= count as usize);
            }
        }
    }

    #[test]
    fn stacked_tall_merges_take_one_probe_per_visible_merge() {
        for count in [16, 512] {
            let mut wb = workbook("A1:A65");
            let sheet = &mut wb.sheets[0];
            sheet.merges.clear();
            for row in [0, 65, 130, 195] {
                for col in (0..count).rev() {
                    let at = CellRef::new(row, col);
                    sheet
                        .merges
                        .push(CellRange::new(at, CellRef::new(row + 64, col)));
                    store(sheet, at);
                }
            }
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                y: geom.row_y(1),
                width: geom.col_x(count) - 1.0,
                height: geom.row_y(250),
                ..viewport(&geom)
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            MERGE_PROBES.set(0);
            let index = frame_index(sheet, &geom, &rows, &cols);
            assert_eq!(index.scrolled.len(), count as usize);
            assert_eq!(MERGE_PROBES.get(), sheet.merges.len());
        }
    }

    fn paint_scanned(
        wb: &Workbook,
        vp: &Viewport,
        geom: &GridGeometry,
        rows: &AxisLayout,
        cols: &AxisLayout,
        merges: &MergeIndex,
        ghosts: &[GhostEdit],
    ) -> (Vec<DrawCmd>, Vec<HyperlinkRegion>) {
        let sheet = &wb.sheets[0];
        let conventions = FormatConventions::default();
        let mut fx = FrameStyles::new(&wb.styles, sheet, &[], SheetId(0), &conventions);
        let mut commands = vec![DrawCmd::FillRect {
            x: 0.0,
            y: 0.0,
            w: vp.width,
            h: vp.height,
            color: BACKGROUND_COLOR.into(),
            clip: None,
        }];
        let visible = |at: CellRef| rows.contains(at.row) && cols.contains(at.col);
        let bx = |at| cell_box(geom, rows, cols, merges, at);
        let mut borders = Vec::new();
        let mut boxes = Vec::new();
        emit_inherited_fills(&mut commands, sheet, &mut fx, rows, cols, merges, geom);
        emit_inherited_borders(&mut borders, sheet, &mut fx, rows, cols, merges, geom);
        for (at, _) in sheet.iter_cells() {
            let rect = bx(at);
            boxes.push(rect);
            let Some(rect) = rect else {
                continue;
            };
            let xf = fx.xf_at(at).clone();
            if let Some(fill) = &xf.fill {
                commands.push(fill.command(rect.clip, (0.0, 0.0)));
            }
            if let Some(border) = &xf.border {
                emit_borders(&mut borders, geom, rows, cols, merges, &mut fx, at, border);
            }
        }
        commands.extend(emit_grid_segments(
            &sheet.merges,
            geom,
            rows,
            cols,
            None,
            GRIDLINE_COLOR.into(),
        ));
        commands.extend(borders);
        let mut full = wb.clone();
        let source = &mut full.sheets[0];
        source.row_heights.clear();
        source.col_widths.clear();
        source.row_styles.clear();
        source.format.hide_gridlines = true;
        let grid = GridGeometry::new(source, &full.styles);
        let all = Viewport {
            width: grid.col_x(40),
            height: grid.row_y(320),
            ..viewport(&grid)
        };
        let mut unscrolled = frame_with_geometry(&full, &all, &grid);
        unscrolled.hyperlinks.retain_mut(|region| {
            let at = CellRef::new(region.top, region.left);
            if let Some((m, _, _)) = merges.scrolled_at(at) {
                region.bottom = m.end.row;
                region.right = m.end.col;
            } else if !visible(at) {
                boxes.push(None);
                return false;
            }
            boxes.push(bx(at));
            true
        });
        let mut labels = unscrolled
            .commands
            .into_iter()
            .filter(|cmd| matches!(cmd, DrawCmd::Text { .. }));
        for rect in boxes {
            let mut label = labels.next().unwrap();
            let Some(rect) = rect else {
                continue;
            };
            let DrawCmd::Text {
                x,
                y,
                clip,
                font_size,
                number_format,
                ..
            } = &mut label
            else {
                unreachable!()
            };
            *clip = rect.clip;
            *y = text_baseline(rect, *font_size, None, None);
            *x = rect.x + TEXT_PAD_PX;
            if let Some(layout) = number_format {
                layout.left = *x;
                layout.width = (rect.w - 2.0 * TEXT_PAD_PX).max(0.0);
                *x = rect.x + rect.w - TEXT_PAD_PX;
            }
            commands.push(label);
        }
        assert!(labels.next().is_none());
        for ghost in ghosts {
            let at = CellRef::new(ghost.row, ghost.col);
            if visible(at) || merges.scrolled_at(at).is_some() {
                let xf = fx.xf_at(at);
                let font = xf.font.as_ref();
                let font = GhostFont {
                    size: font
                        .and_then(|f| f.size_pt)
                        .map_or(FONT_SIZE_PT, |size| size as f32),
                    family: font.and_then(|f| f.family.clone()),
                    bold: font.is_some_and(|f| f.bold),
                    italic: font.is_some_and(|f| f.italic),
                    underline: font.is_some_and(|f| f.underline),
                    underline_style: font.and_then(|f| f.underline_style),
                };
                let align = resolve_align(xf.h, &ghost.alignment_value);
                emit_ghost(&mut commands, ghost, bx(at).unwrap(), font, align);
            }
        }
        append_frame_edges(&mut commands, rows, cols, vp, None);
        (commands, unscrolled.hyperlinks)
    }

    #[test]
    fn accepted_merges_match_a_plain_scan_of_valid_sheets() {
        let mut seed = 3371u32;
        let mut random = |bound: u32| {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            (seed >> 8) % bound
        };
        for case in 0..64 {
            let mut wb = workbook("A1:A2");
            let mut format = wb.styles.cell_format(None);
            format.fill = Fill::Solid(xlsx_model::Color::Rgb("#123456".into()));
            let xf = wb.styles.intern_cell_format(&format).unwrap().unwrap();
            format.border.bottom = Some(edge(BorderStyle::Thin, "#ff0000"));
            format.border.right = Some(edge(BorderStyle::Thin, "#ff0000"));
            let bordered = wb.styles.intern_cell_format(&format).unwrap();
            let sheet = &mut wb.sheets[0];
            sheet.merges.clear();
            let mut ghosts = Vec::new();
            let (fr, fc) = (random(4), random(4));
            sheet.freeze_pane = Some(FreezePane::new(fr, fc, CellRef::new(fr, fc)));
            for band in 0..4 {
                for block in 0..8 {
                    let row = band * 80 + random(5);
                    let col = block * 5 + random(2);
                    let at = CellRef::new(row, col);
                    let end = CellRef::new(row + 1 + random(74), col + 1 + random(3));
                    sheet.merges.push(CellRange::new(at, end));
                    let kind = random(6);
                    let kind = if band == 0 { block } else { kind };
                    match kind {
                        0 => store(sheet, at),
                        1 => sheet.hyperlinks.push(display_link(&at.to_a1())),
                        2 => ghosts.push(banner_ghost(at)),
                        3 => {
                            sheet.row_styles.insert(row, xf);
                        }
                        4 => sheet.set_cell(
                            at,
                            xlsx_model::Cell {
                                value: CellValue::Text { value: at.to_a1() },
                                style: bordered,
                                ..Default::default()
                            },
                        ),
                        _ => {}
                    }
                    if random(12) == 0 {
                        sheet.row_heights.insert(row, 0.0);
                    }
                    if random(12) == 0 {
                        sheet.col_widths.insert(col, 0.0);
                    }
                }
            }
            let sheet = &wb.sheets[0];
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                x: geom.col_x(fc + random(20)) - geom.col_x(fc),
                y: geom.row_y(fr + random(150)) - geom.row_y(fr),
                width: geom.col_x(20),
                height: geom.row_y(130),
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            let mut expected = MergeIndex::new(&sheet.merges, rows.start()..=320);
            expected.tall = expected.visible_tall(&rows, &cols).unwrap();
            for &m in &sheet.merges {
                let at = m.start;
                let row = at.row >= fr && geom.row_y(at.row) < vp.y + geom.row_y(fr);
                let col = at.col >= fc && geom.col_x(at.col) < vp.x + geom.col_x(fc);
                let painted = sheet.cell(at).is_some()
                    || sheet.row_styles.contains_key(&at.row)
                    || sheet.hyperlinks.iter().any(|link| link.range.start == at)
                    || ghosts.iter().any(|g| (g.row, g.col) == (at.row, at.col));
                if painted
                    && !sheet.row_hidden(at.row)
                    && !sheet.col_hidden(at.col)
                    && (row || col)
                    && (row || rows.contains(at.row))
                    && (col || cols.contains(at.col))
                    && rows.intersects(at.row, m.end.row)
                    && cols.intersects(at.col, m.end.col)
                {
                    let (r, y) = rows
                        .merge_span(at.row, m.end.row, |r| geom.row_y(r))
                        .unwrap();
                    let (c, x) = cols
                        .merge_span(at.col, m.end.col, |c| geom.col_x(c))
                        .unwrap();
                    let bx = box_from_spans(x, y, geom.row_y(m.end.row + 1) - geom.row_y(at.row));
                    expected
                        .scrolled
                        .insert((at.row, at.col), (m, CellRef::new(r, c), bx));
                }
            }
            let conventions = FormatConventions::default();
            let mut fx = FrameStyles::new(&wb.styles, sheet, &[], SheetId(0), &conventions);
            let mut index = MergeIndex::new(&sheet.merges, rows.start()..=320);
            index.index_scrolled(sheet, &geom, &rows, &cols, &mut fx, &ghosts);
            assert!(
                index.scrolled.keys().eq(expected.scrolled.keys()),
                "case {case}"
            );
            let (commands, links) =
                paint_scanned(&wb, &vp, &geom, &rows, &cols, &expected, &ghosts);
            let frame = build_display_list_with_ghosts(&wb, SheetId(0), &vp, &ghosts).unwrap();
            assert_eq!(frame.commands, commands, "case {case}");
            assert_eq!(frame.hyperlinks, links, "case {case}");
        }
    }

    #[test]
    fn slice_lookup_matches_source_order_on_valid_and_overlapping_sheets() {
        let mut seed = 3371u32;
        let mut random = |bound: u32| {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            (seed >> 8) % bound
        };
        let range = |r, c, end, last| CellRange::new(CellRef::new(r, c), CellRef::new(end, last));
        for case in 0..48 {
            let mut wb = workbook("A1:A65");
            let sheet = &mut wb.sheets[0];
            sheet.merges.clear();
            for col in (0..24).step_by(4) {
                let top = random(8);
                let right = col + if case % 2 == 1 { 3 } else { random(3) };
                sheet.merges.push(range(top, col, top + 64, right));
                sheet.merges.push(range(80, col + 1, 150, col + 1));
                sheet.merges.push(range(30, col + 3, 32, col + 3));
                if case % 2 == 1 {
                    sheet.merges.push(range(top, col + 2, top + 64, col + 3));
                    sheet.merges.push(range(30, col + 2, 33, col + 3));
                }
            }
            for i in 1..sheet.merges.len() {
                sheet.merges.swap(i, random(i as u32 + 1) as usize);
            }
            sheet.row_heights.insert(25, 0.0);
            sheet.col_widths.insert(6, 0.0);
            let geom = GridGeometry::new(sheet, &wb.styles);
            let vp = Viewport {
                x: geom.col_x(random(2)),
                y: geom.row_y(8 + random(16)),
                width: geom.col_x(20),
                height: geom.row_y(100),
            };
            let (rows, cols, _, _) = viewport_axes(sheet, &vp, &geom, false, None);
            let mut index = MergeIndex::new(&sheet.merges, 0..=150);
            if case % 2 == 0 {
                index.tall = index.visible_tall(&rows, &cols).unwrap();
            } else {
                assert!(index.visible_tall(&rows, &cols).is_none());
                let mut indices = index.scanned.clone();
                indices.sort_unstable_by_key(|&i| sheet.merges[i as usize].start.col);
                let mut right = 0;
                for i in indices {
                    right = right.max(sheet.merges[i as usize].end.col);
                    index.tall.push((i, right));
                }
            }
            for row in &rows.tracks {
                for col in &cols.tracks {
                    let at = CellRef::new(row.index, col.index);
                    let expected = index.covering(at);
                    assert_eq!(index.covering_in_view(at), expected, "{case} {at:?}");
                }
            }
        }
    }
}
