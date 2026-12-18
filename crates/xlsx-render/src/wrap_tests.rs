use super::*;
use xlsx_model::styles::{Alignment, Xf};
use xlsx_model::workbook::Cell;

fn wrap_alignment() -> Alignment {
    Alignment {
        wrap_text: true,
        ..Alignment::default()
    }
}

fn workbook(cells: &[(CellRef, CellValue, Alignment)]) -> Workbook {
    let mut wb = Workbook::default();
    let mut sheet = Sheet::new("Sheet1");
    for (index, (at, value, alignment)) in cells.iter().enumerate() {
        wb.styles.cell_xfs.push(Xf {
            alignment: Some(alignment.clone()),
            ..Xf::default()
        });
        sheet.set_cell(
            *at,
            Cell {
                value: value.clone(),
                style: Some(index as u32),
                ..Cell::default()
            },
        );
    }
    wb.sheets.push(sheet);
    wb
}

fn text(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

fn text_commands(wb: &Workbook) -> Vec<serde_json::Value> {
    let dl = build_display_list(
        wb,
        SheetId(0),
        &Viewport {
            x: 0.0,
            y: 0.0,
            width: 600.0,
            height: 400.0,
        },
    )
    .unwrap();
    dl.commands
        .iter()
        .filter(|cmd| matches!(cmd, DrawCmd::Text { .. }))
        .map(|cmd| serde_json::to_value(cmd).unwrap())
        .collect()
}

fn row_height(wb: &Workbook, row: u32) -> f32 {
    let geom = GridGeometry::new(&wb.sheets[0], &wb.styles);
    geom.row_y(row + 1) - geom.row_y(row)
}

fn line_px(size_pt: f64) -> f32 {
    geometry::row_pt_to_px(geometry::autofit_row_height_pt(size_pt))
}

fn assert_lines(wb: &Workbook, row: u32, lines: f32) {
    let height = row_height(wb, row);
    assert!(
        (height - lines * line_px(11.0)).abs() < 1e-3,
        "row {row}: {height}"
    );
}

#[test]
fn a_wrapped_text_cell_carries_its_wrap_box() {
    let mut wb = workbook(&[(
        CellRef::new(0, 0),
        text("PURCHASE \nTARGET"),
        Alignment {
            h: Some(HAlign::Center),
            ..wrap_alignment()
        },
    )]);
    wb.sheets[0].col_widths.insert(0, 10.0);
    wb.sheets[0].row_heights.insert(0, 28.8);
    let cmds = text_commands(&wb);
    let wrap = &cmds[0]["wrap"];
    let width = geometry::col_chars_to_px(10.0) - 2.0 * TEXT_PAD_PX;
    assert_eq!(wrap["width"].as_f64(), Some(f64::from(width)));
    assert_eq!(wrap["lineHeight"].as_f64(), Some(f64::from(line_px(11.0))));
    assert_eq!(wrap["valign"], "bottom");
    assert_eq!(cmds[0]["text"], "PURCHASE \nTARGET");
}

#[test]
fn indents_narrow_the_wrap_width_and_valign_follows_the_cell() {
    let wb = workbook(&[(
        CellRef::new(0, 0),
        text("indented label"),
        Alignment {
            h: Some(HAlign::Left),
            v: Some(VAlign::Top),
            indent: Some(2),
            ..wrap_alignment()
        },
    )]);
    let cmds = text_commands(&wb);
    let width = geometry::col_chars_to_px(geometry::DEFAULT_COL_WIDTH_CHARS)
        - 2.0 * TEXT_PAD_PX
        - 2.0 * geometry::indent_step_px(&wb.styles, None);
    assert_eq!(cmds[0]["wrap"]["width"].as_f64(), Some(f64::from(width)));
    assert_eq!(cmds[0]["wrap"]["valign"], "top");
}

#[test]
fn numbers_shrunk_and_rotated_text_never_wrap() {
    let wb = workbook(&[
        (
            CellRef::new(0, 0),
            CellValue::Number { value: 12345.5 },
            wrap_alignment(),
        ),
        (
            CellRef::new(1, 0),
            text("shrunk text"),
            Alignment {
                shrink_to_fit: true,
                ..wrap_alignment()
            },
        ),
        (
            CellRef::new(2, 0),
            text("rotated text"),
            Alignment {
                text_rotation: Some(45),
                ..wrap_alignment()
            },
        ),
        (
            CellRef::new(3, 0),
            text("stacked"),
            Alignment {
                text_rotation: Some(255),
                ..wrap_alignment()
            },
        ),
        (CellRef::new(4, 0), text("plain text"), Alignment::default()),
    ]);
    let cmds = text_commands(&wb);
    assert_eq!(cmds.len(), 5);
    for cmd in cmds {
        assert!(cmd.get("wrap").is_none(), "{cmd}");
    }
}

#[test]
fn an_unsized_row_grows_to_its_explicit_lines() {
    let wb = workbook(&[(CellRef::new(0, 0), text("a\nb\r\nc"), wrap_alignment())]);
    assert_lines(&wb, 0, 3.0);
}

#[test]
fn a_final_line_break_adds_no_line() {
    let wb = workbook(&[(CellRef::new(0, 0), text("a\nb\n"), wrap_alignment())]);
    assert_lines(&wb, 0, 2.0);
}

#[test]
fn an_unsized_row_grows_to_its_word_wrapped_lines() {
    let mut wb = workbook(&[(
        CellRef::new(0, 0),
        text("alpha beta gamma delta"),
        wrap_alignment(),
    )]);
    assert_lines(&wb, 0, 3.0);
    wb.sheets[0].col_widths.insert(0, 12.0);
    assert_lines(&wb, 0, 2.0);
}

#[test]
fn wrapped_rows_keep_explicit_heights_merges_and_unwrapped_cells() {
    let mut wb = workbook(&[
        (CellRef::new(0, 0), text("a\nb"), wrap_alignment()),
        (CellRef::new(1, 0), text("a\nb"), wrap_alignment()),
        (CellRef::new(2, 0), text("a\nb"), Alignment::default()),
        (
            CellRef::new(3, 0),
            CellValue::Number { value: 1.0 },
            wrap_alignment(),
        ),
    ]);
    wb.sheets[0].row_heights.insert(0, 20.0);
    wb.sheets[0]
        .merges
        .push(CellRange::new(CellRef::new(1, 0), CellRef::new(1, 2)));
    let default = geometry::row_pt_to_px(geometry::DEFAULT_ROW_HEIGHT_PT);
    assert_eq!(row_height(&wb, 0), geometry::row_pt_to_px(20.0));
    for row in 1..4 {
        assert!((row_height(&wb, row) - default).abs() < 1e-3, "row {row}");
    }
}

#[test]
fn a_pinned_sheet_never_grows_wrapped_rows() {
    let mut wb = workbook(&[(CellRef::new(0, 0), text("a\nb\nc"), wrap_alignment())]);
    wb.sheets[0].format.custom_height = true;
    assert_eq!(
        row_height(&wb, 0),
        geometry::row_pt_to_px(geometry::DEFAULT_ROW_HEIGHT_PT)
    );
}

#[test]
fn print_wraps_on_the_print_row_grid() {
    let wb = workbook(&[(CellRef::new(0, 0), text("BUY\nSELL"), wrap_alignment())]);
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
    let line = geometry::row_pt_to_px(14.0);
    assert!((geom.row_y(1) - geom.row_y(0) - 2.0 * line).abs() < 1e-3);
    let dl = build_print_display_list_with_charts(
        &wb,
        SheetId(0),
        &Viewport {
            x: 0.0,
            y: 0.0,
            width: 600.0,
            height: 400.0,
        },
        &metrics,
        false,
        &[],
        |_| {
            Err::<std::sync::Arc<ooxml_drawingml::chart::ChartSpace>, _>(
                RenderError::ChartSourceUnavailable {
                    part: "chart".into(),
                },
            )
        },
    )
    .unwrap();
    let text = dl
        .commands
        .iter()
        .find(|cmd| matches!(cmd, DrawCmd::Text { .. }))
        .map(|cmd| serde_json::to_value(cmd).unwrap())
        .unwrap();
    assert_eq!(text["wrap"]["lineHeight"].as_f64(), Some(f64::from(line)));
}

#[test]
fn a_wrapped_row_stops_at_excels_maximum_height() {
    let wb = workbook(&[(
        CellRef::new(0, 0),
        text(&vec!["a"; 1000].join("\n")),
        wrap_alignment(),
    )]);
    assert_eq!(row_height(&wb, 0), geometry::row_pt_to_px(409.5));
}

#[test]
fn a_cell_without_a_style_wraps_on_xf_0() {
    let mut wb = workbook(&[(CellRef::new(0, 0), text("a\nb"), wrap_alignment())]);
    wb.sheets[0].cell_mut(CellRef::new(0, 0)).unwrap().style = None;
    assert_lines(&wb, 0, 2.0);
    let wb_cmds = text_commands(&wb);
    assert!(wb_cmds[0]["wrap"].is_object(), "{wb_cmds:?}");
}

#[test]
fn accounting_text_padding_still_wraps() {
    let mut wb = workbook(&[(
        CellRef::new(0, 0),
        text("alpha beta gamma delta"),
        wrap_alignment(),
    )]);
    wb.styles.cell_xfs[0].num_fmt_id = Some(44);
    assert_lines(&wb, 0, 3.0);
    let cmds = text_commands(&wb);
    assert!(cmds[0]["wrap"].is_object(), "{cmds:?}");
    assert!(cmds[0].get("numberFormat").is_none(), "{cmds:?}");
}

#[test]
fn an_unsized_row_grows_to_the_formatted_text_it_wraps() {
    let mut wb = workbook(&[(CellRef::new(0, 0), text("x"), wrap_alignment())]);
    wb.styles
        .num_fmts
        .push((164, "0;0;0;\"alpha beta gamma delta \"@".into()));
    wb.styles.cell_xfs[0].num_fmt_id = Some(164);
    assert_lines(&wb, 0, 3.0);
    let cmds = text_commands(&wb);
    assert_eq!(cmds[0]["text"], "alpha beta gamma delta x", "{cmds:?}");
    assert!(cmds[0]["wrap"].is_object(), "{cmds:?}");
}

#[test]
fn a_wrapped_cell_measures_its_lines_against_its_whole_row_or_merge() {
    let mut wb = workbook(&[
        (CellRef::new(0, 0), text("a\nb\nc"), wrap_alignment()),
        (CellRef::new(1, 0), text("a\nb\nc"), wrap_alignment()),
    ]);
    wb.sheets[0].row_heights.insert(0, 40.0);
    wb.sheets[0].row_heights.insert(1, 15.0);
    wb.sheets[0].row_heights.insert(2, 15.0);
    wb.sheets[0]
        .merges
        .push(CellRange::new(CellRef::new(1, 0), CellRef::new(2, 0)));
    let max_lines = |scroll: f32| {
        let viewport = Viewport {
            x: 0.0,
            y: scroll,
            width: 200.0,
            height: 200.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &viewport).unwrap();
        dl.commands
            .iter()
            .filter(|cmd| matches!(cmd, DrawCmd::Text { .. }))
            .map(|cmd| serde_json::to_value(cmd).unwrap()["wrap"]["maxLines"].as_u64())
            .collect::<Vec<_>>()
    };
    assert_eq!(max_lines(0.0), [Some(3), Some(2)]);
    assert_eq!(max_lines(12.0), [Some(3), Some(2)]);
    assert_eq!(max_lines(60.0), [Some(2)]);
}

#[test]
fn a_merge_across_the_frozen_row_keeps_the_lines_of_its_whole_height() {
    let mut wb = workbook(&[(CellRef::new(0, 0), text("a\nb\nc"), wrap_alignment())]);
    let sheet = &mut wb.sheets[0];
    for row in 0..3 {
        sheet.row_heights.insert(row, 15.0);
    }
    sheet
        .merges
        .push(CellRange::new(CellRef::new(0, 0), CellRef::new(2, 0)));
    sheet.freeze_pane = Some(xlsx_model::FreezePane::new(1, 0, CellRef::new(1, 0)));
    let cmds = text_commands(&wb);
    assert!(!cmds.is_empty());
    for cmd in &cmds {
        assert_eq!(cmd["wrap"]["maxLines"], 3, "{cmds:?}");
    }
}

#[test]
fn a_merge_across_the_frozen_rows_lays_out_as_before() {
    let layout = |valign: VAlign| {
        let mut wb = workbook(&[(
            CellRef::new(0, 0),
            text("a\nb\nc"),
            Alignment {
                wrap_text: true,
                v: Some(valign),
                ..Alignment::default()
            },
        )]);
        let sheet = &mut wb.sheets[0];
        for row in 0..3 {
            sheet.row_heights.insert(row, 15.0);
        }
        sheet
            .merges
            .push(CellRange::new(CellRef::new(0, 0), CellRef::new(2, 0)));
        sheet.freeze_pane = Some(xlsx_model::FreezePane::new(1, 0, CellRef::new(1, 0)));
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 600.0,
            height: 400.0,
        };
        let dl = build_display_list(&wb, SheetId(0), &viewport).unwrap();
        dl.commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text {
                    x,
                    y,
                    text,
                    clip,
                    wrap: Some(text_wrap),
                    ..
                } => {
                    let lines =
                        wrap::wrap_lines(text, text_wrap.width, |line| line.len() as f32 * 7.0);
                    let count = wrap::wrapped_lines_kept(lines.len(), text_wrap);
                    let baselines: Vec<f32> = (0..count)
                        .map(|index| wrap::wrapped_line_y(*y, index, count, text_wrap))
                        .collect();
                    Some((*x, *clip, text_wrap.width, text_wrap.line_height, baselines))
                }
                _ => None,
            })
            .collect::<Vec<_>>()
    };
    let clip = Rect {
        x: 0.0,
        y: 0.0,
        w: 70.666664,
        h: 20.0,
    };
    let laid_out = |baselines: [f32; 3]| [(2.0, clip, 66.666664, 18.666666, baselines.to_vec())];
    assert_eq!(
        layout(VAlign::Bottom),
        laid_out([-22.266666, -3.5999994, 15.066667])
    );
    assert_eq!(layout(VAlign::Top), laid_out([12.266666, 30.933332, 49.6]));
    assert_eq!(
        layout(VAlign::Center),
        laid_out([-4.999999, 13.666667, 32.333332])
    );
}

#[derive(serde::Deserialize)]
#[serde(rename_all = "camelCase")]
struct FitCase {
    name: String,
    height: f32,
    line_height: f32,
    font_size: f32,
    max_lines: u32,
}

#[test]
fn the_shared_table_gives_the_most_wrapped_lines_a_row_keeps() {
    let cases: Vec<FitCase> =
        serde_json::from_str(include_str!("../tests/fixtures/wrapped-lines-fitting.json")).unwrap();
    let kept: Vec<(&str, Option<u32>)> = cases
        .iter()
        .map(|case| {
            let lines = wrap::max_wrapped_lines(case.height, case.line_height, case.font_size);
            (case.name.as_str(), lines)
        })
        .collect();
    let expected: Vec<(&str, Option<u32>)> = cases
        .iter()
        .map(|case| (case.name.as_str(), Some(case.max_lines)))
        .collect();
    assert_eq!(kept, expected);
}

fn kept_of_three(height: f32) -> usize {
    let text_wrap = TextWrap {
        width: 100.0,
        line_height: 20.0,
        valign: TextValign::Center,
        max_lines: wrap::max_wrapped_lines(height, 20.0, 11.0),
    };
    wrap::wrapped_lines_kept(3, &text_wrap)
}

#[test]
fn a_height_that_is_not_a_number_keeps_every_line() {
    let kept = [f32::INFINITY, f32::NEG_INFINITY, f32::NAN].map(kept_of_three);
    assert_eq!(kept, [3, 3, 3]);
}

#[test]
fn a_huge_height_keeps_every_line() {
    let kept = [1e30, f32::MAX].map(kept_of_three);
    assert_eq!(kept, [3, 3]);
}
