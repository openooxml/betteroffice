//! A sheet opens where Excel opens it: its first `sheetView`'s top left cell,
//! the frozen band that starts there, and its saved zoom.
use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, CellState, CellValue, DisplayList, DrawCmd, FreezePane,
    Op, RenderOptions, Sheet, SheetId, Viewport, Workbook, WorkbookModel,
};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// Sheet 1 views from A6 with one frozen row and the body from A7, at 70%:
/// Excel freezes row 6. Sheet 2 views from A945 with no pane. Column A holds
/// `r<row>` on every row.
fn source() -> Vec<u8> {
    let rows = (1..=1000)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}" t="inlineStr"><is><t>r{row}</t></is></c></row>"#
            )
        })
        .collect::<String>();
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Frozen"));
    model.sheets.push(Sheet::new("Scrolled"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    for (path, view) in [
        (
            "xl/worksheets/sheet1.xml",
            r#"<sheetView topLeftCell="A6" zoomScale="70" zoomScaleNormal="70" workbookViewId="0"><pane ySplit="1" topLeftCell="A7" activePane="bottomLeft" state="frozen"/></sheetView>"#,
        ),
        (
            "xl/worksheets/sheet2.xml",
            r#"<sheetView topLeftCell="A945" workbookViewId="0"/>"#,
        ),
    ] {
        parts.iter_mut().find(|(part, _)| part == path).unwrap().1 = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetViews>{view}</sheetViews><sheetData>{rows}</sheetData></worksheet>"#
        )
        .into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn texts(frame: &DisplayList) -> Vec<String> {
    frame
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Text { text, .. } => Some(text.to_string()),
            _ => None,
        })
        .collect()
}

fn opening_frame(workbook: &Workbook, sheet: u32) -> DisplayList {
    let info = workbook.sheet_info_for(SheetId(sheet)).unwrap();
    workbook
        .display_list_for(
            SheetId(sheet),
            &Viewport {
                x: info.initial_scroll_x,
                y: info.initial_scroll_y,
                width: 400.0,
                height: 200.0,
            },
        )
        .unwrap()
}

#[test]
fn a_frozen_band_starts_at_the_sheet_views_top_left() {
    let workbook = Workbook::open(&source()).unwrap();
    let info = workbook.sheet_info_for(SheetId(0)).unwrap();
    assert_eq!(info.frozen_rows, 6);
    assert_eq!(info.zoom_scale, Some(70));
    let frame = opening_frame(&workbook, 0);
    assert_eq!(frame.grid.start_row, 5);
    assert_eq!(frame.grid.divider_y, Some(20.0));
    let texts = texts(&frame);
    assert_eq!(texts[..3], ["r6", "r7", "r8"]);
    assert!(
        !texts
            .iter()
            .any(|text| ["r1", "r2", "r3", "r4", "r5"].contains(&text.as_str()))
    );
}

#[test]
fn the_tracks_before_a_frozen_band_are_hidden_from_the_cursor() {
    let workbook = Workbook::open(&source()).unwrap();
    let grid = opening_frame(&workbook, 0).grid;
    assert_eq!(grid.hidden_row_spans, vec![(0, 4)]);
    assert!(grid.hidden_col_spans.is_empty());
    assert_eq!(
        (grid.frozen_row_start, grid.frozen_col_start),
        (Some(5), None)
    );
}

#[test]
fn an_export_draws_the_rows_before_a_frozen_band() {
    let workbook = Workbook::open(&source()).unwrap();
    let rows = CellRange::new(CellRef::new(0, 0), CellRef::new(4, 0));
    let options = RenderOptions {
        range: Some(rows),
        ..RenderOptions::default()
    };
    let (frame, _, height) = workbook
        .range_png_display_list_for(SheetId(0), &options)
        .unwrap();
    assert_eq!(height, 100);
    assert_eq!(texts(&frame), ["r1", "r2", "r3", "r4", "r5"]);
    let options = RenderOptions {
        max_height: Some(200),
        ..RenderOptions::default()
    };
    let (frame, ..) = workbook
        .range_png_display_list_for(SheetId(0), &options)
        .unwrap();
    assert_eq!(texts(&frame)[..3], ["r1", "r2", "r3"]);
}

#[test]
fn a_sheet_without_a_pane_opens_at_its_top_left() {
    let workbook = Workbook::open(&source()).unwrap();
    let info = workbook.sheet_info_for(SheetId(1)).unwrap();
    assert_eq!(info.frozen_rows, 0);
    assert_eq!(info.zoom_scale, None);
    assert_eq!(info.initial_scroll_y, 944.0 * 20.0);
    assert_eq!(texts(&opening_frame(&workbook, 1))[0], "r945");
}

#[test]
fn a_pane_set_in_the_editor_freezes_from_row_one() {
    let mut workbook = Workbook::open(&source()).unwrap();
    workbook
        .apply_ops(
            vec![Op::SetFreezePane {
                sheet: SheetId(0),
                pane: Some(FreezePane::new(2, 0, CellRef::new(2, 0))),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let info = workbook.sheet_info_for(SheetId(0)).unwrap();
    assert_eq!(info.frozen_rows, 2);
    let frame = opening_frame(&workbook, 0);
    assert_eq!(frame.grid.start_row, 0);
    assert_eq!(texts(&frame)[..3], ["r1", "r2", "r3"]);
}

#[test]
fn a_save_keeps_the_sheet_view() {
    let workbook = Workbook::open(&source()).unwrap();
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    let info = saved.sheet_info_for(SheetId(0)).unwrap();
    assert_eq!((info.frozen_rows, info.zoom_scale), (6, Some(70)));
    assert_eq!(
        saved.sheet_info_for(SheetId(1)).unwrap().initial_scroll_y,
        944.0 * 20.0
    );
}

#[test]
fn a_recovered_session_keeps_the_sheet_view() {
    let workbook = Workbook::open(&source()).unwrap();
    let checkpoint = workbook.recovery_checkpoint(0, None).unwrap();
    let (restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    let info = restored.sheet_info_for(SheetId(0)).unwrap();
    assert_eq!((info.frozen_rows, info.zoom_scale), (6, Some(70)));
    assert_eq!(opening_frame(&restored, 0).grid.start_row, 5);
    assert_eq!(
        restored
            .sheet_info_for(SheetId(1))
            .unwrap()
            .initial_scroll_y,
        944.0 * 20.0
    );
}

#[test]
fn a_recovered_collaborative_session_keeps_the_sheet_view_after_a_peer_edit() {
    let bytes = source();
    let mut peer = Workbook::open_collaborative(&bytes, 1_001).unwrap();
    let session = Workbook::open_collaborative(&bytes, 2_002).unwrap();
    let checkpoint = session.recovery_checkpoint(0, None).unwrap();
    let (mut restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    let edit = CellState {
        value: CellValue::Text {
            value: "peer".into(),
        },
        ..Default::default()
    };
    peer.apply_ops(
        vec![Op::SetCell {
            sheet: SheetId(1),
            at: CellRef::new(0, 1),
            cell: edit,
        }],
        CalculationOptions::default(),
    )
    .unwrap();
    let update = peer
        .encode_diff_v1(&restored.encode_state_vector_v1())
        .unwrap();
    restored
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert!(
        restored.model().sheets[1]
            .cell(CellRef::new(0, 1))
            .is_some()
    );
    let info = restored.sheet_info_for(SheetId(0)).unwrap();
    assert_eq!((info.frozen_rows, info.zoom_scale), (6, Some(70)));
    assert_eq!(opening_frame(&restored, 0).grid.start_row, 5);
    assert_eq!(
        restored
            .sheet_info_for(SheetId(1))
            .unwrap()
            .initial_scroll_y,
        944.0 * 20.0
    );
}
