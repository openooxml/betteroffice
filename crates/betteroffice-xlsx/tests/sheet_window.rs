//! A sheet opens where Excel opens it: its first `sheetView`'s top left cell,
//! the frozen band that starts there, and its saved zoom.
use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, CellState, CellValue, DisplayList, DrawCmd, FreezePane,
    Op, RenderOptions, Sheet, SheetId, SnapshotBudget, Viewport, Workbook, WorkbookModel,
    WorkbookSnapshotBuilder, WorkbookSnapshotEncoder,
};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// Sheet 1 views from A6 with one frozen row and the body from A7, at 70%:
/// Excel freezes row 6. Sheet 2 views from A945 with no pane. Column A holds
/// `r<row>` on every row of both. Sheet 3 views from C1 with one frozen
/// column and the body from D1; row 1 holds `c<column>` in A to F.
fn source() -> Vec<u8> {
    source_hiding(&[])
}

/// [`source`] with `hidden` rows (1-based) hidden on sheet 1.
fn source_hiding(hidden: &[u32]) -> Vec<u8> {
    let rows = |hidden: &[u32]| {
        (1..=1000)
            .map(|row| {
                let flag = if hidden.contains(&row) { r#" hidden="1""# } else { "" };
                format!(
                    r#"<row r="{row}"{flag}><c r="A{row}" t="inlineStr"><is><t>r{row}</t></is></c></row>"#
                )
            })
            .collect::<String>()
    };
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Frozen"));
    model.sheets.push(Sheet::new("Scrolled"));
    model.sheets.push(Sheet::new("Columns"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let columns = (1..=6)
        .map(|col| {
            let letter = char::from(b'A' + col - 1);
            format!(r#"<c r="{letter}1" t="inlineStr"><is><t>c{col}</t></is></c>"#)
        })
        .collect::<String>();
    parts
        .iter_mut()
        .find(|(part, _)| part == "xl/worksheets/sheet3.xml")
        .unwrap()
        .1 = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetViews><sheetView topLeftCell="C1" workbookViewId="0"><pane xSplit="1" topLeftCell="D1" activePane="topRight" state="frozen"/></sheetView></sheetViews><sheetData><row r="1">{columns}</row></sheetData></worksheet>"#
    )
    .into_bytes();
    for (path, view, rows) in [
        (
            "xl/worksheets/sheet1.xml",
            r#"<sheetView topLeftCell="A6" zoomScale="70" zoomScaleNormal="70" workbookViewId="0"><pane ySplit="1" topLeftCell="A7" activePane="bottomLeft" state="frozen"/></sheetView>"#,
            rows(hidden),
        ),
        (
            "xl/worksheets/sheet2.xml",
            r#"<sheetView topLeftCell="A945" workbookViewId="0"/>"#,
            rows(&[]),
        ),
    ] {
        parts.iter_mut().find(|(part, _)| part == path).unwrap().1 = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetViews>{view}</sheetViews><sheetData>{rows}</sheetData></worksheet>"#
        )
        .into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The saved zoom the editor reads: `zoomScale` in the sheet's info payload.
fn zoom(workbook: &Workbook, sheet: u32) -> Option<u64> {
    let info: serde_json::Value =
        serde_json::from_str(&workbook.sheet_info_for_json(SheetId(sheet)).unwrap()).unwrap();
    info["zoomScale"].as_u64()
}

/// the texts whose baseline lies inside the top `height` pixels.
fn texts_within(frame: &DisplayList, height: u32) -> Vec<String> {
    frame
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Text { text, y, .. } if *y < height as f32 => Some(text.to_string()),
            _ => None,
        })
        .collect()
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
    assert_eq!(zoom(&workbook, 0), Some(70));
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
    assert_eq!(texts_within(&frame, height), ["r1", "r2", "r3", "r4", "r5"]);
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
fn the_columns_before_a_frozen_band_are_hidden_from_the_cursor_and_exported() {
    let workbook = Workbook::open(&source()).unwrap();
    let grid = opening_frame(&workbook, 2).grid;
    assert_eq!(grid.hidden_col_spans, vec![(0, 1)]);
    assert!(grid.hidden_row_spans.is_empty());
    assert_eq!(
        (
            grid.frozen_row_start,
            grid.frozen_col_start,
            grid.frozen_cols
        ),
        (None, Some(2), Some(3))
    );
    let options = RenderOptions {
        range: Some(CellRange::new(CellRef::new(0, 0), CellRef::new(0, 1))),
        ..RenderOptions::default()
    };
    let (frame, ..) = workbook
        .range_png_display_list_for(SheetId(2), &options)
        .unwrap();
    assert_eq!(texts(&frame)[..2], ["c1", "c2"]);
}

#[test]
fn hidden_rows_across_the_band_start_stay_hidden() {
    // rows 4 to 7: two before the band, its frozen row 6, and the body's first row.
    let workbook = Workbook::open(&source_hiding(&[4, 5, 6, 7])).unwrap();
    let grid = opening_frame(&workbook, 0).grid;
    assert_eq!(grid.hidden_row_spans, vec![(0, 4), (5, 6)]);
    assert_eq!(grid.frozen_row_start, Some(5));
}

/// [`source`] with "Frozen" declaring 15 pt rows, row 3 stored at 30 pt and
/// row 6, its frozen row, at 24 pt.
fn stored_heights() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&source()).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(part, _)| part == "xl/worksheets/sheet1.xml")
        .unwrap();
    *xml = String::from_utf8(xml.clone())
        .unwrap()
        .replace(
            "</sheetViews><sheetData>",
            r#"</sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>"#,
        )
        .replace(r#"<row r="3">"#, r#"<row r="3" ht="30">"#)
        .replace(r#"<row r="6">"#, r#"<row r="6" ht="24">"#)
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_frozen_band_past_a1_takes_only_its_own_stored_heights() {
    let mut workbook = Workbook::open(&stored_heights()).unwrap();
    // 24 pt is 32 px and the 15 pt body row 20 px; row 3's 30 pt takes none.
    let grid = opening_frame(&workbook, 0).grid;
    assert_eq!((grid.start_row, grid.divider_y), (5, Some(32.0)));
    assert_eq!(&grid.row_offsets[..3], &[0.0, 32.0, 52.0]);
    workbook
        .apply_ops(
            vec![
                Op::SetRowHeight {
                    sheet: SheetId(0),
                    row: 1,
                    height: Some(40.0),
                },
                Op::SetRowHeight {
                    sheet: SheetId(0),
                    row: 5,
                    height: Some(30.0),
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    // 30 pt is 40 px; row 2's 40 pt lies before the band.
    let grid = opening_frame(&workbook, 0).grid;
    assert_eq!((grid.start_row, grid.divider_y), (5, Some(40.0)));
    assert_eq!(&grid.row_offsets[..3], &[0.0, 40.0, 60.0]);
}

#[test]
fn a_frozen_column_band_past_a1_takes_only_its_own_width() {
    let mut workbook = Workbook::open(&source()).unwrap();
    let band = |workbook: &Workbook| {
        let grid = opening_frame(workbook, 2).grid;
        (grid.divider_x, grid.col_offsets[..2].to_vec())
    };
    // column C's width on the same sheet without its saved view, which hides nothing.
    let mut parts = ooxml_opc::unzip_parts(&source()).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(part, _)| part == "xl/worksheets/sheet3.xml")
        .unwrap();
    *xml = String::from_utf8(xml.clone())
        .unwrap()
        .replace(r#"topLeftCell="C1" "#, "")
        .replace(
            r#"<pane xSplit="1" topLeftCell="D1" activePane="topRight" state="frozen"/>"#,
            "",
        )
        .into_bytes();
    let unscrolled = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let width = unscrolled
        .cell_rect(SheetId(2), CellRef::new(0, 2))
        .unwrap()
        .w;
    assert!(width > 0.0);
    assert_eq!(band(&workbook), (Some(width), vec![0.0, width]));
    workbook
        .apply_ops(
            vec![Op::SetColWidth {
                sheet: SheetId(2),
                col: 0,
                width: Some(30.0),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(band(&workbook), (Some(width), vec![0.0, width]));
}

/// One sheet whose A2 holds text that wraps, saved with `views` as its
/// `sheetViews`.
fn wrapped_a2(views: &str) -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Wrapped"));
    model.styles.cell_xfs.push(Default::default());
    model.styles.cell_xfs.push(xlsx_model::Xf {
        alignment: Some(xlsx_model::Alignment {
            wrap_text: true,
            ..Default::default()
        }),
        ..Default::default()
    });
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    parts
        .iter_mut()
        .find(|(part, _)| part == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1 = format!(
        r#"<worksheet xmlns="{MAIN}">{views}<sheetData><row r="2"><c r="A2" s="1" t="inlineStr"><is><t>one two three four five six seven eight nine ten</t></is></c></row></sheetData></worksheet>"#
    )
    .into_bytes();
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[test]
fn rows_fit_wrapped_text_in_the_columns_before_a_frozen_band() {
    let row_two = |workbook: &Workbook| {
        let rect = workbook.cell_rect(SheetId(0), CellRef::new(1, 0)).unwrap();
        rect.h
    };
    let mut unscrolled = wrapped_a2("");
    // saved with its view at C1 and column C frozen: columns A and B are out of view.
    let mut scrolled = wrapped_a2(
        r#"<sheetViews><sheetView topLeftCell="C1" workbookViewId="0"><pane xSplit="1" topLeftCell="D1" activePane="topRight" state="frozen"/></sheetView></sheetViews>"#,
    );
    let narrow = row_two(&unscrolled);
    assert!(narrow > 20.0);
    assert_eq!(row_two(&scrolled), narrow);
    for workbook in [&mut unscrolled, &mut scrolled] {
        workbook
            .apply_ops(
                vec![Op::SetColWidth {
                    sheet: SheetId(0),
                    col: 0,
                    width: Some(20.0),
                }],
                CalculationOptions::default(),
            )
            .unwrap();
    }
    let wider = row_two(&unscrolled);
    assert!(wider > 20.0 && wider < narrow);
    assert_eq!(row_two(&scrolled), wider);
}

#[test]
fn the_pane_a_header_menu_writes_for_columns_keeps_the_row_band() {
    let mut workbook = Workbook::open(&source()).unwrap();
    // "Freeze columns A to B" on "Frozen": one row from row 7 kept, two columns from A1.
    workbook
        .apply_ops(
            vec![Op::SetFreezePane {
                sheet: SheetId(0),
                pane: Some(FreezePane::new(1, 2, CellRef::new(6, 2))),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let grid = opening_frame(&workbook, 0).grid;
    assert_eq!(
        (grid.start_row, grid.frozen_rows, grid.frozen_row_start),
        (5, Some(6), Some(5))
    );
    assert_eq!((grid.frozen_cols, grid.frozen_col_start), (Some(2), None));
    assert_eq!(texts(&opening_frame(&workbook, 0))[0], "r6");
}

#[cfg(feature = "raster")]
#[test]
fn a_proposal_renders_the_rows_before_a_frozen_band_as_accepting_it_would() {
    let mut workbook = Workbook::open(&source()).unwrap();
    let id = workbook
        .propose(
            betteroffice_xlsx::ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![betteroffice_xlsx::ProposalEditInput {
                    sheet: SheetId(0),
                    cell: CellRef::new(1, 0),
                    input: "proposed".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .id;
    let options = RenderOptions {
        range: Some(CellRange::new(CellRef::new(0, 0), CellRef::new(4, 0))),
        ..RenderOptions::default()
    };
    let proposed = workbook
        .render_proposal(&id, SheetId(0), &options, CalculationOptions::default())
        .unwrap();
    workbook
        .accept_proposal(&id, false, CalculationOptions::default())
        .unwrap();
    assert_eq!(
        workbook.render_sheet(SheetId(0), &options).unwrap(),
        proposed
    );
}

#[test]
fn a_sheet_without_a_pane_opens_at_its_top_left() {
    let workbook = Workbook::open(&source()).unwrap();
    let info = workbook.sheet_info_for(SheetId(1)).unwrap();
    assert_eq!(info.frozen_rows, 0);
    assert_eq!(zoom(&workbook, 1), None);
    assert_eq!(info.initial_scroll_y, 944.0 * 20.0);
    assert_eq!(texts(&opening_frame(&workbook, 1))[0], "r945");
}

#[test]
fn a_pane_set_in_the_editor_freezes_from_row_one() {
    let mut workbook = Workbook::open(&source()).unwrap();
    // a grid drawn from the saved view's band, which the new pane replaces.
    opening_frame(&workbook, 0);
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
    assert_eq!(frame.grid.divider_y, Some(40.0));
    assert_eq!(texts(&frame)[..3], ["r1", "r2", "r3"]);
}

/// the `topLeftCell` of each `sheetView` of `sheet` saved after `pane` is set on it.
fn saved_top_lefts(mut workbook: Workbook, sheet: u32, pane: FreezePane) -> Vec<String> {
    workbook
        .apply_ops(
            vec![Op::SetFreezePane {
                sheet: SheetId(sheet),
                pane: Some(pane),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let part = format!("xl/worksheets/sheet{}.xml", sheet + 1);
    let parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let (_, xml) = parts.into_iter().find(|(name, _)| *name == part).unwrap();
    let xml = String::from_utf8(xml).unwrap();
    xml.match_indices("<sheetView ")
        .map(|(start, _)| {
            let view = &xml[start..start + xml[start..].find('>').unwrap()];
            let at = view.find(r#"topLeftCell=""#).unwrap() + r#"topLeftCell=""#.len();
            view[at..at + view[at..].find('"').unwrap()].to_owned()
        })
        .collect()
}

/// a peer's workbook, built from a snapshot of `workbook`.
fn hydrate(workbook: &Workbook) -> Workbook {
    let budget = SnapshotBudget::new(256, 65_536).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(workbook, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(workbook).unwrap() {
        builder.push(&chunk).unwrap();
        builder.advance(budget).unwrap();
    }
    assert!((0..1_000).any(|_| builder.advance(budget).unwrap().is_ready()));
    builder.finish().unwrap().into_parts().0
}

/// [`source`] with a second window of "Frozen" saved at A20.
fn two_windows() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&source()).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(part, _)| part == "xl/worksheets/sheet1.xml")
        .unwrap();
    *xml = String::from_utf8(xml.clone())
        .unwrap()
        .replace(
            "</sheetView></sheetViews>",
            r#"</sheetView><sheetView topLeftCell="A20" workbookViewId="1"><pane ySplit="1" topLeftCell="A21" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>"#,
        )
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_pane_set_from_a1_saves_the_view_from_a1() {
    // Excel freezes a pane's tracks from the saved view: on each frozen axis
    // the save keeps where the editor draws the band.
    let cases = [
        // "Freeze rows 1 to 6" on "Frozen", saved at A6.
        (0, FreezePane::new(6, 0, CellRef::new(6, 0)), "A1"),
        // a body one row short of a band from A6 freezes from A1.
        (0, FreezePane::new(6, 0, CellRef::new(10, 0)), "A1"),
        // "Freeze columns A to B" keeps the row band from A6.
        (0, FreezePane::new(1, 2, CellRef::new(6, 2)), "A6"),
        // "Freeze columns A to B" on "Columns", saved at C1.
        (2, FreezePane::new(0, 2, CellRef::new(0, 2)), "A1"),
    ];
    for (sheet, pane, view) in cases {
        let workbook = Workbook::open(&source()).unwrap();
        assert_eq!(saved_top_lefts(workbook, sheet, pane), [view], "{pane:?}");
    }
}

#[test]
fn every_saved_view_freezes_the_band_the_editor_draws() {
    let rows_from_a1 = FreezePane::new(6, 0, CellRef::new(6, 0));
    let cols_keeping_a6 = FreezePane::new(1, 2, CellRef::new(6, 2));
    // a peer built from a snapshot has no window: it saves what the editor it
    // was built from draws.
    let peer = hydrate(&Workbook::open(&source()).unwrap());
    assert_eq!(saved_top_lefts(peer, 0, rows_from_a1), ["A1"]);
    let peer = hydrate(&Workbook::open(&source()).unwrap());
    assert_eq!(saved_top_lefts(peer, 0, cols_keeping_a6), ["A6"]);
    // a second window saved at A20 freezes the rows the first one does.
    let workbook = Workbook::open(&two_windows()).unwrap();
    assert_eq!(saved_top_lefts(workbook, 0, rows_from_a1), ["A1", "A1"]);
    let workbook = Workbook::open(&two_windows()).unwrap();
    assert_eq!(saved_top_lefts(workbook, 0, cols_keeping_a6), ["A6", "A6"]);
}

#[test]
fn a_save_keeps_the_sheet_view() {
    let workbook = Workbook::open(&source()).unwrap();
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    let info = saved.sheet_info_for(SheetId(0)).unwrap();
    assert_eq!((info.frozen_rows, zoom(&saved, 0)), (6, Some(70)));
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
    assert_eq!((info.frozen_rows, zoom(&restored, 0)), (6, Some(70)));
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
    assert_eq!((info.frozen_rows, zoom(&restored, 0)), (6, Some(70)));
    assert_eq!(opening_frame(&restored, 0).grid.start_row, 5);
    assert_eq!(
        restored
            .sheet_info_for(SheetId(1))
            .unwrap()
            .initial_scroll_y,
        944.0 * 20.0
    );
}
