#![cfg(feature = "raster")]

use betteroffice_agents::xlsx::{Anchor, Margin, RenderAround, RenderedArea};
use betteroffice_agents::{XlsxAgentWorkbook, attach_xlsx};
use betteroffice_xlsx::{
    CellRange, CellRef, FreezePane, Op, RenderOptions, Sheet, SheetId, Viewport, Workbook,
    WorkbookModel,
};
use serde_json::json;
use xlsx_render::geometry::{geometry_prefix_counters, reset_geometry_counters};

const SHOWCASE: &[u8] = include_bytes!("../../../apps/demo/public/showcase.xlsx");

fn at(row: u32, col: u32) -> CellRef {
    CellRef {
        row,
        col,
        abs_row: false,
        abs_col: false,
    }
}

fn request(range: CellRange, margin: Margin) -> RenderAround {
    RenderAround {
        anchor: Anchor {
            sheet: "sheet:0".into(),
            range: range.to_a1(),
        },
        margin,
        scale: 1.5,
        max_width: None,
        max_height: None,
    }
}

fn workbook_with_sheet(sheet: Sheet) -> XlsxAgentWorkbook {
    let workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    })
    .unwrap();
    attach_xlsx(workbook)
}

fn assert_contains_anchor(area: &RenderedArea, range: CellRange) {
    let drawn = CellRange::parse_a1(&area.range).unwrap();
    assert!(drawn.contains(range.start) && drawn.contains(range.end));
    let anchor = area.anchor_bounds[0];
    assert!(area.bounds.x <= anchor.x && area.bounds.y <= anchor.y);
    assert!(area.bounds.x + area.bounds.width >= anchor.x + anchor.width);
    assert!(area.bounds.y + area.bounds.height >= anchor.y + anchor.height);
}

#[test]
fn a_range_with_margin_is_the_render_of_the_widened_range() {
    let workbook = attach_xlsx(Workbook::open_for_read(SHOWCASE).unwrap());
    let range = CellRange {
        start: at(4, 2),
        end: at(6, 3),
    };
    let area = workbook
        .render_around(&request(range, Margin { rows: 2, cols: 1 }))
        .unwrap();
    let widened = CellRange {
        start: at(2, 1),
        end: at(8, 4),
    };
    assert_eq!(area.range, widened.to_a1());
    assert_eq!(area.sheet, "sheet:0");
    let expected = workbook
        .workbook()
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                range: Some(widened),
                scale: 1.5,
                max_width: None,
                max_height: None,
                ..Default::default()
            },
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
    assert_eq!((area.width, area.height), (expected.width, expected.height));
    let anchor = area.anchor_bounds[0];
    assert!(anchor.x >= area.bounds.x && anchor.y >= area.bounds.y);
    assert!(anchor.x + anchor.width <= area.bounds.x + area.bounds.width + 0.01);
    assert!(anchor.y + anchor.height <= area.bounds.y + area.bounds.height + 0.01);
}

#[test]
fn the_margin_stops_at_the_sheet_edge() {
    let workbook = attach_xlsx(Workbook::open_for_read(SHOWCASE).unwrap());
    let range = CellRange {
        start: at(0, 0),
        end: at(1, 1),
    };
    let area = workbook
        .render_around(&request(range, Margin { rows: 3, cols: 3 }))
        .unwrap();
    let drawn = CellRange::parse_a1(&area.range).unwrap();
    assert_eq!(drawn.start, at(0, 0));
    assert_eq!(drawn.end, at(4, 4));
    assert_eq!(area.bounds.x, 0.0);
    assert_eq!(area.bounds.y, 0.0);
    let backwards = CellRange {
        start: at(3, 3),
        end: at(1, 1),
    };
    let error = workbook
        .render_around(&request(backwards, Margin::default()))
        .unwrap_err();
    assert_eq!(error.code, "INVALID_RANGE");
}

#[test]
fn a_capped_render_reports_what_it_drew() {
    let mut sheet = Sheet::new("Data");
    sheet.col_widths.extend([(0, 5.0), (1, 5.0)]);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange {
        start: at(0, 0),
        end: at(2, 1),
    };
    let mut request = request(range, Margin { rows: 3, cols: 8 });
    request.max_width = Some(150);
    let area = workbook.render_around(&request).unwrap();
    assert!(area.width <= 150);
    assert!(area.bounds.width * f64::from(request.scale) <= 150.0 + 1.0);
    assert!(CellRange::parse_a1(&area.range).unwrap().end.col < 1 + 8);
    assert_contains_anchor(&area, range);
    let expected = workbook
        .workbook()
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                range: Some(CellRange {
                    start: at(0, 0),
                    end: at(5, 9),
                }),
                scale: request.scale,
                max_width: Some(150),
                max_height: None,
                ..Default::default()
            },
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
}

#[test]
fn a_width_cap_scales_down_a_cell_wider_than_the_crop() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("D4").unwrap();
    let mut request = request(range, Margin { rows: 0, cols: 3 });
    request.scale = 1.0;
    request.max_width = Some(20);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.width, 20);
    assert_contains_anchor(&area, range);
}

#[test]
fn a_width_cap_keeps_partial_leading_margin_at_the_last_column() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("XFD1").unwrap();
    let mut request = request(range, Margin { rows: 0, cols: 1 });
    request.scale = 1.0;
    request.max_width = Some(80);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.width, 80);
    assert_eq!(area.bounds.width, 80.0);
    assert_eq!(area.anchor_bounds[0].x - area.bounds.x, 16.0);
    assert_eq!(area.range, "XFC1:XFD1");
    assert_contains_anchor(&area, range);
    let expected = workbook
        .workbook()
        .render_png(
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: Viewport {
                    x: area.bounds.x as f32,
                    y: area.bounds.y as f32,
                    width: area.bounds.width as f32,
                    height: area.bounds.height as f32,
                },
            },
            &RenderOptions::default(),
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
}

#[test]
fn width_and_height_caps_trim_margin_around_a_range() {
    let mut sheet = Sheet::new("Data");
    sheet.col_widths.extend([(9, 4.0), (10, 4.0)]);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("J10:K11").unwrap();
    let mut request = request(range, Margin { rows: 5, cols: 5 });
    request.scale = 1.0;
    request.max_width = Some(100);
    request.max_height = Some(60);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!((area.width, area.height), (100, 60));
    assert_eq!((area.bounds.width, area.bounds.height), (100.0, 60.0));
    assert_contains_anchor(&area, range);
}

#[test]
fn a_height_cap_scales_down_an_anchor_taller_than_the_crop() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("C8:C9").unwrap();
    let mut request = request(range, Margin { rows: 4, cols: 0 });
    request.scale = 1.0;
    request.max_height = Some(15);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.height, 15);
    assert_contains_anchor(&area, range);
}

#[test]
fn render_around_refuses_sheets_with_frozen_panes() {
    let mut sheet = Sheet::new("Data");
    sheet.freeze_pane = Some(FreezePane::new(1, 1, at(1, 1)));
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("B2").unwrap();
    let error = workbook
        .render_around(&request(range, Margin::default()))
        .unwrap_err();
    assert_eq!(error.code, "UNSUPPORTED");
    assert_eq!(
        error.message,
        "render_around does not support sheets with frozen panes"
    );
}

#[test]
fn a_pane_that_freezes_nothing_crops_like_an_unfrozen_sheet() {
    let range = CellRange::parse_a1("B2").unwrap();
    let plain = workbook_with_sheet(Sheet::new("Data"))
        .render_around(&request(range, Margin::default()))
        .unwrap();
    let mut sheet = Sheet::new("Data");
    sheet.freeze_pane = Some(FreezePane::new(0, 0, at(3, 3)));
    let unfrozen = workbook_with_sheet(sheet)
        .render_around(&request(range, Margin::default()))
        .unwrap();
    assert_eq!(unfrozen.png, plain.png);
    assert_eq!(unfrozen.range, plain.range);
}

#[test]
fn large_hidden_row_spans_do_not_require_per_row_crop_offsets() {
    let mut sheet = Sheet::new("Data");
    sheet.format.zero_height = true;
    for row in 1_000_000..1_000_005 {
        sheet.row_heights.insert(row, 15.0);
    }
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("A1:A1000005").unwrap();
    reset_geometry_counters();
    let area = workbook
        .render_around(&request(range, Margin::default()))
        .unwrap();
    assert_eq!(area.height, 150);
    assert_contains_anchor(&area, range);
    let (_, queries) = geometry_prefix_counters();
    assert!(queries < 1_000, "{queries} offset queries");
}

#[test]
fn hidden_rows_and_columns_remain_part_of_the_anchor_range() {
    let mut sheet = Sheet::new("Data");
    sheet.row_heights.insert(1, 0.0);
    sheet.col_widths.insert(1, 0.0);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("A1:B2").unwrap();
    let area = workbook
        .render_around(&request(range, Margin::default()))
        .unwrap();
    assert_eq!(area.range, range.to_a1());
    assert_contains_anchor(&area, range);
}

#[test]
fn invalid_scales_caps_and_sheet_ids_return_errors() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("A1").unwrap();
    let mut request = request(range, Margin::default());
    for scale in [0.0, -1.0, f32::NAN, f32::INFINITY, f32::NEG_INFINITY] {
        request.scale = scale;
        let error = workbook.render_around(&request).unwrap_err();
        assert_eq!(error.code, "INVALID_SCALE");
    }
    request.scale = 1.0;
    request.max_width = Some(0);
    let error = workbook.render_around(&request).unwrap_err();
    assert_eq!(error.code, "INVALID_ARGUMENT");
    request.max_width = None;
    request.max_height = Some(0);
    let error = workbook.render_around(&request).unwrap_err();
    assert_eq!(error.code, "INVALID_ARGUMENT");
    request.max_height = None;
    request.anchor.sheet = "sheet:1".into();
    let error = workbook.render_around(&request).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_SHEET");
    assert!(error.message.contains("sheet:1"));
}

#[test]
fn sheet_names_and_a1_ranges() {
    let workbook = workbook_with_sheet(Sheet::new("My Data"));
    let render = |sheet: &str, range: &str| {
        workbook.render_around(&RenderAround::new(Anchor {
            sheet: sheet.into(),
            range: range.into(),
        }))
    };
    let area = render("My Data", "$b$2:c$3").unwrap();
    assert_eq!(area.sheet, "sheet:0");
    assert_eq!(area.range, "B2:C3");
    assert_eq!(area, render("sheet:0", "B2:C3").unwrap());
    assert_eq!(render("My Data", "$B2").unwrap().range, "B2");
    for sheet in ["my data", "My Data ", "sheet:00", "sheet:+0"] {
        let error = render(sheet, "B2").unwrap_err();
        assert_eq!(error.code, "UNKNOWN_SHEET");
        assert_eq!(error.details.unwrap()["sheets"][0]["name"], "My Data");
    }
    for range in [
        "A0", "A01", "D1:C2", "A2:B1", "XFE1", "A1048577", "Data!A1", " A1", "A1:B2:C3",
    ] {
        assert_eq!(render("My Data", range).unwrap_err().code, "INVALID_RANGE");
    }
}

#[test]
fn a_hidden_anchor_without_margin_names_the_reason() {
    let mut sheet = Sheet::new("Data");
    sheet.row_heights.insert(4, 0.0);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("A5").unwrap();
    let error = workbook
        .render_around(&request(range, Margin::default()))
        .unwrap_err();
    assert_eq!(error.code, "PREVIEW_LIMIT");
    assert!(error.message.contains("hidden"));
    let margin = Margin { rows: 1, cols: 0 };
    assert!(workbook.render_around(&request(range, margin)).is_ok());
}

#[test]
fn inserting_a_sheet_keeps_existing_sheet_ids() {
    let mut sheet = Sheet::new("Data");
    sheet.row_heights.insert(0, 40.0);
    let mut workbook = workbook_with_sheet(sheet);
    let insert = Op::AddSheet {
        index: 0,
        name: "First".into(),
    };
    workbook
        .workbook_mut()
        .apply_ops(vec![insert], Default::default())
        .unwrap();
    let mut request = RenderAround::new(Anchor {
        sheet: "Data".into(),
        range: "A1".into(),
    });
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.sheet, "sheet:0");
    request.anchor.sheet = "First".into();
    let first = workbook.render_around(&request).unwrap();
    assert_eq!(first.sheet, "sheet:1");
    assert!(area.height > first.height);
    for (index, crop) in [(0, &first), (1, &area)] {
        let options = RenderOptions {
            range: Some(CellRange::parse_a1("A1").unwrap()),
            ..Default::default()
        };
        let cell = workbook
            .workbook()
            .render_sheet(SheetId(index), &options)
            .unwrap();
        assert_eq!(crop.png, cell.bytes);
    }
    for (id, crop) in [("sheet:0", &area), ("sheet:1", &first)] {
        request.anchor.sheet = id.into();
        assert_eq!(&workbook.render_around(&request).unwrap(), crop);
    }
}

#[test]
fn range_request_and_area_wire_form() {
    let mut input = json!({
        "anchor": { "sheet": "sheet:0", "range": "A1" },
        "maxWidth": 200,
    });
    let request: RenderAround = serde_json::from_value(input.clone()).unwrap();
    let mut expected = RenderAround::new(Anchor {
        sheet: "sheet:0".into(),
        range: "A1".into(),
    });
    expected.max_width = Some(200);
    assert_eq!(request, expected);
    input["extra"] = json!(true);
    assert!(serde_json::from_value::<RenderAround>(input).is_err());

    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let area = workbook.render_around(&request).unwrap();
    let output = serde_json::to_value(&area).unwrap();
    assert_eq!(output["version"], workbook.workbook().version().as_str());
    assert_eq!(output["range"], "A1");
    assert!(output["anchorBounds"].is_array());
    assert!(output.get("png").is_none());
}
