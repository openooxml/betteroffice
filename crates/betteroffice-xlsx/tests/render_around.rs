#![cfg(feature = "raster")]

use betteroffice_xlsx::{
    Anchor, CellRange, CellRef, Margin, RenderAround, RenderOptions, SheetId, Workbook,
};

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
            sheet: SheetId(0),
            range,
        },
        margin,
        scale: 1.5,
        max_width: None,
        max_height: None,
    }
}

#[test]
fn a_range_with_margin_is_the_render_of_the_widened_range() {
    let workbook = Workbook::open_for_read(SHOWCASE).unwrap();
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
    assert_eq!(area.range, widened);
    assert_eq!(area.page, Some(0));
    let expected = workbook
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                range: Some(widened),
                scale: 1.5,
                max_width: None,
                max_height: None,
                labels: None,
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
    let workbook = Workbook::open_for_read(SHOWCASE).unwrap();
    let range = CellRange {
        start: at(0, 0),
        end: at(1, 1),
    };
    let area = workbook
        .render_around(&request(range, Margin { rows: 3, cols: 3 }))
        .unwrap();
    assert_eq!(area.range.start, at(0, 0));
    assert_eq!(area.range.end, at(4, 4));
    assert_eq!(area.bounds.x, 0.0);
    assert_eq!(area.bounds.y, 0.0);
    let backwards = CellRange {
        start: at(3, 3),
        end: at(1, 1),
    };
    assert!(
        workbook
            .render_around(&request(backwards, Margin::default()))
            .is_err()
    );
}

#[test]
fn a_capped_render_reports_what_it_drew() {
    let workbook = Workbook::open_for_read(SHOWCASE).unwrap();
    let range = CellRange {
        start: at(0, 0),
        end: at(2, 1),
    };
    let mut request = request(range, Margin { rows: 3, cols: 8 });
    request.max_width = Some(150);
    let area = workbook.render_around(&request).unwrap();
    assert!(area.width <= 150);
    assert!(f64::from(area.bounds.width) * f64::from(request.scale) <= 150.0 + 1.0);
    assert!(area.range.end.col < 1 + 8);
    let expected = workbook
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
                labels: None,
            },
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
}
