#![cfg(feature = "raster")]

use betteroffice_agents::xlsx::{Anchor, RenderLabeled};
use betteroffice_agents::{LabelStyle, XlsxAgentWorkbook, attach_xlsx};
use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, FreezePane, RenderOptions, Sheet, SheetId, Workbook,
    WorkbookModel,
};

fn book(sheet: Sheet) -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    for (at, input) in [("A1", "Name"), ("B2", "7"), ("D4", "Merged")] {
        let cell = CellRef::parse_a1(at).unwrap();
        book.workbook_mut()
            .edit_cell(SheetId(0), cell, input, Default::default())
            .unwrap();
    }
    book
}

fn sheet() -> Sheet {
    let mut sheet = Sheet::new("Data");
    sheet.merges = vec![CellRange::parse_a1("D4:E5").unwrap()];
    sheet
}

fn anchor(sheet: &str, range: &str) -> Anchor {
    Anchor {
        sheet: sheet.into(),
        range: range.into(),
    }
}

#[test]
fn cells_with_content_are_labeled_and_hit() {
    let book = book(sheet());
    let request = RenderLabeled::new(anchor("Data", "A1:F6"));
    let image = book.render_labeled(&request).unwrap();
    let names: Vec<_> = image
        .regions
        .iter()
        .map(|region| (region.label.as_str(), region.anchor.clone()))
        .collect();
    let expected = [
        ("A1", anchor("sheet:0", "A1")),
        ("B2", anchor("sheet:0", "B2")),
        ("D4", anchor("sheet:0", "D4:E5")),
    ];
    assert_eq!(names, expected);
    for region in &image.regions {
        let bounds = region.bounds;
        let (right, bottom) = (bounds.x + bounds.width, bounds.y + bounds.height);
        for (x, y) in [(bounds.x, bounds.y), (right - 0.5, bottom - 0.5)] {
            let hit = book.hit_test("Data", x, y).unwrap();
            assert_eq!(hit.as_ref(), Some(&region.anchor));
        }
        let next = book.hit_test("Data", right, bounds.y).unwrap();
        assert_ne!(next.as_ref(), Some(&region.anchor));
    }
    let end = book.hit_test("Data", 1.0, 20_971_519.0).unwrap();
    assert_eq!(end, Some(anchor("sheet:0", "A1048576")));
    let empty = book.hit_test("sheet:0", 10.0, 50.0).unwrap();
    assert_eq!(empty, Some(anchor("sheet:0", "A3")));
    for (x, y) in [(-1.0, 5.0), (5.0, 1e20), (f64::NAN, 5.0)] {
        assert_eq!(book.hit_test("Data", x, y).unwrap(), None);
    }
}

#[test]
fn a_merged_range_that_starts_outside_keeps_its_label() {
    let book = book(sheet());
    let image = book
        .render_labeled(&RenderLabeled::new(anchor("Data", "E5:F6")))
        .unwrap();
    let [region] = &image.regions[..] else {
        panic!("one region, not {:?}", image.regions)
    };
    assert_eq!(region.label, "D4");
    assert_eq!(region.anchor.range, "D4:E5");
    assert_eq!(
        (region.bounds.x, region.bounds.y),
        (image.area.bounds.x, image.area.bounds.y)
    );
    assert!(region.bounds.width < image.area.bounds.width);
}

#[test]
fn only_a_style_changes_the_image() {
    let book = book(sheet());
    let options = RenderOptions {
        range: Some(CellRange::parse_a1("A1:F6").unwrap()),
        ..Default::default()
    };
    let plain = book.workbook().render_sheet(SheetId(0), &options).unwrap();
    let mut request = RenderLabeled::new(anchor("Data", "A1:F6"));
    let drawn = book.render_labeled(&request).unwrap();
    request.style = LabelStyle::None;
    let image = book.render_labeled(&request).unwrap();
    assert_eq!(image.area.png, plain.bytes);
    assert_eq!(image.regions, drawn.regions);
    assert_ne!(drawn.area.png, plain.bytes);
}

#[test]
fn limits_and_wrong_requests_are_refused() {
    let mut frozen = sheet();
    frozen.freeze_pane = Some(FreezePane::new(1, 0, CellRef::new(1, 0)));
    let error = book(frozen)
        .render_labeled(&RenderLabeled::new(anchor("Data", "A1")))
        .unwrap_err();
    assert_eq!(error.code, "UNSUPPORTED");

    let mut hidden = sheet();
    hidden.row_heights.insert(4, 0.0);
    let error = book(hidden)
        .render_labeled(&RenderLabeled::new(anchor("Data", "A5")))
        .unwrap_err();
    assert_eq!(error.code, "PREVIEW_LIMIT");

    let book = book(sheet());
    let mut request = RenderLabeled::new(anchor("Data", "A1:XFD1048576"));
    assert_eq!(
        book.render_labeled(&request).unwrap_err().code,
        "PREVIEW_LIMIT"
    );
    request.anchor = anchor("None", "A1");
    assert_eq!(
        book.render_labeled(&request).unwrap_err().code,
        "UNKNOWN_SHEET"
    );
    assert_eq!(
        book.hit_test("None", 0.0, 0.0).unwrap_err().code,
        "UNKNOWN_SHEET"
    );
    request = RenderLabeled::new(anchor("Data", "A1"));
    request.scale = 0.0;
    assert_eq!(
        book.render_labeled(&request).unwrap_err().code,
        "INVALID_SCALE"
    );
}

#[test]
fn cells_under_a_merge_have_no_label() {
    let mut sheet = Sheet::new("Data");
    for at in ["A2", "C2", "D3", "A4", "C4", "D9"] {
        let one = Cell {
            value: CellValue::Number { value: 1.0 },
            ..Default::default()
        };
        sheet.set_cell(CellRef::parse_a1(at).unwrap(), one);
    }
    sheet.merges = ["C2:D3", "A4:B9", "A1:A3", "D4:D1048576"]
        .map(|cells| CellRange::parse_a1(cells).unwrap())
        .into();
    let labeled = book(sheet)
        .render_labeled(&RenderLabeled::new(anchor("Data", "A1:D9")))
        .unwrap();
    let labels: Vec<_> = labeled.regions.iter().map(|region| &region.label).collect();
    assert_eq!(labels, ["A1", "B2", "C2", "A4", "C4", "D4"]);
}
