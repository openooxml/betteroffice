#![cfg(feature = "raster")]

use betteroffice_agents::xlsx::{Anchor, Margin, ProposeCellsRequest, RenderAround};
use betteroffice_agents::{ChangeView, RenderChange, XlsxAgentWorkbook, attach_xlsx};
use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, FreezePane, RenderOptions, Sheet, SheetId, Workbook,
    WorkbookModel,
};
use serde_json::json;
use xlsx_model::styles::{Alignment, Xf};

fn book(sheet: Sheet) -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    for (at, input) in [("A1", "3"), ("B1", "=A1*2"), ("A3", "7")] {
        let cell = CellRef::parse_a1(at).unwrap();
        book.workbook_mut()
            .edit_cell(SheetId(0), cell, input, Default::default())
            .unwrap();
    }
    book
}

fn propose(book: &mut XlsxAgentWorkbook) -> String {
    let request = json!({ "author": "Agent", "edits": [
        { "sheet": "Data", "cell": "A1", "input": "500" }
    ] });
    let request: ProposeCellsRequest = serde_json::from_value(request).unwrap();
    book.propose_cells(request).unwrap().id
}

fn change(proposal: &str, range: &str) -> RenderChange<RenderAround> {
    let anchor = Anchor {
        sheet: "Data".into(),
        range: range.into(),
    };
    RenderChange {
        proposal: proposal.into(),
        around: RenderAround::new(anchor),
        view: ChangeView::SideBySide,
    }
}

#[test]
fn a_changed_cell_and_what_it_recalculates_are_outlined() {
    let mut book = book(Sheet::new("Data"));
    let id = propose(&mut book);
    let mut request = change(&id, "A1");
    request.around.margin = Margin { rows: 2, cols: 1 };
    let file = book.export(None).unwrap();
    let shown = book.render_change(&request).unwrap();
    assert_eq!(book.export(None).unwrap(), file);
    let before = shown.before.unwrap().area;
    let after = shown.after.unwrap().area;
    assert_eq!(
        (before.range.as_str(), &before.bounds),
        ("A1:B3", &after.bounds)
    );

    let options = RenderOptions {
        range: Some(CellRange::parse_a1("A1:B3").unwrap()),
        ..Default::default()
    };
    let sheet = |book: &XlsxAgentWorkbook| {
        let rendered = book.workbook().render_sheet(SheetId(0), &options);
        rendered.unwrap().bytes
    };
    assert_eq!(before.png, sheet(&book));
    book.accept(&id).unwrap();
    assert_eq!(after.png, sheet(&book));

    let edge = before.anchor_bounds[0].x + before.anchor_bounds[0].width;
    let row_end = before.anchor_bounds[0].y + before.anchor_bounds[0].height;
    assert!(shown.changed.iter().any(|place| place.x < edge));
    assert!(
        shown
            .changed
            .iter()
            .any(|place| place.x + place.width > edge)
    );
    // Tiles of 8 pixels can reach into the next row, never to the third one.
    assert!(
        shown
            .changed
            .iter()
            .all(|place| place.y + place.height < row_end + 8.0)
    );
}

#[test]
fn the_margin_fits_the_caps_at_a_lower_scale() {
    let mut book = book(Sheet::new("Data"));
    let id = propose(&mut book);
    let mut request = change(&id, "A1");
    request.around.margin = Margin { rows: 10, cols: 5 };
    request.around.max_width = Some(100);
    request.around.max_height = Some(90);
    let after = book.render_change(&request).unwrap().after.unwrap().area;
    assert_eq!(after.range, "A1:F11");
    assert!(after.scale < 1.0 && after.width <= 100 && after.height <= 90);
}

/// `A1` wraps its text, so its row is as tall as the text needs.
fn wrapping(text: &str) -> XlsxAgentWorkbook {
    let mut sheet = Sheet::new("Data");
    sheet.format.hide_gridlines = true;
    let cell = Cell {
        value: CellValue::Text { value: text.into() },
        style: Some(1),
        ..Default::default()
    };
    sheet.set_cell(CellRef::new(0, 0), cell);
    let mut model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let wrap = Alignment {
        wrap_text: true,
        ..Default::default()
    };
    let wrap = Xf {
        alignment: Some(wrap),
        ..Default::default()
    };
    model.styles.cell_xfs = vec![Xf::default(), wrap];
    attach_xlsx(Workbook::from_model(model).unwrap())
}

fn propose_text(book: &mut XlsxAgentWorkbook, text: &str) -> String {
    let request = json!({ "author": "Agent", "edits": [
        { "sheet": "Data", "cell": "A1", "input": text }
    ] });
    let request: ProposeCellsRequest = serde_json::from_value(request).unwrap();
    book.propose_cells(request).unwrap().id
}

#[test]
fn a_row_that_grows_is_shown_as_tall_as_it_gets() {
    let mut book = wrapping("a");
    let id = propose_text(&mut book, "a\nb\nc\nd");
    let shown = book.render_change(&change(&id, "A2")).unwrap();
    let (before, after) = (shown.before.unwrap().area, shown.after.unwrap().area);
    assert!(after.bounds.y > before.bounds.y);
    let mut request = change(&id, "A1");
    request.around.max_height = Some(30);
    let shown = book.render_change(&request).unwrap();
    let (small, tall) = (shown.before.unwrap().area, shown.after.unwrap().area);
    assert_eq!(small.scale, tall.scale);
    assert!(tall.scale < 1.0 && tall.height <= 30 && small.height < tall.height);

    book.accept(&id).unwrap();
    let around = change(&id, "A2").around;
    assert_eq!(book.render_around(&around).unwrap().bounds, after.bounds);
}

#[test]
fn a_row_that_shrinks_is_a_change() {
    let mut book = wrapping("a\nb\nc\nd");
    let id = propose_text(&mut book, "a");
    let shown = book.render_change(&change(&id, "B1")).unwrap();
    let after = shown.after.unwrap().area.bounds;
    assert!(shown.before.unwrap().area.bounds.height > after.height);
    let [place] = &shown.changed[..] else {
        panic!("one changed place, not {:?}", shown.changed)
    };
    assert_eq!(place.y + place.height, after.y + after.height);
}

#[test]
fn refusals_match_render_around() {
    let mut sheet = Sheet::new("Data");
    sheet.freeze_pane = Some(FreezePane::new(1, 0, CellRef::new(1, 0)));
    let mut frozen = book(sheet);
    let id = propose(&mut frozen);
    let error = frozen.render_change(&change(&id, "A1")).unwrap_err();
    assert_eq!(error.code, "UNSUPPORTED");

    let mut book = book(Sheet::new("Data"));
    let id = propose(&mut book);
    let mut request = change(&id, "A1:XFD1048576");
    let error = book.render_change(&request).unwrap_err();
    assert_eq!(error.code, "PREVIEW_LIMIT");
    request.around.anchor.range = "A1".into();
    request.around.scale = f32::NAN;
    let error = book.render_change(&request).unwrap_err();
    assert_eq!(error.code, "INVALID_SCALE");
    request.around.scale = 1.0;
    request.around.anchor.sheet = "None".into();
    let error = book.render_change(&request).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_SHEET");
}
