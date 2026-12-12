#![cfg(feature = "fonts")]

use betteroffice_xlsx::{Sheet, Workbook, WorkbookModel};

#[test]
fn fonts_used_needs_no_raster_support() {
    let workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![Sheet::new("Empty")],
        ..Default::default()
    })
    .unwrap();
    assert!(
        workbook
            .fonts_used()
            .iter()
            .all(|need| !need.family.is_empty())
    );
}
