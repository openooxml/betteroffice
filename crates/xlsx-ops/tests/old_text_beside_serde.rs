//! The stored cell format beside serde. Goes when serde goes.
use xlsx_model::old_text::{from_text, to_text};
use xlsx_model::{CellFormat, Protection};
use xlsx_ops::PreservedCellFormat;

#[test]
fn a_stored_cell_format_is_what_serde_writes() {
    let plain = CellFormat::default();
    let full = CellFormat {
        protection: Some(Protection {
            locked: false,
            hidden: true,
        }),
        xf_id: Some(3),
        quote_prefix: true,
        pivot_button: true,
        ..plain.clone()
    };
    for format in [plain, full] {
        for source_xf in [None, Some(0), Some(9)] {
            for derived_from in [None, Some(4)] {
                let stored = PreservedCellFormat {
                    format: format.clone(),
                    source_xf,
                    derived_from,
                };
                let text = serde_json::to_string(&stored).unwrap();
                assert_eq!(to_text(&stored), text);
                assert_eq!(from_text::<PreservedCellFormat>(&text).unwrap(), stored);
            }
        }
    }
}
