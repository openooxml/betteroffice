//! Regression: a sheet part made of many tiny disjoint `<mergeCell>` entries
//! must not make opening or saving quadratic.
//!
//! Two independent passes compared every merge against every other:
//!
//! - de-duplication on read (`normalize_merges`), which made 32,000 pairwise
//!   disjoint merges cost 3,154.9 ms of open in a release build;
//! - the overlap diagnostic on write (`validate_model_sheets`), which cost
//!   3,897.5 ms of *save* — found only after the first fix, by re-measuring.
//!
//! The fixture is a 274 KB workbook with 32,000 one-row merges. Both bounds are
//! generous on purpose: they only have to separate "a quadratic pass is back"
//! (seconds, and far worse in a debug build, which is what CI runs) from the
//! fixed cost (86.1 ms and 8.9 ms).

use std::time::{Duration, Instant};

use betteroffice_xlsx::Workbook;

const MERGE_BOMB: &[u8] = include_bytes!("fixtures/merge-quadratic.xlsx");

#[test]
fn many_disjoint_merges_open_and_save_quickly() {
    let started = Instant::now();
    let mut workbook = Workbook::open_for_read(MERGE_BOMB).expect("open workbook");
    let opened = started.elapsed();
    assert_eq!(workbook.sheet_ids().len(), 1);

    let started = Instant::now();
    let saved = workbook.save().expect("save workbook");
    let saved_ms = started.elapsed();
    assert!(!saved.is_empty(), "save produced no bytes");

    // Asserted as a round trip, not as two generous bounds: measured separately,
    // the pre-fix code (open 3.1 s, save 1.9 s) slips under any bound loose
    // enough for a debug build. The pair takes 5.0 s before the fix and 0.09 s
    // after, so one budget separates them without pinning a wall clock.
    let total = opened + saved_ms;
    assert!(
        total < Duration::from_secs(4),
        "opening ({opened:?}) and saving ({saved_ms:?}) a {} byte workbook took {total:?}; \
         a merge pass is quadratic again",
        MERGE_BOMB.len()
    );
}
