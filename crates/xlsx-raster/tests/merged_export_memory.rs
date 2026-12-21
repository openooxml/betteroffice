use std::alloc::{GlobalAlloc, Layout, System};
use std::sync::Mutex;
use std::sync::atomic::{AtomicUsize, Ordering::SeqCst};

use xlsx_model::{
    Alignment, Cell, CellRange, CellValue, HAlign, Sheet, SheetId, VAlign, Workbook, Xf,
};
use xlsx_raster::{ImageMap, render_png_with_images};
use xlsx_render::{DisplayList, DrawCmd, build_display_list, viewport_for_range};

fn display_list(merge: &str, range: &str, alignment: Alignment) -> DisplayList {
    let mut workbook = Workbook::default();
    workbook.styles.cell_xfs.push(Xf {
        alignment: Some(alignment),
        ..Xf::default()
    });
    let mut sheet = Sheet::new("Sheet1");
    let merge = CellRange::parse_a1(merge).unwrap();
    sheet.set_cell(
        merge.start,
        Cell {
            value: CellValue::Text {
                value: "Merged text".into(),
            },
            style: Some(0),
            ..Cell::default()
        },
    );
    sheet.merges.push(merge);
    let range = CellRange::parse_a1(range).unwrap();
    let viewport = viewport_for_range(&sheet, &workbook.styles, range);
    workbook.sheets.push(sheet);
    build_display_list(&workbook, SheetId(0), &viewport).unwrap()
}

fn cases(mut visit: impl FnMut(&str, DisplayList)) {
    for merge in ["A1", "A1:D1", "A1:XFD4", "A1:D1048576", "A1:XFD1048576"] {
        for range in [
            "A1", "A2", "B1", "B2", "A1:B3", "A2:B4", "B1:C3", "B2:C4", "A1:D7", "A2:D8", "B1:E7",
            "B2:E8",
        ] {
            for h in [HAlign::Left, HAlign::Center, HAlign::Right] {
                for v in [VAlign::Top, VAlign::Center, VAlign::Bottom] {
                    for wrap_text in [false, true] {
                        for rotation in [0, 45, 255] {
                            let alignment = Alignment {
                                h: Some(h),
                                v: Some(v),
                                wrap_text,
                                text_rotation: Some(rotation),
                                ..Alignment::default()
                            };
                            let name = format!(
                                "{merge}-{range}-{h:?}-{v:?}-wrap{wrap_text}-rot{rotation}"
                            );
                            visit(&name, display_list(merge, range, alignment));
                        }
                    }
                }
            }
        }
    }
}

struct Counting;

#[global_allocator]
static ALLOCATOR: Counting = Counting;
static LIVE: AtomicUsize = AtomicUsize::new(0);
static PEAK: AtomicUsize = AtomicUsize::new(0);
static SERIAL: Mutex<()> = Mutex::new(());

unsafe impl GlobalAlloc for Counting {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        if layout.size() > 256 * 1024 * 1024 {
            return std::ptr::null_mut();
        }
        let ptr = unsafe { System.alloc(layout) };
        if !ptr.is_null() {
            let live = LIVE.fetch_add(layout.size(), SeqCst) + layout.size();
            PEAK.fetch_max(live, SeqCst);
        }
        ptr
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        unsafe { System.dealloc(ptr, layout) };
        LIVE.fetch_sub(layout.size(), SeqCst);
    }
}

fn check_render(name: &str, list: DisplayList) {
    let bytes = list.width.ceil() as usize * list.height.ceil() as usize * 4;
    let baseline = LIVE.load(SeqCst);
    PEAK.store(baseline, SeqCst);
    let png =
        render_png_with_images(&list, &ImageMap::new()).unwrap_or_else(|e| panic!("{name} {e}"));
    let peak = PEAK.load(SeqCst) - baseline;
    assert!(!png.is_empty(), "{name}");
    assert!(
        peak <= 4 * 1024 * 1024 + 6 * bytes,
        "{name} peaked at {peak}"
    );
}

fn scrolled_columns(wrap_text: bool) {
    let _guard = SERIAL.lock().unwrap();
    let alignment = Alignment {
        v: Some(VAlign::Top),
        wrap_text,
        ..Alignment::default()
    };
    let list = display_list("A1:D1048576", "A100:D120", alignment);
    assert!(
        list.commands.iter().any(|cmd| {
            matches!(cmd, DrawCmd::Text { wrap, .. } if wrap.is_some() == wrap_text)
        })
    );
    check_render("A100:D120", list);
}

#[test]
fn plain_text_above_exported_rows() {
    scrolled_columns(false);
}

#[test]
fn wrapped_text_above_exported_rows() {
    scrolled_columns(true);
}

#[test]
fn merged_text_memory_scales_with_the_image() {
    let _guard = SERIAL.lock().unwrap();
    cases(check_render);
}
