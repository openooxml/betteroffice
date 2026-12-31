use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;

use docx_edit::{
    EditCtx, EditingDoc, FormatPolicy, InlineFormatDelta, Patch, Position, StoryRange,
    seed_from_docx,
};
use docx_parse::xml::{ParseBudget, ParseLimits, parse_xml};

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

struct CountingAllocator;

#[global_allocator]
static ALLOCATOR: CountingAllocator = CountingAllocator;

thread_local! {
    static LIVE: Cell<isize> = const { Cell::new(0) };
    static PEAK: Cell<isize> = const { Cell::new(0) };
}

fn live(delta: isize) {
    let _ = LIVE.try_with(|live| {
        live.set(live.get() + delta);
        let _ = PEAK.try_with(|peak| peak.set(peak.get().max(live.get())));
    });
}

unsafe impl GlobalAlloc for CountingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        let ptr = unsafe { System.alloc(layout) };
        if !ptr.is_null() {
            live(layout.size() as isize);
        }
        ptr
    }

    unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
        let ptr = unsafe { System.alloc_zeroed(layout) };
        if !ptr.is_null() {
            live(layout.size() as isize);
        }
        ptr
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, size: usize) -> *mut u8 {
        let ptr = unsafe { System.realloc(ptr, layout, size) };
        if !ptr.is_null() {
            live(size as isize - layout.size() as isize);
        }
        ptr
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        live(-(layout.size() as isize));
        unsafe { System.dealloc(ptr, layout) }
    }
}

fn open(runs: &str) -> EditingDoc {
    let source = fixture::Package::new(&fixture::para("1A000001", runs)).bytes();
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    doc.prime_save_seed_states(4096, 16 * 1024 * 1024);
    doc
}

fn context() -> EditCtx {
    EditCtx::local("Editor", "2026-01-01T00:00:00Z")
}

fn insert(doc: &EditingDoc, at: u32, text: &str) {
    doc.insert_text(
        &context(),
        Position::new("body", at),
        text,
        FormatPolicy::Inherit,
    )
    .unwrap();
}

fn document_xml(bytes: &[u8]) -> (String, Vec<u8>) {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap()
}

fn property_padding() -> String {
    " ".repeat(64 * 1024)
}

fn assert_save_peak(doc: &EditingDoc) {
    LIVE.set(0);
    PEAK.set(0);
    let saved = doc.save_docx().unwrap();
    let peak = PEAK.get();
    assert!(
        saved
            .report
            .changed_parts
            .iter()
            .any(|part| part == "word/document.xml")
    );
    assert!(peak < 20 * 1024 * 1024, "peak bytes per save: {peak}");
    let (_, xml) = document_xml(&saved.bytes);
    assert!(str::from_utf8(&xml).unwrap().contains(&property_padding()));
}

fn padded_properties() -> EditingDoc {
    let padding = property_padding();
    let retained = "a".repeat(2048);
    open(&format!(
        "<w:r><w:rPr>{padding}</w:rPr><w:t>{retained}</w:t></w:r>"
    ))
}

#[test]
fn inserting_into_a_run_with_padded_properties() {
    let doc = padded_properties();
    insert(&doc, 2048, &"b".repeat(2048));
    assert_save_peak(&doc);
}

#[test]
fn bolding_a_run_with_padded_properties() {
    let doc = padded_properties();
    doc.format_range(
        &context(),
        StoryRange::new("body", 0, 2048),
        &InlineFormatDelta {
            bold: Patch::Set(true),
            ..InlineFormatDelta::default()
        },
    )
    .unwrap();
    assert_save_peak(&doc);
}

fn saved_text(doc: &EditingDoc) -> String {
    let saved = doc.save_docx().unwrap();
    let (path, xml) = document_xml(&saved.bytes);
    let limits = ParseLimits::default();
    let document = parse_xml(&xml, &path, &mut ParseBudget::new(&limits)).unwrap();
    let paragraph = document.root().unwrap().find_deep("w", "p").unwrap();
    let mut text = String::new();
    for run in paragraph.children_named("w", "r") {
        for child in run.child_elements() {
            match child.name.as_str() {
                "w:t" => text.push_str(&child.text_content()),
                "w:softHyphen" => text.push('\u{ad}'),
                _ => {}
            }
        }
    }
    text
}

#[test]
fn saved_text_matches_edits_across_padded_runs() {
    for count in [2, 4] {
        let text = &"abcdefghijkl"[..3 * count];
        for size in [0, 1024] {
            let padding = " ".repeat(size);
            let mut runs = String::new();
            for at in (0..text.len()).step_by(3) {
                let part = &text[at..at + 3];
                let style = ["<w:b/>", "<w:i/>"][at % 2];
                runs.push_str(&format!(
                    "<w:r><w:rPr>{style}{padding}</w:rPr><w:t{padding}>{part}</w:t></w:r>"
                ));
            }
            for at in [0, 2, 3, text.len()] {
                let doc = open(&runs);
                let mut expected = text.to_owned();
                let value = " &λ\u{ad}z ";
                insert(&doc, at as u32, value);
                expected.insert_str(at, value);
                assert_eq!(
                    saved_text(&doc),
                    expected,
                    "{count} runs, pad {size}, +{at}"
                );

                if at < text.len() {
                    let end = (at + 2).min(text.len());
                    let doc = open(&runs);
                    doc.delete_range(&context(), StoryRange::new("body", at as u32, end as u32))
                        .unwrap();
                    let mut expected = text.to_owned();
                    expected.replace_range(at..end, "");
                    assert_eq!(
                        saved_text(&doc),
                        expected,
                        "{count} runs, pad {size}, -{at}"
                    );
                }
            }
        }
    }
}
