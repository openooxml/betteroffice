use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;
use std::mem::size_of;

use docx_parse::{Paragraph, S9ParseOptions, parse_docx_s9_wire};

#[global_allocator]
static ALLOCATOR: CountingAllocator = CountingAllocator;

struct CountingAllocator;

thread_local! {
    static PARAGRAPH_ALLOCATIONS: Cell<Option<usize>> = const { Cell::new(None) };
}

unsafe impl GlobalAlloc for CountingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        if layout.size() == size_of::<Paragraph>() {
            let _ = PARAGRAPH_ALLOCATIONS.try_with(|counter| {
                if let Some(count) = counter.get() {
                    counter.set(Some(count + 1));
                }
            });
        }
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, pointer: *mut u8, layout: Layout) {
        unsafe { System.dealloc(pointer, layout) }
    }
}

#[test]
fn story_paragraphs_are_allocated_once() {
    const PARAGRAPH_COUNT: usize = 2_000;
    let body = "<w:p><w:r><w:t>Text</w:t></w:r></w:p>".repeat(PARAGRAPH_COUNT);
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:sectPr/></w:body></w:document>"#
    );
    let source = ooxml_opc::rezip_parts(&[
        (
            "[Content_Types].xml".to_owned(),
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#
                .to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#
                .to_vec(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
    ])
    .unwrap();

    PARAGRAPH_ALLOCATIONS.set(Some(0));
    let parsed = parse_docx_s9_wire(&source, S9ParseOptions::default());
    let allocations = PARAGRAPH_ALLOCATIONS.take().unwrap();

    assert_eq!(
        parsed.unwrap().document.package.document.content.len(),
        PARAGRAPH_COUNT
    );
    assert!(
        allocations < PARAGRAPH_COUNT / 2,
        "each story paragraph must be allocated once, found {allocations} allocations the size of Paragraph"
    );
}
