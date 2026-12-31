mod common;

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;
use std::collections::BTreeSet;

use betteroffice_docx::{
    ChangeKind, CompareDiagnosticCode, CompareOptions, CompareResult, Granularity,
    UnsupportedPolicy, compare_docx,
};
use common::{Parts, parts_of, sample_docx, with_document_xml, with_part};
use ooxml_fidelity::{element_census, losses};

const AUTHOR: &str = "Reviewer";
const DATE: &str = "2024-05-06T07:08:09+02:00";
const UTC: &str = "2024-05-06T05:08:09Z";
const LARGE_AUTHOR_BYTES: usize = 4 * 1024 * 1024;

struct CompareTestAllocator;

thread_local! {
    static COUNT_LARGE_ALLOCATIONS: Cell<Option<usize>> = const { Cell::new(None) };
}

fn count_large_allocation(size: usize) {
    if size >= LARGE_AUTHOR_BYTES {
        let _ = COUNT_LARGE_ALLOCATIONS.try_with(|count| {
            if let Some(value) = count.get() {
                count.set(Some(value + 1));
            }
        });
    }
}

unsafe impl GlobalAlloc for CompareTestAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        count_large_allocation(layout.size());
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        unsafe { System.dealloc(ptr, layout) }
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        count_large_allocation(new_size);
        unsafe { System.realloc(ptr, layout, new_size) }
    }
}

#[global_allocator]
static TEST_ALLOCATOR: CompareTestAllocator = CompareTestAllocator;

fn options() -> CompareOptions {
    CompareOptions::new(AUTHOR, DATE)
}

fn replace_text(package: &[u8], from: &str, to: &str) -> Vec<u8> {
    with_document_xml(package, |xml| {
        assert!(xml.contains(from), "{from}");
        xml.replacen(from, to, 1)
    })
}

fn compared(result: CompareResult) -> (Vec<u8>, Vec<betteroffice_docx::ComparedChange>) {
    match result {
        CompareResult::Compared { docx, changes, .. } => (docx, changes),
        CompareResult::Refused { diagnostics } => panic!("refused: {diagnostics:?}"),
    }
}

fn part(parts: &Parts, name: &str) -> String {
    let (_, bytes) = parts.iter().find(|(path, _)| path == name).unwrap();
    String::from_utf8(bytes.clone()).unwrap()
}

fn ids(xml: &str, element: &str) -> Vec<String> {
    let open = format!("<{element} ");
    xml.match_indices(&open)
        .map(|(start, _)| {
            let tag = &xml[start..start + xml[start..].find('>').unwrap()];
            let id = tag.find("w:id=\"").unwrap() + "w:id=\"".len();
            tag[id..id + tag[id..].find('"').unwrap()].to_owned()
        })
        .collect()
}

#[test]
fn a_comparison_writes_insertions_and_deletions_by_the_author_at_the_date() {
    let original = sample_docx();
    let revised = replace_text(
        &replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>"),
        "<w:t>section</w:t>",
        "<w:t>new section</w:t>",
    );
    let (docx, changes) = compared(compare_docx(&original, &revised, &options()).unwrap());
    assert_eq!(
        changes.iter().map(|change| change.kind).collect::<Vec<_>>(),
        vec![ChangeKind::Replacement, ChangeKind::Insertion]
    );
    let xml = part(&parts_of(&docx), "word/document.xml");
    let deleted = format!(r#"w:author="{AUTHOR}" w:date="{UTC}""#);
    assert!(xml.contains("<w:delText>Second</w:delText>"), "{xml}");
    assert!(xml.contains(">Third</w:t>"), "{xml}");
    assert!(xml.contains(">new </w:t>"), "{xml}");
    assert_eq!(ids(&xml, "w:del").len(), 1, "{xml}");
    assert_eq!(ids(&xml, "w:ins").len(), 2, "{xml}");
    assert!(xml.matches(&deleted).count() >= 3, "{xml}");
}

#[test]
fn compare_trims_the_revision_author() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let padded = CompareOptions::new(" Reviewer ", DATE);
    let (docx, changes) = compared(compare_docx(&original, &revised, &padded).unwrap());

    assert_eq!(changes.len(), 1);
    let xml = part(&parts_of(&docx), "word/document.xml");
    assert_eq!(xml.matches(r#"w:author="Reviewer""#).count(), 2);
}

#[test]
fn compare_accepts_long_fractional_seconds() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let date = CompareOptions::new(AUTHOR, "2024-01-31T09:30:00.1234567890+02:00");
    let (docx, changes) = compared(compare_docx(&original, &revised, &date).unwrap());

    assert_eq!(changes.len(), 1);
    let xml = part(&parts_of(&docx), "word/document.xml");
    assert_eq!(
        xml.matches(r#"w:date="2024-01-31T07:30:00.123456789Z""#)
            .count(),
        2
    );
}

#[test]
fn revision_ids_are_unique_and_above_the_source_annotation_ids() {
    let original = sample_docx();
    let revised = replace_text(
        &replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>"),
        "<w:t>section</w:t>",
        "<w:t>part</w:t>",
    );
    let (docx, _) = compared(compare_docx(&original, &revised, &options()).unwrap());
    let xml = part(&parts_of(&docx), "word/document.xml");
    for element in ["w:ins", "w:del"] {
        let found = ids(&xml, element);
        let unique: BTreeSet<_> = found.iter().collect();
        assert_eq!(unique.len(), found.len(), "{element} ids repeat: {found:?}");
        assert!(
            found.iter().all(|id| id.parse::<u32>().unwrap() > 1),
            "{found:?}"
        );
    }
    let all: Vec<String> = ["w:ins", "w:del"]
        .iter()
        .flat_map(|element| ids(&xml, element))
        .collect();
    assert_eq!(
        all.iter().collect::<BTreeSet<_>>().len(),
        all.len(),
        "{all:?}"
    );
}

#[test]
fn a_comparison_keeps_every_other_part_and_paragraph_byte_identical() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let (docx, _) = compared(compare_docx(&original, &revised, &options()).unwrap());
    let before = parts_of(&original);
    let after = parts_of(&docx);
    assert_eq!(
        before.iter().map(|(name, _)| name).collect::<Vec<_>>(),
        after.iter().map(|(name, _)| name).collect::<Vec<_>>()
    );
    for ((name, source), (_, saved)) in before.iter().zip(&after) {
        if name != "word/document.xml" {
            assert_eq!(source, saved, "{name}");
        }
    }
    let source = part(&before, "word/document.xml");
    let saved = part(&after, "word/document.xml");
    let edited = r#"<w:p w14:paraId="33333333">"#;
    let prefix = &source[..source.find(edited).unwrap()];
    assert!(saved.starts_with(prefix), "{saved}");
    let tail = &source[source.find("<w:sectPr>").unwrap()..];
    assert!(saved.ends_with(tail), "{saved}");
}

#[test]
fn a_comparison_loses_no_elements() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let (docx, _) = compared(compare_docx(&original, &revised, &options()).unwrap());
    let before = parts_of(&original);
    let after = parts_of(&docx);
    assert_eq!(
        losses(
            &element_census(&before).unwrap(),
            &element_census(&after).unwrap()
        ),
        vec![]
    );
}

#[test]
fn identical_inputs_return_the_original_bytes() {
    let original = sample_docx();
    let result = compare_docx(&original, &original, &options()).unwrap();
    let CompareResult::Compared {
        docx,
        changes,
        diagnostics,
    } = result
    else {
        panic!("refused: {result:?}");
    };
    assert_eq!(docx, original);
    assert!(changes.is_empty());
    assert!(diagnostics.is_empty(), "{diagnostics:?}");
}

#[test]
fn character_granularity_reports_grapheme_changes() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Secand</w:t>");
    let mut options = options();
    options.granularity = Granularity::Char;
    let (_, changes) = compared(compare_docx(&original, &revised, &options).unwrap());
    assert_eq!(changes.len(), 1);
    assert_eq!(changes[0].original.text, "o");
    assert_eq!(changes[0].revised.text, "a");
}

fn refusal(result: CompareResult) -> Vec<CompareDiagnosticCode> {
    match result {
        CompareResult::Refused { diagnostics } => diagnostics
            .iter()
            .map(|diagnostic| diagnostic.code)
            .collect(),
        CompareResult::Compared { .. } => panic!("the comparison was not refused"),
    }
}

#[test]
fn unusable_options_are_refused_as_data() {
    let original = sample_docx();
    let blank = CompareOptions::new(" ", DATE);
    assert_eq!(
        refusal(compare_docx(&original, &original, &blank).unwrap()),
        vec![CompareDiagnosticCode::InvalidOptions]
    );
    let mut loose = options();
    loose.limits.max_changes += 1;
    assert_eq!(
        refusal(compare_docx(&original, &original, &loose).unwrap()),
        vec![CompareDiagnosticCode::InvalidOptions]
    );
}

fn with_block_before_the_section(package: &[u8], block: &str) -> Vec<u8> {
    with_document_xml(package, |xml| {
        xml.replacen("<w:sectPr>", &format!("{block}<w:sectPr>"), 1)
    })
}

#[test]
fn a_structural_difference_is_refused_without_a_document() {
    let original = sample_docx();
    let table = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>";
    let revised = with_block_before_the_section(&original, table);
    assert_eq!(
        refusal(compare_docx(&original, &revised, &options()).unwrap()),
        vec![CompareDiagnosticCode::TableChange]
    );
}

#[test]
fn an_added_paragraph_is_tracked_whole() {
    let original = sample_docx();
    let added = "<w:p><w:r><w:t>Added paragraph</w:t></w:r></w:p>";
    let revised = with_block_before_the_section(&original, added);
    let result = compare_docx(&original, &revised, &options()).unwrap();
    let CompareResult::Compared {
        docx,
        changes,
        diagnostics,
    } = result
    else {
        panic!("refused: {result:?}");
    };
    assert_eq!(changes.len(), 1);
    assert_eq!(changes[0].kind, ChangeKind::Insertion);
    assert_eq!(changes[0].original.text, "");
    assert_eq!(changes[0].revised.text, "Added paragraph");
    assert_eq!(diagnostics.len(), 1);
    assert_eq!(
        diagnostics[0].code,
        CompareDiagnosticCode::ParagraphInsertion
    );
    let parts = parts_of(&docx);
    let xml = part(&parts, "word/document.xml");
    assert_eq!(xml.matches("<w:ins ").count(), 2, "{xml}");
}

fn with_comment(package: &[u8], anchor_part: &str, text: &str) -> Vec<u8> {
    let mut parts = parts_of(package);
    parts.push((
        "word/comments.xml".to_owned(),
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:comment w:id="7" w:author="Ann" w:date="2024-01-01T00:00:00Z"><w:p w14:paraId="66666666"><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#.to_vec(),
    ));
    let package = ooxml_opc::rezip_parts(&parts).unwrap();
    let package = with_part(&package, "[Content_Types].xml", |xml| {
        xml.replacen("</Types>", r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#, 1)
    });
    let package = with_part(&package, "word/_rels/document.xml.rels", |xml| {
        xml.replacen("</Relationships>", r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>"#, 1)
    });
    with_part(&package, anchor_part, |xml| {
        let run = format!("<w:r><w:t>{text}</w:t></w:r>");
        assert!(xml.contains(&run), "{run}");
        xml.replacen(
            &run,
            &format!(r#"<w:commentRangeStart w:id="7"/>{run}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#),
            1,
        )
    })
}

#[test]
fn compare_preserves_a_body_comment_before_the_changed_paragraph() {
    let original = with_comment(&sample_docx(), "word/document.xml", "DOCX");
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let (docx, changes) = compared(compare_docx(&original, &revised, &options()).unwrap());

    assert_eq!(changes.len(), 1);
    assert_eq!(changes[0].original.text, "Second");
    assert_eq!(changes[0].revised.text, "Third");
    let before = parts_of(&original);
    let after = parts_of(&docx);
    assert_eq!(
        part(&after, "word/comments.xml"),
        part(&before, "word/comments.xml")
    );
    let body = part(&after, "word/document.xml");
    assert!(
        body.contains(r#"<w:commentRangeStart w:id="7"/>"#),
        "{body}"
    );
    assert!(body.contains(r#"<w:commentReference w:id="7"/>"#), "{body}");
}

#[test]
fn a_save_the_native_writer_refuses_is_a_serialization_diagnostic() {
    let original = with_document_xml(&sample_docx(), |xml| {
        xml.replacen(
            r#"<w:bookmarkEnd w:id="1"/></w:p>"#,
            r#"<w:bookmarkEnd w:id="1"/><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r></w:p>"#,
            1,
        )
        .replacen(
            "<w:t>section</w:t></w:r></w:p>",
            r#"<w:t>section</w:t></w:r></w:p><w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>q</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
            1,
        )
    });
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let result = compare_docx(&original, &revised, &options()).unwrap();
    let CompareResult::Refused { diagnostics } = &result else {
        panic!("not refused: {result:?}");
    };
    assert_eq!(
        diagnostics.iter().map(|d| d.code).collect::<Vec<_>>(),
        vec![CompareDiagnosticCode::SerializationFailed]
    );
    assert!(
        diagnostics[0].message.contains("spanningField"),
        "{}",
        diagnostics[0].message
    );
}

#[test]
fn compare_preserves_a_comment_anchored_only_in_the_header() {
    let original = with_comment(&sample_docx(), "word/header1.xml", "Native header");
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let (docx, changes) = compared(compare_docx(&original, &revised, &options()).unwrap());

    assert_eq!(changes.len(), 1);
    assert_eq!(changes[0].original.text, "Second");
    assert_eq!(changes[0].revised.text, "Third");
    let before = parts_of(&original);
    let after = parts_of(&docx);
    for path in ["word/header1.xml", "word/comments.xml"] {
        assert_eq!(part(&after, path), part(&before, path));
    }
}

#[test]
fn an_output_over_max_output_bytes_is_refused_without_a_document() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let mut tiny = options();
    tiny.limits.max_output_bytes = 64;
    assert_eq!(
        refusal(compare_docx(&original, &revised, &tiny).unwrap()),
        vec![CompareDiagnosticCode::LimitExceeded]
    );

    let json = serde_json::json!({
        "author": AUTHOR,
        "date": DATE,
        "limits": { "maxOutputBytes": 64 },
    });
    let (result, docx) =
        docx_edit::compare::compare_docx_json(&original, &revised, &json.to_string()).unwrap();
    assert!(result.contains(r#""ok":false"#), "{result}");
    assert!(docx.is_none());
}

fn stored_package(parts: &Parts) -> Vec<u8> {
    let mut output = Vec::new();
    let mut central = Vec::new();
    for (name, data) in parts {
        let offset = output.len() as u32;
        let size = data.len() as u32;
        let crc = !data.iter().fold(u32::MAX, |crc, byte| {
            (0..8).fold(crc ^ u32::from(*byte), |crc, _| {
                (crc >> 1) ^ (0xedb8_8320 & 0u32.wrapping_sub(crc & 1))
            })
        });
        output.extend_from_slice(b"PK\x03\x04");
        for value in [20u16, 0, 0, 0, 0] {
            output.extend_from_slice(&value.to_le_bytes());
        }
        for value in [crc, size, size] {
            output.extend_from_slice(&value.to_le_bytes());
        }
        for value in [name.len() as u16, 0] {
            output.extend_from_slice(&value.to_le_bytes());
        }
        output.extend_from_slice(name.as_bytes());
        output.extend_from_slice(data);

        central.extend_from_slice(b"PK\x01\x02");
        for value in [20u16, 20, 0, 0, 0, 0] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        for value in [crc, size, size] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        for value in [name.len() as u16, 0, 0, 0, 0] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        for value in [0u32, offset] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        central.extend_from_slice(name.as_bytes());
    }
    let directory_offset = output.len() as u32;
    output.extend_from_slice(&central);
    output.extend_from_slice(b"PK\x05\x06");
    for value in [0u16, 0, parts.len() as u16, parts.len() as u16] {
        output.extend_from_slice(&value.to_le_bytes());
    }
    output.extend_from_slice(&(central.len() as u32).to_le_bytes());
    output.extend_from_slice(&directory_offset.to_le_bytes());
    output.extend_from_slice(&0u16.to_le_bytes());
    output
}

#[test]
fn repro_compare_checks_output_and_author_limits() {
    let original = sample_docx();
    let revised = replace_text(&original, "<w:t>Second</w:t>", "<w:t>Third</w:t>");
    let with_media = |bytes: &[u8]| {
        let mut parts = parts_of(bytes);
        let (_, media) = parts
            .iter_mut()
            .find(|(name, _)| name == "word/media/image1.png")
            .unwrap();
        media.resize(3 * 1024 * 1024, 0);
        stored_package(&parts)
    };
    let mut tiny = options();
    tiny.limits.max_output_bytes = 64;
    assert_eq!(
        refusal(compare_docx(&with_media(&original), &with_media(&revised), &tiny).unwrap()),
        vec![CompareDiagnosticCode::LimitExceeded]
    );

    let over_cap = CompareOptions::new("😀".repeat(128), DATE);
    assert_eq!(
        refusal(compare_docx(&original, &original, &over_cap).unwrap()),
        vec![CompareDiagnosticCode::InvalidOptions]
    );

    let large = CompareOptions::new("A".repeat(LARGE_AUTHOR_BYTES), DATE);
    COUNT_LARGE_ALLOCATIONS.set(Some(0));
    let result = compare_docx(&original, &original, &large);
    let copies = COUNT_LARGE_ALLOCATIONS.replace(None).unwrap();

    assert_eq!(
        refusal(result.unwrap()),
        vec![CompareDiagnosticCode::InvalidOptions]
    );
    assert_eq!(copies, 0, "oversized author caused a large allocation");
}

#[test]
fn an_overlong_date_is_refused_before_copying_it() {
    let original = sample_docx();
    let large = CompareOptions::new(AUTHOR, "0".repeat(LARGE_AUTHOR_BYTES));
    COUNT_LARGE_ALLOCATIONS.set(Some(0));
    let result = compare_docx(&original, &original, &large).unwrap();
    let copies = COUNT_LARGE_ALLOCATIONS.replace(None).unwrap();

    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected invalid options");
    };
    assert_eq!(diagnostics.len(), 1);
    assert_eq!(diagnostics[0].code, CompareDiagnosticCode::InvalidOptions);
    assert_eq!(diagnostics[0].message, "date may hold at most 64 bytes");
    assert_eq!(copies, 0, "oversized date caused a large allocation");
}

#[test]
fn repro_typed_compare_diagnostics() {
    let original = sample_docx();
    let repeated = replace_text(&original, "33333333", "11111111");
    let result = compare_docx(&repeated, &repeated, &options()).unwrap();
    let CompareResult::Compared { diagnostics, .. } = result else {
        panic!("refused: {result:?}");
    };
    assert!(
        diagnostics.iter().any(|diagnostic| {
            diagnostic.code == CompareDiagnosticCode::AmbiguousIdentity
                && diagnostic.severity == docx_edit::structured::Severity::Warning
        }),
        "{diagnostics:?}"
    );

    let mut tiny = options();
    tiny.limits.max_result_bytes = 1024;
    let revised = replace_text(
        &original,
        "<w:t>Second</w:t>",
        &format!("<w:t>{}</w:t>", "X".repeat(1500)),
    );
    assert_eq!(
        refusal(compare_docx(&original, &revised, &tiny).unwrap()),
        vec![CompareDiagnosticCode::LimitExceeded]
    );

    let tabbed = replace_text(&original, "<w:tab/>", "<w:tab/><w:tab/>");
    assert!(!refusal(compare_docx(&original, &tabbed, &options()).unwrap()).is_empty());

    let tracked = replace_text(
        &original,
        "<w:r><w:t>DOCX</w:t></w:r>",
        r#"<w:ins w:id="7" w:author="Ann"><w:r><w:t>DOCX</w:t></w:r></w:ins>"#,
    );
    let revised = with_part(&original, "word/header1.xml", |xml| {
        xml.replace("Native header", "Changed header")
    });
    let mut report = options();
    report.unsupported = UnsupportedPolicy::Report;
    let codes = refusal(compare_docx(&tracked, &revised, &report).unwrap());
    assert!(
        codes.contains(&CompareDiagnosticCode::ExistingRevisions),
        "{codes:?}"
    );
    assert!(
        codes.contains(&CompareDiagnosticCode::OutOfScopeChange),
        "{codes:?}"
    );
}
