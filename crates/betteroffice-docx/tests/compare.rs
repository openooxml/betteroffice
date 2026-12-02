mod common;

use std::collections::BTreeSet;

use betteroffice_docx::{
    ChangeKind, CompareDiagnosticCode, CompareOptions, CompareResult, Granularity, compare_docx,
};
use common::{Parts, parts_of, sample_docx, with_document_xml, with_part};
use ooxml_fidelity::{element_census, losses};

const AUTHOR: &str = "Reviewer";
const DATE: &str = "2024-05-06T07:08:09+02:00";
const UTC: &str = "2024-05-06T05:08:09Z";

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

#[test]
fn a_structural_difference_is_refused_without_a_document() {
    let original = sample_docx();
    let revised = with_document_xml(&original, |xml| {
        xml.replacen(
            "<w:sectPr>",
            "<w:p><w:r><w:t>Added paragraph</w:t></w:r></w:p><w:sectPr>",
            1,
        )
    });
    assert_eq!(
        refusal(compare_docx(&original, &revised, &options()).unwrap()),
        vec![CompareDiagnosticCode::ParagraphInsertion]
    );
}

fn with_comment(package: &[u8]) -> Vec<u8> {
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
    replace_text(
        &package,
        "<w:r><w:t>DOCX</w:t></w:r>",
        r#"<w:commentRangeStart w:id="7"/><w:r><w:t>DOCX</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#,
    )
}

#[test]
fn a_save_the_native_writer_refuses_is_a_serialization_diagnostic() {
    let original = with_comment(&sample_docx());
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
        diagnostics[0].message.contains("commentRanges"),
        "{}",
        diagnostics[0].message
    );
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
