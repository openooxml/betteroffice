mod fuzz_harness;

use std::path::Path;

use docx_parse::{ParseError, relationship_types::OFFICE_DOCUMENT};

fn document_records(body: &str) -> Vec<u8> {
    format!(
        "\0[Content_Types].xml\n\
         <Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>\
         <Override PartName='/word/document.xml' ContentType='\
         application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/>\
         </Types>\0_rels/.rels\n\
         <Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>\
         <Relationship Id='rId1' Target='word/document.xml' Type='{OFFICE_DOCUMENT}'/>\
         </Relationships>\0word/document.xml\n\
         <w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>\
         <w:body>{body}</w:body></w:document>"
    )
    .into_bytes()
}

#[test]
fn every_committed_seed_passes_the_fuzz_oracle() {
    let corpus = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../fuzz/corpus/docx-s9-wire");
    let mut seeds = 0;
    for entry in std::fs::read_dir(&corpus).unwrap() {
        let path = entry.unwrap().path();
        let bytes = std::fs::read(&path).unwrap();
        assert!(
            matches!(fuzz_harness::run(&bytes), Some(Ok(()))),
            "{} does not parse",
            path.display()
        );
        seeds += 1;
    }
    assert!(seeds > 0, "no seeds in {}", corpus.display());
}

#[test]
fn a_document_with_257_paragraphs_exceeds_the_block_budget() {
    let bytes = document_records(&"<w:p/>".repeat(257));
    assert!(matches!(
        fuzz_harness::run(&bytes),
        Some(Err(ParseError::ResourceLimit { kind: "blocks", .. }))
    ));
}

#[test]
fn a_minimal_record_package_parses() {
    let bytes = document_records("<w:p/>");
    assert!(matches!(fuzz_harness::run(&bytes), Some(Ok(()))));
}
