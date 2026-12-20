mod fuzz_harness;

use std::fmt::Write;
use std::path::Path;

use vsdx_parse::{VsdxError, relationship_types::DOCUMENT};

fn document_records(sheet: &str) -> Vec<u8> {
    format!(
        "\0[Content_Types].xml\n\
         <Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>\
         <Override PartName='/visio/document.xml' \
         ContentType='application/vnd.ms-visio.drawing.main+xml'/>\
         </Types>\0_rels/.rels\n\
         <Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>\
         <Relationship Id='rId1' Target='visio/document.xml' Type='{DOCUMENT}'/>\
         </Relationships>\0visio/document.xml\n\
         <VisioDocument xmlns='http://schemas.microsoft.com/office/visio/2012/main'>\
         <DocumentSheet>{sheet}</DocumentSheet></VisioDocument>"
    )
    .into_bytes()
}

#[test]
fn every_committed_seed_passes_the_fuzz_oracle() {
    let corpus = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../fuzz/corpus/vsdx-parse");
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
fn a_document_with_97_shapes_exceeds_the_shape_budget() {
    let mut shapes = String::from("<Shapes>");
    for id in 1..=97 {
        write!(shapes, "<Shape ID='{id}'/>").unwrap();
    }
    shapes.push_str("</Shapes>");
    assert!(matches!(
        fuzz_harness::run(&document_records(&shapes)),
        Some(Err(VsdxError::ResourceLimit { kind: "shapes", .. }))
    ));
}

#[test]
fn a_minimal_record_package_parses() {
    let bytes = document_records("");
    assert!(matches!(fuzz_harness::run(&bytes), Some(Ok(()))));
}
