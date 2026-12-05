//! The generated fidelity fixture opens, saves unedited to the same bytes, and an edit of one
//! plain paragraph changes only the main part.

mod common;

use betteroffice_docx::{Document, get_paragraph_text};
use common::{
    MC, W, W14, assert_only_parts_changed, compare, fidelity_docx, parts_of,
    pinned_structure_losses,
};
use ooxml_fidelity::{PartStatus, element_census};

const W15: &str = "http://schemas.microsoft.com/office/word/2012/wordml";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const FOREIGN: &str = "urn:betteroffice-fixture-x";
const CUSTOM_XML: &str = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
const MAIN: &str = "word/document.xml";
const PLAIN_PARAGRAPH: &str = "10000051";

fn part_text(package: &[u8], name: &str) -> String {
    let parts = parts_of(package);
    let (_, bytes) = parts
        .iter()
        .find(|(part, _)| part == name)
        .unwrap_or_else(|| panic!("{name} is not in the package"));
    String::from_utf8(bytes.clone()).unwrap()
}

#[test]
fn the_fixture_holds_every_structure_an_editor_must_not_lose() {
    let package = fidelity_docx();
    let census = element_census(&parts_of(&package)).unwrap();
    let count = |namespace: &str, local: &str| {
        census
            .get(&(namespace.to_owned(), local.to_owned()))
            .copied()
            .unwrap_or(0)
    };
    for (namespace, local, at_least) in [
        (W, "comment", 2),
        (W15, "commentEx", 2),
        (W, "ins", 1),
        (W, "del", 1),
        (W, "bookmarkStart", 2),
        (W, "hyperlink", 2),
        (W, "fldSimple", 1),
        (W, "instrText", 3),
        (W, "sdt", 2),
        (W, "date", 1),
        (W, "gridSpan", 1),
        (W, "vMerge", 2),
        (W14, "textFill", 1),
        (MC, "AlternateContent", 1),
        (MC, "Choice", 1),
        (MC, "Fallback", 1),
        (W, "object", 1),
        (OFFICE, "OLEObject", 1),
        (WP, "inline", 2),
        (A, "blip", 1),
        (W, "ftr", 1),
        (CUSTOM_XML, "datastoreItem", 1),
        (FOREIGN, "marker", 1),
        (FOREIGN, "payload", 1),
    ] {
        assert!(
            count(namespace, local) >= at_least,
            "{{{namespace}}}{local}: {} < {at_least}",
            count(namespace, local)
        );
    }
    let main = part_text(&package, MAIN);
    assert!(main.contains(r#"w:author="Reviewer B""#));
    assert!(main.contains(r#"mc:Ignorable="w14 w15 bofx""#));
    assert!(main.contains(r#"bofx:origin="fixture""#));
    for instruction in ["PAGE", "HYPERLINK", "TOC"] {
        assert!(
            main.contains(instruction)
                || part_text(&package, "word/footer1.xml").contains(instruction)
        );
    }
    assert!(
        part_text(&package, "word/_rels/document.xml.rels").contains(r#"TargetMode="External""#)
    );
    assert!(
        part_text(&package, "word/_rels/document.xml.rels")
            .contains("urn:betteroffice-fixture:payload")
    );
    assert!(
        part_text(&package, "[Content_Types].xml")
            .contains("application/vnd.betteroffice.fixture-payload+xml")
    );
    for part in [
        "word/commentsExtended.xml",
        "word/media/image1.png",
        "word/embeddings/oleObject1.bin",
        "customXml/item1.xml",
        "customXml/itemProps1.xml",
        "customXml/_rels/item1.xml.rels",
        "word/bofx/payload.xml",
    ] {
        assert!(
            parts_of(&package).iter().any(|(name, _)| name == part),
            "{part}"
        );
    }
}

#[test]
fn the_fixture_opens_and_saves_unedited_to_the_same_bytes() {
    let package = fidelity_docx();
    let document = Document::open(&package).unwrap();
    assert!(document.paragraph("10000010").is_some());
    let report = document.save_report().unwrap();
    assert_eq!(report.bytes, package);
    assert!(!report.whole_model_write);
    assert!(report.structure_dropped.is_none());
    let comparison = compare(&package, &report.bytes);
    assert!(comparison.is_identical(), "{}", comparison.report());
    assert!(comparison.losses.is_empty());
}

#[test]
fn a_plain_paragraph_edit_changes_only_the_main_part() {
    let package = fidelity_docx();
    let mut document = Document::open(&package).unwrap();
    document
        .replace_paragraph_text(PLAIN_PARAGRAPH, "Edited natively.")
        .unwrap();
    let saved = document.save().unwrap();
    assert_only_parts_changed(&package, &saved, &[MAIN]);
    let comparison = compare(&package, &saved);
    assert_eq!(comparison.status(MAIN), Some(PartStatus::Changed));
    assert_eq!(comparison.losses, pinned_structure_losses());
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraph(PLAIN_PARAGRAPH).unwrap()),
        "Edited natively."
    );
}

#[test]
fn a_plain_paragraph_edit_reports_the_collapsed_fallback_but_not_the_text_fill() {
    let mut document = Document::open(&fidelity_docx()).unwrap();
    document
        .replace_paragraph_text(PLAIN_PARAGRAPH, "Edited natively.")
        .unwrap();
    let report = document.save_report().unwrap();
    assert!(!report.whole_model_write);
    let dropped = report
        .structure_dropped
        .expect("the report itemises the drops");
    assert_eq!(dropped.len(), 1);
    assert_eq!(
        dropped[0].dropped,
        ["w:pict", "mc:AlternateContent", "mc:Fallback"]
    );
}
