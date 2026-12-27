#![cfg(feature = "pdf")]

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use betteroffice_pptx::{PdfOptions, PdfWarningKind, Presentation};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn open(bytes: &[u8]) -> Presentation {
    let mut presentation = Presentation::open(bytes).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

fn deck() -> Presentation {
    open(FIXTURE)
}

/// Counts page objects without counting the `/Pages` node.
fn page_count(pdf: &[u8]) -> usize {
    let needle = b"/Type /Page";
    let mut count = 0;
    let mut start = 0;
    while let Some(offset) = pdf[start..]
        .windows(needle.len())
        .position(|window| window == needle)
    {
        let after = start + offset + needle.len();
        if pdf.get(after) != Some(&b's') {
            count += 1;
        }
        start = after;
    }
    count
}

fn contains(pdf: &[u8], needle: &[u8]) -> bool {
    pdf.windows(needle.len()).any(|window| window == needle)
}

fn deck_with_hidden_second_slide() -> Presentation {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let slide = parts
        .iter_mut()
        .find(|(name, _)| name == "ppt/slides/slide2.xml")
        .unwrap();
    let xml = String::from_utf8(std::mem::take(&mut slide.1)).unwrap();
    let patched = xml.replacen("<p:sld", "<p:sld show=\"0\"", 1);
    assert_ne!(xml, patched, "the slide root lost its tag");
    slide.1 = patched.into_bytes();
    open(&ooxml_opc::rezip_parts(&parts).unwrap())
}

#[test]
fn every_slide_becomes_one_vector_page() {
    let presentation = deck();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert!(export.bytes.starts_with(b"%PDF-"));
    assert_eq!(page_count(&export.bytes), presentation.slides().len());
    assert!(
        export.warnings.is_empty(),
        "unexpected warnings: {:?}",
        export.warnings
    );
}

#[test]
fn text_is_embedded_and_mapped_back_to_characters() {
    let export = deck().export_pdf(&PdfOptions::default()).unwrap();
    assert!(
        contains(&export.bytes, b"/FontFile"),
        "the PDF embeds no font program"
    );
    assert!(
        contains(&export.bytes, b"/ToUnicode"),
        "the PDF maps no glyph back to text, so the text is not selectable"
    );
}

#[test]
fn only_the_requested_slides_are_exported() {
    let export = deck()
        .export_pdf(&PdfOptions::default().slides([2, 0]))
        .unwrap();
    assert_eq!(page_count(&export.bytes), 2);
}

#[test]
fn a_slide_past_the_deck_is_refused() {
    let error = deck()
        .export_pdf(&PdfOptions::default().slides([9]))
        .unwrap_err()
        .to_string();
    assert!(error.contains("out of range"), "{error}");
}

#[test]
fn hidden_slides_are_left_out_unless_requested() {
    let presentation = deck_with_hidden_second_slide();
    let visible = presentation.slides().len() - 1;
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(page_count(&export.bytes), visible);
    let export = presentation
        .export_pdf(&PdfOptions::default().include_hidden(true))
        .unwrap();
    assert_eq!(page_count(&export.bytes), visible + 1);
}

#[test]
fn selecting_only_a_hidden_slide_has_nothing_to_write() {
    let presentation = deck_with_hidden_second_slide();
    let error = presentation
        .export_pdf(&PdfOptions::default().slides([1]))
        .unwrap_err()
        .to_string();
    assert!(error.contains("no visible slides"), "{error}");
}

#[test]
fn max_bytes_is_enforced() {
    let presentation = deck();
    let error = presentation
        .export_pdf(&PdfOptions::default().max_bytes(16))
        .unwrap_err()
        .to_string();
    assert!(error.contains("limit"), "{error}");
}

#[test]
fn metadata_lands_in_the_document_info() {
    let export = deck()
        .export_pdf(
            &PdfOptions::default()
                .title("Quarterly review")
                .author("Rune"),
        )
        .unwrap();
    assert!(contains(&export.bytes, b"Quarterly review"));
    assert!(contains(&export.bytes, b"Rune"));
}

#[test]
fn a_deck_without_a_font_reports_the_substitution() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert!(
        export
            .warnings
            .iter()
            .any(|warning| warning.kind == PdfWarningKind::FontSubstituted),
        "expected a substitution warning, got {:?}",
        export.warnings
    );
}

fn linked_deck() -> Vec<u8> {
    let run = r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Example site</a:t></a:r>"#;
    let shape = support::placeholder(2, "body", &format!("<a:p>{run}</a:p>"), false)
        .replace(r#"<p:ph type="body"/>"#, "")
        .replace(
            "<p:spPr/>",
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
        );
    let bytes = support::deck(&[(&shape, false)], "", "", "", None);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let rels = parts
        .iter_mut()
        .find(|(name, _)| name == "ppt/slides/_rels/slide1.xml.rels")
        .unwrap();
    let xml = String::from_utf8(std::mem::take(&mut rels.1)).unwrap();
    rels.1 = xml
        .replacen(
            "</Relationships>",
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/pdf" TargetMode="External"/></Relationships>"#,
            1,
        )
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_text_hyperlink_becomes_a_link_annotation() {
    let export = open(&linked_deck())
        .export_pdf(&PdfOptions::default())
        .unwrap();
    assert!(
        contains(&export.bytes, b"/URI"),
        "no link action in the PDF"
    );
    assert!(
        contains(&export.bytes, b"https://example.com/pdf"),
        "the link target is missing from the PDF"
    );
}
