#![cfg(feature = "pdf")]

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use std::collections::HashSet;

use betteroffice_pptx::{
    EditCtx, OpenOptions, PdfOptions, PdfWarning, PdfWarningKind, Presentation,
};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn open(bytes: &[u8]) -> Presentation {
    with_fonts(Presentation::open(bytes).unwrap())
}

fn with_fonts(mut presentation: Presentation) -> Presentation {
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
    open(&linked_deck(&[("a", false), ("b", true), ("c", false)]))
}

fn page_links(pdf: &str) -> Vec<&str> {
    pdf.split("\nendobj")
        .filter(|page| page.contains("/Type /Page\n"))
        .map(|page| {
            let Some((_, refs)) = page.split_once("/Annots [") else {
                return "";
            };
            let (id, _) = refs.split_once(" R").unwrap();
            let (_, object) = pdf.split_once(&format!("\n{id} obj\n")).unwrap();
            let (annotation, _) = object.split_once("\nendobj").unwrap();
            let (_, uri) = annotation.split_once("/URI (https://example.com/").unwrap();
            uri.split_once(')').unwrap().0
        })
        .collect()
}

fn assert_pages(deck: &Presentation, visible: &[&str], all: &[&str]) {
    let reopened = open(&deck.save().unwrap());
    for (include_hidden, expected) in [(false, visible), (true, all)] {
        let options = PdfOptions::default().include_hidden(include_hidden);
        for presentation in [deck, &reopened] {
            let export = presentation.export_pdf(&options).unwrap();
            assert_eq!(
                page_links(&String::from_utf8_lossy(&export.bytes)),
                expected
            );
        }
    }
}

#[test]
fn moving_a_hidden_slide_to_the_front() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    deck.move_slide(&EditCtx::local("pdf"), &ids[1], 0).unwrap();
    assert_pages(&deck, &["a", "c"], &["b", "a", "c"]);
}

#[test]
fn hiding_one_slide_and_showing_another() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    let ctx = EditCtx::local("pdf");
    deck.set_slide_hidden(&ctx, &ids[0], true).unwrap();
    assert_pages(&deck, &["c"], &["a", "b", "c"]);
    deck.set_slide_hidden(&ctx, &ids[1], false).unwrap();
    assert_pages(&deck, &["b", "c"], &["a", "b", "c"]);
}

#[test]
fn a_copy_stays_hidden_after_deleting_the_original() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    let ctx = EditCtx::local("pdf");
    deck.duplicate_slide(&ctx, &ids[1], 3).unwrap();
    deck.delete_slide(&ctx, &ids[1]).unwrap();
    assert_pages(&deck, &["a", "c"], &["a", "c", "b"]);
}

#[test]
fn inserting_a_slide_before_a_hidden_slide() {
    let deck = deck_with_hidden_second_slide();
    deck.insert_slide(&EditCtx::local("pdf"), 1, None).unwrap();
    assert_pages(&deck, &["a", "", "c"], &["a", "", "b", "c"]);
    let export = deck
        .export_pdf(&PdfOptions::default().slides([3, 2]))
        .unwrap();
    assert_eq!(page_links(&String::from_utf8_lossy(&export.bytes)), ["c"]);
    assert!(contains(&export.bytes, b"(slide-3)"));
}

#[test]
fn deleting_a_visible_slide_before_a_hidden_slide() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    deck.delete_slide(&EditCtx::local("pdf"), &ids[0]).unwrap();
    assert_pages(&deck, &["c"], &["b", "c"]);
}

#[test]
fn a_legacy_session_warns_for_each_slide_of_unknown_visibility() {
    let update =
        include_bytes!("../../pptx-edit/tests/fixtures/deck-schema-v2-connectors.update.bin");
    let deck = with_fonts(Presentation::open_from_update(update, 87, None).unwrap());
    let count = deck.slide_ids().unwrap().len();
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(page_count(&export.bytes), count);
    let pages: Vec<_> = export
        .warnings
        .iter()
        .filter(|warning| warning.kind == PdfWarningKind::VisibilityUnknown)
        .map(|warning| warning.page)
        .collect();
    assert_eq!(pages, (0..count as u32).map(Some).collect::<Vec<_>>());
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

fn fontless_deck() -> Presentation {
    let options = OpenOptions::default();
    #[cfg(feature = "fonts")]
    let options = OpenOptions {
        font_source: betteroffice_pptx::fonts::FontSource::Backstop,
        ..options
    };
    Presentation::open_with_options(FIXTURE, &options).unwrap()
}

#[cfg(any(not(feature = "raster"), target_arch = "wasm32"))]
#[test]
fn a_deck_without_a_font_is_refused_without_a_backstop() {
    use betteroffice_pptx::{Error, RenderError};

    let error = fontless_deck()
        .export_pdf(&PdfOptions::default())
        .unwrap_err();
    assert!(matches!(error, Error::Render(RenderError::NoFont)));
    assert!(error.to_string().contains("no font"), "{error}");
}

#[cfg(all(feature = "raster", not(target_arch = "wasm32")))]
#[test]
fn a_deck_without_a_font_reports_the_substitution() {
    let presentation = fontless_deck();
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

const HYPERLINK_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const SLIDE_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";

fn text_shape(paragraphs: &str) -> String {
    support::placeholder(2, "body", paragraphs, false)
        .replace(r#"<p:ph type="body"/>"#, "")
        .replace(
            "<p:spPr/>",
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
        )
}

fn plain_shape(text: &str) -> String {
    support::placeholder(
        2,
        "body",
        &format!(r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p>"#),
        false,
    )
}

fn with_slide_relationship(bytes: Vec<u8>, slide: usize, relationship: &str) -> Vec<u8> {
    let name = format!("ppt/slides/_rels/slide{slide}.xml.rels");
    with_relationship(bytes, &name, relationship)
}

fn with_relationship(bytes: Vec<u8>, name: &str, relationship: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let rels = parts.iter_mut().find(|(part, _)| part == name).unwrap();
    let xml = String::from_utf8(std::mem::take(&mut rels.1)).unwrap();
    rels.1 = xml
        .replacen(
            "</Relationships>",
            &format!("{relationship}</Relationships>"),
            1,
        )
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn linked_deck(slides: &[(&str, bool)]) -> Vec<u8> {
    let run = r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Example site</a:t></a:r>"#;
    let shape = text_shape(&format!("<a:p>{run}</a:p>"));
    let shapes: Vec<_> = slides
        .iter()
        .map(|&(_, hidden)| (shape.as_str(), hidden))
        .collect();
    let mut bytes = support::deck(&shapes, "", "", "", None);
    for (index, (path, _)) in slides.iter().enumerate() {
        bytes = with_slide_relationship(
            bytes,
            index + 1,
            &format!(
                r#"<Relationship Id="rId2" Type="{HYPERLINK_REL}" Target="https://example.com/{path}" TargetMode="External"/>"#
            ),
        );
    }
    bytes
}

#[test]
fn repeated_master_links_warn_once_per_hidden_target_in_slide_order() {
    let runs = [4, 2]
        .map(|n| {
            format!(
                r#"<a:r><a:rPr sz="1200"><a:latin typeface="Arial"/><a:hlinkClick r:id="rId{n}" action="ppaction://hlinksldjump"/></a:rPr><a:t>Go</a:t></a:r>"#
            )
        })
        .concat()
        .repeat(8);
    let master = text_shape(&format!("<a:p>{runs}</a:p>"));
    let mut slides = [("", false); 8];
    slides[1].1 = true;
    slides[3].1 = true;
    let relationships = [2, 4]
        .map(|n| {
            format!(
                r#"<Relationship Id="rId{n}" Type="{SLIDE_REL}" Target="../slides/slide{n}.xml"/>"#
            )
        })
        .concat();
    let bytes = with_relationship(
        support::deck(&slides, "", "", &master, None),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels",
        &relationships,
    );
    let export = open(&bytes).export_pdf(&PdfOptions::default()).unwrap();
    let expected: Vec<_> = [0, 2, 4, 5, 6, 7]
        .into_iter()
        .flat_map(|slide| {
            [3, 1].map(|target| PdfWarning {
                page: Some(slide),
                kind: PdfWarningKind::DestinationMissing {
                    name: format!("slide-{target}"),
                },
            })
        })
        .collect();
    let mut seen = HashSet::new();
    assert!(export.warnings.iter().all(|item| seen.insert(item)));
    assert_eq!(export.warnings, expected);
}

#[test]
fn a_text_hyperlink_becomes_a_link_annotation() {
    let export = open(&linked_deck(&[("pdf", false)]))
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

#[test]
fn a_link_in_a_later_paragraph_survives() {
    let intro = r#"<a:r><a:rPr lang="en-US" sz="2400"/><a:t>Intro text</a:t></a:r>"#;
    let site = r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Website</a:t></a:r>"#;
    let shape = text_shape(&format!("<a:p>{intro}</a:p><a:p>{site}</a:p>"));
    let bytes = with_slide_relationship(
        support::deck(&[(&shape, false)], "", "", "", None),
        1,
        &format!(
            r#"<Relationship Id="rId2" Type="{HYPERLINK_REL}" Target="https://example.com/later" TargetMode="External"/>"#
        ),
    );
    let export = open(&bytes).export_pdf(&PdfOptions::default()).unwrap();
    assert!(
        contains(&export.bytes, b"https://example.com/later"),
        "the link of the second paragraph is missing"
    );
}

/// Three slides; the second one links to the third by slide index.
fn slide_link_deck(action: Option<&str>) -> Vec<u8> {
    let attributes = match action {
        Some(action) => format!(r#" r:id="rId2" action="{action}""#),
        None => r#" action="ppaction://hlinkshowjump?jump=nextslide""#.to_owned(),
    };
    let run = format!(
        r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick{attributes}/></a:rPr><a:t>Go on</a:t></a:r>"#
    );
    let first = plain_shape("Cover");
    let second = text_shape(&format!("<a:p>{run}</a:p>"));
    let third = plain_shape("Last");
    let bytes = support::deck(
        &[(&first, false), (&second, false), (&third, false)],
        "",
        "",
        "",
        None,
    );
    match action {
        Some(_) => with_slide_relationship(
            bytes,
            2,
            &format!(r#"<Relationship Id="rId2" Type="{SLIDE_REL}" Target="slide3.xml"/>"#),
        ),
        None => bytes,
    }
}

#[test]
fn a_slide_link_keeps_pointing_at_its_slide_in_a_partial_export() {
    let deck = open(&slide_link_deck(Some("ppaction://hlinksldjump")));
    deck.insert_slide(&EditCtx::local("pdf"), 0, None).unwrap();
    let export = deck
        .export_pdf(&PdfOptions::default().slides([2, 3]))
        .unwrap();
    assert_eq!(page_count(&export.bytes), 2);
    assert!(
        !export
            .warnings
            .iter()
            .any(|warning| matches!(warning.kind, PdfWarningKind::DestinationMissing { .. })),
        "the link should resolve: {:?}",
        export.warnings
    );
    assert!(contains(&export.bytes, b"/D (slide-3)"));
}

#[test]
fn a_navigation_link_resolves_to_the_next_exported_slide() {
    let export = open(&slide_link_deck(None))
        .export_pdf(&PdfOptions::default().slides([1, 2]))
        .unwrap();
    assert!(
        !export
            .warnings
            .iter()
            .any(|warning| matches!(warning.kind, PdfWarningKind::DestinationMissing { .. })),
        "the jump should resolve: {:?}",
        export.warnings
    );
    assert!(contains(&export.bytes, b"/D (slide-2)"));
}

#[test]
fn a_navigation_link_with_nowhere_to_go_is_reported() {
    let export = open(&slide_link_deck(None))
        .export_pdf(&PdfOptions::default().slides([1]))
        .unwrap();
    assert!(
        export.warnings.iter().any(|warning| {
            warning.page == Some(1)
                && matches!(&warning.kind, PdfWarningKind::DestinationMissing { .. })
        }),
        "expected a destination warning, got {:?}",
        export.warnings
    );
}
