#![cfg(all(feature = "fonts", feature = "raster"))]

use betteroffice_docx::fonts::FontSubstitution;
use betteroffice_docx::{
    Document, FontPolicy, OpenOptions, PngTarget, RenderOptions, RenderedPage, SubstitutionReason,
};

const BASE_LATIN: &str = "BetterOffice Base Latin";
const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");

fn docx() -> Vec<u8> {
    let body = r#"<w:p w14:paraId="11111111"><w:r><w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/></w:rPr><w:t>Serif heading</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Zapfino Imaginary" w:hAnsi="Zapfino Imaginary"/></w:rPr><w:t>Script</w:t></w:r></w:p><w:p w14:paraId="22222222"><w:r><w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/></w:rPr><w:t>Second</w:t></w:r><w:r><w:t>Plain</w:t></w:r></w:p>"#;
    let parts = vec![
        ("[Content_Types].xml".to_owned(), br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
        ("_rels/.rels".to_owned(), br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
        ("word/document.xml".to_owned(), format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}</w:body></w:document>"#).into_bytes()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn no_fonts() -> Document {
    let options = OpenOptions {
        font_source: betteroffice_docx::fonts::FontSource::Backstop,
        ..OpenOptions::default()
    };
    Document::open_with_options(&docx(), &options).unwrap()
}

fn render(document: &Document, fonts: FontPolicy) -> betteroffice_docx::Result<RenderedPage> {
    document.render_png(
        PngTarget { page: 0 },
        &RenderOptions {
            fonts,
            ..RenderOptions::default()
        },
    )
}

fn requested(substitutions: &[FontSubstitution]) -> Vec<&str> {
    substitutions
        .iter()
        .map(|entry| entry.requested.as_str())
        .collect()
}

#[test]
fn a_render_with_no_fonts_succeeds_and_lists_each_missing_family() {
    let rendered = render(&no_fonts(), FontPolicy::Fallback).unwrap();
    assert_eq!(&rendered.bytes[..4], b"\x89PNG");
    assert_eq!(
        requested(&rendered.substitutions),
        ["Calibri", "Cambria", "Zapfino Imaginary"]
    );
    for entry in &rendered.substitutions {
        assert_eq!(entry.used, BASE_LATIN);
        assert_eq!(entry.reason, SubstitutionReason::Fallback);
    }
    let runs: Vec<u32> = rendered
        .substitutions
        .iter()
        .map(|entry| entry.runs)
        .collect();
    assert_eq!(runs, [1, 2, 1]);
}

#[test]
fn the_default_policy_is_to_fall_back() {
    assert_eq!(RenderOptions::default().fonts, FontPolicy::Fallback);
}

#[test]
fn strict_with_no_fonts_keeps_the_missing_chain_error() {
    let error = render(&no_fonts(), FontPolicy::Strict).unwrap_err();
    assert!(
        error.to_string().starts_with("missing font chain for `"),
        "{error}"
    );
}

#[test]
fn strict_renders_when_every_family_resolves() {
    let mut document = no_fonts();
    for family in ["Calibri", "Cambria", "Zapfino Imaginary"] {
        document
            .register_font(family, false, false, CARLITO)
            .unwrap();
    }
    let rendered = render(&document, FontPolicy::Strict).unwrap();
    assert!(rendered.substitutions.is_empty());
}

#[test]
fn a_family_the_caller_registers_is_no_longer_reported() {
    let mut document = no_fonts();
    document
        .register_font("Cambria", false, false, CARLITO)
        .unwrap();
    let rendered = render(&document, FontPolicy::Fallback).unwrap();
    assert_eq!(
        requested(&rendered.substitutions),
        ["Calibri", "Zapfino Imaginary"]
    );
}

#[cfg(feature = "fonts-latin")]
#[test]
fn bundled_faces_stand_in_with_their_reason() {
    let document = Document::open(&docx()).unwrap();
    let rendered = render(&document, FontPolicy::Strict).unwrap();
    let by_family = |family: &str| {
        rendered
            .substitutions
            .iter()
            .find(|entry| entry.requested == family)
            .unwrap()
    };
    assert_eq!(by_family("Calibri").used, "Carlito");
    assert_eq!(
        by_family("Calibri").reason,
        SubstitutionReason::MetricCompatible
    );
    assert_eq!(by_family("Cambria").used, "Caladea");
    assert_eq!(
        by_family("Cambria").reason,
        SubstitutionReason::MetricCompatible
    );
    assert_eq!(
        by_family("Zapfino Imaginary").reason,
        SubstitutionReason::Fallback
    );
}

#[test]
fn fonts_used_lists_every_family_the_document_references() {
    let needs = no_fonts().fonts_used().unwrap();
    let families: Vec<&str> = needs.iter().map(|need| need.family.as_str()).collect();
    assert_eq!(families, ["Calibri", "Cambria", "Zapfino Imaginary"]);
}

#[test]
fn fonts_used_reports_the_scripts_of_each_family() {
    let parts = ooxml_opc::unzip_parts(&docx()).unwrap();
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, bytes)| {
            if name == "word/document.xml" {
                let xml = String::from_utf8(bytes)
                    .unwrap()
                    .replace("Plain", "Plain\u{65e5}\u{672c}\u{8a9e}");
                (name, xml.into_bytes())
            } else {
                (name, bytes)
            }
        })
        .collect();
    let document = Document::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let needs = document.fonts_used().unwrap();
    let calibri = needs.iter().find(|need| need.family == "Calibri").unwrap();
    assert!(
        calibri
            .scripts
            .iter()
            .any(|script| script.starts_with("cjk")),
        "{needs:?}"
    );
}

#[test]
fn strict_after_a_fallback_render_still_refuses() {
    let document = no_fonts();
    render(&document, FontPolicy::Fallback).unwrap();
    let error = render(&document, FontPolicy::Strict).unwrap_err();
    assert!(
        error.to_string().starts_with("missing font chain for `"),
        "{error}"
    );
    let again = render(&document, FontPolicy::Fallback).unwrap();
    assert_eq!(again.substitutions.len(), 3);
}

fn east_asian_docx() -> Vec<u8> {
    let parts = ooxml_opc::unzip_parts(&docx()).unwrap();
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, bytes)| {
            if name == "word/document.xml" {
                let xml = String::from_utf8(bytes).unwrap();
                let start = xml.find("<w:p ").unwrap();
                let end = xml.rfind("</w:body>").unwrap();
                let body = r#"<w:p w14:paraId="33333333"><w:r><w:rPr><w:rFonts w:hAnsi="Calibri" w:eastAsia="SimSun"/></w:rPr><w:t>日本語</w:t></w:r></w:p>"#;
                (
                    name,
                    format!("{}{}{}", &xml[..start], body, &xml[end..]).into_bytes(),
                )
            } else {
                (name, bytes)
            }
        })
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_run_counts_for_the_family_its_text_uses() {
    let options = OpenOptions {
        font_source: betteroffice_docx::fonts::FontSource::Backstop,
        ..OpenOptions::default()
    };
    let document = Document::open_with_options(&east_asian_docx(), &options).unwrap();
    let rendered = render(&document, FontPolicy::Fallback).unwrap();
    let runs = |family: &str| {
        rendered
            .substitutions
            .iter()
            .find(|entry| entry.requested == family)
            .map(|entry| entry.runs)
    };
    assert_eq!(runs("SimSun"), Some(1), "{:?}", rendered.substitutions);
    assert_eq!(
        runs("Calibri").unwrap_or(0),
        0,
        "{:?}",
        rendered.substitutions
    );
}

fn text_page(family: &str) -> betteroffice_docx::DisplayList {
    serde_json::from_value(serde_json::json!({
        "contractVersion": 1,
        "pages": [{
            "pageIndex": 0,
            "width": 64,
            "height": 32,
            "primitives": [{
                "kind": "text",
                "text": "Ao",
                "x": 2,
                "baselineY": 20,
                "width": 24,
                "font": format!("400 16px {family}, sans-serif"),
                "color": "#101010"
            }]
        }]
    }))
    .unwrap()
}

#[test]
fn concurrent_display_list_renders_report_their_own_substitutions() {
    let document = no_fonts();
    let options = RenderOptions::default();
    std::thread::scope(|scope| {
        for family in ["Alpha Face", "Beta Face"] {
            let (document, options) = (&document, &options);
            scope.spawn(move || {
                let page = text_page(family);
                for _ in 0..40 {
                    let rendered = document
                        .render_display_list_png_with_options(&page, 0, options)
                        .unwrap();
                    let listed: Vec<_> = rendered
                        .substitutions
                        .iter()
                        .map(|entry| entry.requested.as_str())
                        .collect();
                    assert_eq!(listed, [family]);
                }
            });
        }
    });
}

#[test]
fn a_display_list_strict_after_fallback_refuses() {
    let document = no_fonts();
    let page = text_page("Alpha Face");
    document.render_display_list_png(&page, 0).unwrap();
    let strict = RenderOptions {
        fonts: FontPolicy::Strict,
        ..RenderOptions::default()
    };
    assert!(
        document
            .render_display_list_png_with_options(&page, 0, &strict)
            .is_err()
    );
}
