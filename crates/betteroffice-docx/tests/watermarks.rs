#![cfg(feature = "raster")]

mod common;

use betteroffice_docx::{
    Document, EditRequest, Error, ParseLimits, PngTarget, Primitive, RenderOptions,
};
use common::{VML, W, W14};
use serde_json::{Value, json};

const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DEFAULT: &str = r#"<w:headerReference w:type="default" r:id="h1"/>"#;
const SIZE: &str = r#"<w:pgSz w:w="12240" w:h="15840"/>"#;
const PAGES: &str = r#"<w:p w14:paraId="11111111"><w:r><w:t>One</w:t></w:r></w:p>
    <w:p w14:paraId="22222222"><w:pPr><w:pageBreakBefore/></w:pPr>
    <w:r><w:t>Two</w:t></w:r></w:p>"#;

fn watermark(text: &str, rotation: u16) -> String {
    format!(
        r##"<w:r><w:pict><v:shape type="#_x0000_t136" fillcolor="#404040"
            style="position:absolute;width:270pt;height:60pt;rotation:{rotation}">
            <v:textpath style="font-family:Arial" string="{text}"/>
        </v:shape></w:pict></w:r>"##
    )
}

fn package(body: &str, headers: &[&str]) -> Vec<u8> {
    let mut parts = Vec::new();
    let mut types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="xml" ContentType="application/xml"/>
            <Default Extension="rels"
                ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Override PartName="/word/document.xml" ContentType="{TYPES}.document.main+xml"/>"#
    );
    let mut rels = format!(r#"<Relationships xmlns="{RELS}">"#);
    for (index, content) in headers.iter().enumerate() {
        let n = index + 1;
        types.push_str(&format!(
            r#"<Override PartName="/word/header{n}.xml" ContentType="{TYPES}.header+xml"/>"#
        ));
        rels.push_str(&format!(
            r#"<Relationship Id="h{n}" Type="{R}/header" Target="header{n}.xml"/>"#
        ));
        let header =
            format!(r#"<w:hdr xmlns:w="{W}" xmlns:v="{VML}"><w:p>{content}</w:p></w:hdr>"#);
        parts.push((format!("word/header{n}.xml"), header.into_bytes()));
    }
    let root = format!(
        r#"<Relationships xmlns="{RELS}">
            <Relationship Id="main" Type="{R}/officeDocument" Target="word/document.xml"/>
        </Relationships>"#
    );
    let main = format!(
        r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}" xmlns:r="{R}">
            <w:body>{body}</w:body></w:document>"#
    );
    for (path, xml) in [
        ("[Content_Types].xml", types + "</Types>"),
        ("_rels/.rels", root),
        ("word/document.xml", main),
        ("word/_rels/document.xml.rels", rels + "</Relationships>"),
    ] {
        parts.push((path.to_owned(), xml.into_bytes()));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn two_pages(header: &str) -> Vec<u8> {
    let body = format!("{PAGES}<w:sectPr>{DEFAULT}{SIZE}</w:sectPr>");
    package(&body, &[header])
}

fn png(document: &Document, page: usize) -> Vec<u8> {
    document
        .render_png(PngTarget { page }, &RenderOptions::default())
        .unwrap()
        .bytes
}

fn painted(document: &Document) -> Vec<Option<String>> {
    let list = document
        .with_render_layout::<_, _, Error>(
            |layout| Ok(layout.display(&|_| true)),
            |list, _| Ok(list),
        )
        .unwrap();
    list.pages
        .iter()
        .map(|page| {
            let count = page.watermark_primitive_count?;
            assert_eq!(count, 1);
            Some(match &page.primitives[0] {
                Primitive::GlyphRun(run) => run.text.clone(),
                Primitive::Text(run) => run.text.clone(),
                _ => panic!("expected a text watermark"),
            })
        })
        .collect()
}

#[test]
fn default_header_paints_both_png_pages() {
    let plain = Document::open(&two_pages("")).unwrap();
    let draft = Document::open(&two_pages(&watermark("DRAFT", 315))).unwrap();
    for page in 0..2 {
        assert!(png(&draft, page) != png(&plain, page), "page {page}");
    }
}

fn unpainted_headers() -> [String; 2] {
    let draft = watermark("DRAFT", 315);
    [
        draft.replace("position:absolute", "visibility:hidden;position:absolute"),
        draft.replace(
            r##"type="#_x0000_t136""##,
            r##"id="WordArt1" type="#_x0000_t144""##,
        ),
    ]
}

#[test]
fn hidden_watermark_and_letterhead_leave_png_pages_clear() {
    let plain = Document::open(&two_pages("")).unwrap();
    for header in unpainted_headers() {
        let document = Document::open(&two_pages(&header)).unwrap();
        for page in 0..2 {
            assert!(png(&document, page) == png(&plain, page), "{header}");
        }
    }
}

#[cfg(feature = "pdf")]
#[test]
fn hidden_watermark_and_letterhead_leave_pdf_pages_clear() {
    let pdf = |header: &str| {
        Document::open(&two_pages(header))
            .unwrap()
            .export_pdf(&betteroffice_docx::PdfOptions::default())
            .unwrap()
            .bytes
    };
    let plain = pdf("");
    for header in unpainted_headers() {
        assert!(pdf(&header) == plain, "{header}");
    }
}

#[test]
fn only_the_later_visible_mark_reaches_both_layout_paths() {
    let limits = ParseLimits {
        max_paragraphs: 100,
        ..Default::default()
    };
    for first in unpainted_headers() {
        for later in [String::new(), watermark("FINAL", 0)] {
            let bytes = two_pages(&format!("{first}{later}"));
            let expected = (!later.is_empty()).then(|| "FINAL".to_owned());
            for document in [
                Document::open(&bytes).unwrap(),
                Document::open_with_limits(&bytes, &limits).unwrap(),
            ] {
                assert_eq!(painted(&document), [expected.clone(), expected.clone()]);
            }
        }
    }
}

#[test]
fn unused_header_does_not_request_its_watermark_font() {
    let body = format!("{PAGES}<w:sectPr>{DEFAULT}{SIZE}</w:sectPr>");
    let bytes = package(&body, &["", &watermark("UNUSED", 0)]);
    let document = Document::open(&bytes).unwrap();
    let fonts = document.fonts_used().unwrap();
    assert!(!fonts.iter().any(|need| need.family == "Arial"));
}

#[test]
fn a_watermark_on_two_pages_is_one_run_of_its_font() {
    let document = Document::open(&two_pages(&watermark("DRAFT", 0))).unwrap();
    let fonts: Vec<Value> = document
        .with_render_layout::<_, _, Error>(
            |layout| {
                let json = layout.engine.layout_font_requirements_json(layout.request);
                Ok(Some(serde_json::from_str(&json.unwrap()).unwrap()))
            },
            |fonts, _| Ok(fonts),
        )
        .unwrap();
    let arial = fonts.iter().find(|font| font["family"] == "Arial").unwrap();
    assert_eq!(arial["runs"], 1);
}

#[cfg(feature = "pdf")]
#[test]
fn default_header_paints_both_pdf_pages() {
    let draft = Document::open(&two_pages(&watermark("DRAFT", 0))).unwrap();
    let options = betteroffice_docx::PdfOptions::default();
    let (pdf, pages, ..) = draft.pdf_agreement_data(&options).unwrap();
    assert!(draft.export_pdf(&options).unwrap().bytes == pdf);
    assert_eq!(pages.len(), 2);
    for (text, ink) in pages {
        assert!(text.lines().any(|line| line == "DRAFT"), "{text}");
        assert!(
            ink.iter()
                .any(|&[_, top, _, bottom, _]| top < 396 && bottom > 396)
        );
    }
}

#[test]
fn each_section_paints_its_own_header_watermark() {
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr>{DEFAULT}{SIZE}</w:sectPr></w:pPr>
            <w:r><w:t>One</w:t></w:r></w:p>
        <w:p><w:r><w:t>Two</w:t></w:r></w:p>
        <w:sectPr><w:headerReference w:type="default" r:id="h2"/>
            <w:type w:val="nextPage"/>{SIZE}</w:sectPr>"#
    );
    let bytes = package(&body, &[&watermark("FIRST", 0), &watermark("SECOND", 0)]);
    let document = Document::open(&bytes).unwrap();
    assert_eq!(
        painted(&document),
        [Some("FIRST".to_owned()), Some("SECOND".to_owned())]
    );
}

#[test]
fn first_page_header_without_a_watermark_stays_clear() {
    let body = format!(
        r#"{PAGES}<w:sectPr>{DEFAULT}<w:headerReference w:type="first" r:id="h2"/>
            {SIZE}<w:titlePg/></w:sectPr>"#
    );
    let bytes = package(&body, &[&watermark("DRAFT", 315), ""]);
    let document = Document::open(&bytes).unwrap();
    assert_eq!(painted(&document), [None, Some("DRAFT".to_owned())]);
}

#[test]
fn diagonal_and_level_watermarks_both_draw_and_differ() {
    let image = |header: &str| png(&Document::open(&two_pages(header)).unwrap(), 0);
    let plain = image("");
    let level = image(&watermark("DRAFT", 0));
    let diagonal = image(&watermark("DRAFT", 315));
    assert!(level != plain && diagonal != plain && level != diagonal);
}

#[cfg(feature = "fonts-intl")]
#[test]
fn hebrew_and_arabic_watermarks_request_their_scripts_and_draw() {
    let plain = png(&Document::open(&two_pages("")).unwrap(), 0);
    for (text, script) in [("טיוטה", "hebrew"), ("مسودة", "arabic")] {
        let document = Document::open(&two_pages(&watermark(text, 0))).unwrap();
        let fonts = document.fonts_used().unwrap();
        assert!(fonts.iter().any(|need| {
            need.family == "Arial" && need.scripts.iter().any(|name| name == script)
        }));
        assert!(png(&document, 0) != plain, "{text}");
    }
}

#[test]
fn layout_request_only_adds_the_watermark_and_its_font_when_present() {
    let request = |document: Document| -> Value {
        document
            .with_render_layout::<_, _, Error>(
                |layout| Ok(Some(serde_json::from_str(layout.request).unwrap())),
                |request, _| Ok(request),
            )
            .unwrap()
    };
    let limits = ParseLimits {
        max_paragraphs: 100,
        ..Default::default()
    };
    for header in [String::new(), watermark("DRAFT", 315)] {
        let bytes = two_pages(&header);
        let model = request(Document::open(&bytes).unwrap());
        let saved = request(Document::open_with_limits(&bytes, &limits).unwrap());
        assert_eq!(model, saved);
        let marks = model["regions"].get("headerWatermarks");
        let chain = &model["measurement"]["fontChains"]["arial|0|0"];
        assert_eq!(marks.is_some(), !header.is_empty());
        assert_eq!(chain.is_array(), !header.is_empty());
    }
}

#[test]
fn collaborative_insert_keeps_the_watermark_on_the_unedited_page() {
    let source = two_pages(&watermark("DRAFT", 315));
    let mut document = Document::open_collaborative(&source, 7).unwrap();
    let before = png(&document, 1);
    let request = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "insertText",
            "target": {"kind": "paragraph", "story": "body", "paraId": "11111111"},
            "at": "end",
            "text": "x"
        }]
    });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    assert!(document.apply_edits(&request).unwrap().unwrap().applied);
    let after = png(&document, 1);
    assert!(after != png(&Document::open(&two_pages("")).unwrap(), 1));
    assert!(after == before);
}
