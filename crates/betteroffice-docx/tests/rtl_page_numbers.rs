#![cfg(all(feature = "raster", feature = "fonts-latin"))]

mod common;

use betteroffice_docx::{Document, PngTarget, RenderOptions};
use common::W;

const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A right-to-left paragraph of `word` and then `number`.
fn paragraph(word: &str, number: &str) -> String {
    let font = r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>"#;
    let word = if word.is_empty() {
        String::new()
    } else {
        format!(
            r#"<w:r><w:rPr>{font}<w:rtl/></w:rPr><w:t xml:space="preserve">{word} </w:t></w:r>"#
        )
    };
    let number = number.replace("<w:r>", &format!("<w:r><w:rPr>{font}</w:rPr>"));
    format!("<w:p><w:pPr><w:bidi/></w:pPr>{word}{number}</w:p>")
}

/// The picture of page 12, with `number` in its header, footer, body and an entry of a table of
/// contents.
fn page_twelve(word: &str, number: &str, contents: &str) -> Vec<u8> {
    let types = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let (line, entry) = (paragraph(word, number), paragraph(word, contents));
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{types}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="{types}.header+xml"/><Override PartName="/word/footer1.xml" ContentType="{types}.footer+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="header" Type="{R}/header" Target="header1.xml"/><Relationship Id="footer" Type="{R}/footer" Target="footer1.xml"/></Relationships>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(r#"<w:hdr xmlns:w="{W}">{line}</w:hdr>"#),
        ),
        (
            "word/footer1.xml",
            format!(r#"<w:ftr xmlns:w="{W}">{line}</w:ftr>"#),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{line}{entry}<w:sectPr><w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/><w:pgSz w:w="6000" w:h="4000"/><w:pgMar w:top="900" w:right="600" w:bottom="900" w:left="600" w:header="300" w:footer="300"/><w:pgNumType w:start="12"/></w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    let bytes =
        ooxml_opc::rezip_parts(&parts.map(|(path, xml)| (path.to_owned(), xml.into_bytes())))
            .unwrap();
    Document::open(&bytes)
        .unwrap()
        .render_png(PngTarget { page: 0 }, &RenderOptions::default())
        .unwrap()
        .bytes
}

#[test]
fn page_twelve_of_a_right_to_left_document_looks_as_if_typed() {
    let typed = "<w:r><w:t>12</w:t></w:r>";
    let page = r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>99</w:t></w:r></w:fldSimple>"#;
    let contents = concat!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF _Toc1 \h </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    );
    for word in ["", "עמוד", "صفحة"] {
        let expected = page_twelve(word, typed, typed);
        assert_ne!(
            expected,
            page_twelve(word, &typed.replace("12", "21"), typed)
        );
        assert!(page_twelve(word, page, typed) == expected, "field {word}");
        assert!(
            page_twelve(word, typed, contents) == expected,
            "contents {word}"
        );
    }
}
