#![cfg(all(feature = "raster", feature = "fonts-latin"))]

mod common;

use betteroffice_docx::{Document, PngTarget, RenderOptions};
use common::{W, parts_of};

const MARK: &[u8] = "\u{200e}".as_bytes();

/// One list item in Arial, its label `label` hanging or in the line.
fn list(label: &str, hanging: bool) -> Vec<u8> {
    let font = r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/></w:rPr>"#;
    let indent = if hanging { 1440 } else { 0 };
    let types = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{types}.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="{types}.numbering+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="{relationships}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="numbering" Type="{relationships}/numbering" Target="numbering.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="{W}"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r>{font}<w:t>Item</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="6000" w:h="3000"/><w:pgMar w:top="600" w:right="600" w:bottom="600" w:left="600"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/numbering.xml",
            format!(
                r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="{label}"/><w:pPr><w:ind w:left="{indent}" w:hanging="{indent}"/></w:pPr>{font}</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ),
        ),
    ];
    ooxml_opc::rezip_parts(&parts.map(|(path, xml)| (path.to_owned(), xml.into_bytes()))).unwrap()
}

/// The columns of the label's ink, from the page margin on.
fn label_columns(label: &str, hanging: bool) -> Vec<Vec<u8>> {
    let document = Document::open(&list(label, hanging)).unwrap();
    let options = RenderOptions {
        scale: 2.0,
        ..Default::default()
    };
    let png = document
        .render_png(PngTarget { page: 0 }, &options)
        .unwrap();
    let mut reader = png::Decoder::new(std::io::Cursor::new(png.bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let width = reader.next_frame(&mut pixels).unwrap().line_size;
    let mut columns: Vec<Vec<u8>> = (80..170)
        .map(|x| pixels.chunks_exact(width).map(|row| row[x * 4]).collect())
        .collect();
    let blank = |column: &Vec<u8>| column.iter().all(|&value| value == 255);
    let end = columns.iter().rposition(|column| !blank(column)).unwrap();
    columns.truncate(end + 1);
    columns
}

#[test]
fn a_picture_shows_the_number_to_the_right_of_hebrew_letters() {
    let letters = label_columns("אבג", true);
    let number = label_columns("%1", true);
    let label = label_columns("אבג%1", true);
    assert!(label.len() > letters.len());
    let solid = letters.len() - 2;
    assert_eq!(label[..solid], letters[..solid]);
    assert_ne!(label[..number.len()], number[..]);
}

#[test]
fn the_mark_of_a_label_never_leaves_the_layout() {
    for hanging in [true, false] {
        let mut document = Document::open_collaborative(&list("אבג %1.2)", hanging), 7).unwrap();
        document.replace_paragraph_text_at(0, "Changed").unwrap();
        let pages = document.read_pages(0, None).unwrap();
        let page = &pages.pages[0];
        assert_eq!(page.paragraphs[0].marker.as_deref(), Some("אבג 1.2)"));
        assert_eq!(page.text, "אבג 1.2) Changed");

        let holds_mark = |bytes: &[u8]| bytes.windows(MARK.len()).any(|part| part == MARK);
        assert!(!holds_mark(&document.encode_state_as_update_v1().unwrap()));
        for (path, bytes) in parts_of(&document.save().unwrap()) {
            assert!(!holds_mark(&bytes), "{path}");
        }
    }
}

#[test]
fn a_direction_mark_of_the_file_stays_in_its_label() {
    for hanging in [true, false] {
        let document = Document::open(&list("א\u{200e}%1", hanging)).unwrap();
        let pages = document.read_pages(0, None).unwrap();
        let page = &pages.pages[0];
        assert_eq!(page.paragraphs[0].marker.as_deref(), Some("א\u{200e}1"));
        assert_eq!(page.text, "א\u{200e}1 Item");
    }
}
