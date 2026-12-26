#![cfg(all(feature = "raster", feature = "fonts-latin"))]

mod common;

use betteroffice_docx::{Document, EditRequest};
use common::{W, W14, parts_of};
use docx_parse::styles::with_localized_normal_name;
use serde_json::json;

const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MIME: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// Twenty lines that fill two pages at the built-in Normal's 20 pt and one page at the localized 10 pt.
fn package() -> Vec<u8> {
    let body: String = (1..=20)
        .map(|line| {
            format!(r#"<w:p w14:paraId="{line:08X}"><w:r><w:t>Line {line}</w:t></w:r></w:p>"#)
        })
        .collect();
    let parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="{MIME}.styles+xml"/></Types>"#)),
        ("_rels/.rels", format!(r#"<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#)),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}"><w:body>{body}</w:body></w:document>"#)),
        ("word/styles.xml", format!(r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:name w:val="Normal"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Alternate"><w:name w:val="Normalny"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style></w:styles>"#)),
    ]
    .map(|(name, xml)| (name.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open_localized() -> Document {
    with_localized_normal_name("Normalny", || Document::open(&package())).unwrap()
}

fn pages(document: &Document) -> usize {
    document.read_pages(0, None).unwrap().page_count
}

#[test]
fn an_edited_document_keeps_the_name_it_was_opened_with() {
    let mut localized = open_localized();
    let mut plain = Document::open(&package()).unwrap();
    assert_eq!((pages(&localized), pages(&plain)), (1, 2));

    let mut fork = localized.fork();
    for document in [&mut localized, &mut plain, &mut fork] {
        document.replace_paragraph_text_at(0, "Edited").unwrap();
    }
    assert_eq!((pages(&localized), pages(&fork), pages(&plain)), (1, 1, 2));
    with_localized_normal_name("Normalny", || assert_eq!(pages(&plain), 2));
}

#[test]
fn a_later_edit_writes_the_size_the_localized_style_overrides() {
    let collaborative =
        with_localized_normal_name("Normalny", || Document::open_collaborative(&package(), 7));
    for mut document in [open_localized(), collaborative.unwrap()] {
        let request = json!({
            "expectVersion": document.version().as_str(),
            "steps": [{
                "op": "formatText",
                "target": { "kind": "paragraph", "story": "body", "paraId": "00000001" },
                "set": { "fontSizePt": 20 },
            }],
        });
        let request = EditRequest::from_json(&request.to_string())
            .unwrap()
            .unwrap();
        assert!(document.apply_edits(&request).unwrap().unwrap().applied);

        let parts = parts_of(&document.save().unwrap());
        let (_, xml) = parts
            .iter()
            .find(|(name, _)| name == "word/document.xml")
            .unwrap();
        let xml = std::str::from_utf8(xml).unwrap();
        assert!(xml.contains(r#"<w:sz w:val="40"/>"#), "{xml}");
        assert_eq!(xml.matches("<w:sz ").count(), 1, "{xml}");
    }
}
