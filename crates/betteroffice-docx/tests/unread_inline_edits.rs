//! What a simple field holds and its text does not show stays when text is added to its line.

use betteroffice_docx::{Document, EditRequest};
use serde_json::json;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
);
const LINE: &str = "1A000001";

fn text(shown: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{shown}</w:t></w:r>"#)
}

fn package(content: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            concat!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                r#"<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
            )
            .to_owned(),
        ),
        (
            "_rels/.rels",
            concat!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#
            )
            .to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document {NS}><w:body><w:p w14:paraId="{LINE}">{content}</w:p><w:sectPr/></w:body></w:document>"#
            ),
        ),
    ]
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_simple_field_keeps_what_it_holds_when_text_is_added_to_its_line() {
    for held in [
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
        r#"<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:r><w:t>held</w:t></w:r></w:sdtContent></w:sdt>"#,
        r#"<w:hyperlink w:anchor="plan"><w:r><w:t>held</w:t></w:r></w:hyperlink>"#,
    ] {
        let field = format!(
            r#"<w:fldSimple w:instr=" REF plan ">{}{held}</w:fldSimple>"#,
            text("look ")
        );
        let package = package(&(text("See ") + &field + &text(" now")));
        for mut document in [
            Document::open(&package).unwrap(),
            Document::open_collaborative(&package, 7).unwrap(),
        ] {
            let request = json!({
                "expectVersion": document.version().as_str(),
                "steps": [{
                    "op": "insertText",
                    "target": { "kind": "paragraph", "story": "body", "paraId": LINE },
                    "at": "end",
                    "text": ", soon",
                }],
            });
            let request = EditRequest::from_json(&request.to_string());
            let applied = document.apply_edits(&request.unwrap().unwrap()).unwrap();
            assert!(applied.unwrap().applied);
            let parts = ooxml_opc::unzip_parts(&document.save().unwrap()).unwrap();
            let main = parts
                .into_iter()
                .find(|(path, _)| path == "word/document.xml");
            let xml = String::from_utf8(main.unwrap().1).unwrap();
            assert!(xml.contains(&field), "{held} in {xml}");
            assert!(xml.contains(", soon"), "{xml}");
        }
    }
}
