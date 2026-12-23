use betteroffice_docx::{
    Document, EditCtx, EditingDoc, SaveOptions, StoryRange, get_paragraph_text,
};
use docx_edit::seed_from_docx;

const DATE: &str = "2026-01-02T03:04:05.000Z";

fn package() -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        (
            "word/document.xml",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="11111111"><w:r><w:t>Hello DOCX</w:t></w:r></w:p><w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#,
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.as_bytes().to_vec()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn an_editing_session_opens_and_edits() {
    let session = EditingDoc::new(1);
    seed_from_docx(&session, &package()).unwrap();
    let ctx = EditCtx::local("Agent", DATE);
    session
        .replace_range(&ctx, StoryRange::new("body", 0, 5), "Howdy")
        .unwrap();
    assert_eq!(session.paragraphs("body").unwrap()[0].text, "Howdy DOCX");
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_document_opens_edits_and_saves() {
    let mut document = Document::open(&package()).unwrap();
    let context = EditCtx::local("Agent", DATE);
    document
        .replace_paragraph_text_at_with(0, "Goodbye DOCX", 1, &context)
        .unwrap();
    let saved = document
        .save_with_options(SaveOptions {
            now: DATE.to_owned(),
            ..SaveOptions::default()
        })
        .unwrap();
    let reopened = Document::open(&saved).unwrap();
    let paragraphs: Vec<_> = reopened
        .paragraphs()
        .into_iter()
        .map(get_paragraph_text)
        .collect();
    assert_eq!(paragraphs, ["Goodbye DOCX", "Second paragraph"]);
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn ambient_openings_are_distinct_sessions() {
    let bytes = package();
    let open = || {
        let session = EditingDoc::new(1);
        seed_from_docx(&session, &bytes).unwrap();
        session
    };
    assert_ne!(open().session_id(), open().session_id());
}
