use betteroffice_docx::{Document, EditCtx, EditingDoc, OpenEntropy, SaveOptions, StoryRange};
use docx_edit::seed_from_docx;
use sha2::{Digest, Sha256};

const DATE: &str = "2026-01-02T03:04:05.000Z";
const SEED: u128 = 0x0123_4567_89ab_cdef_fedc_ba98_7654_3210;
const SESSION_SHA256: &str = "fd18e4096b6f41fa9629adda063ee82cf7ef19a43df54d11290663843da143ce";
const SAVE_SHA256: &str = "32c61c8ec6cfb0c2c9b733b4f3f7ed64645f14f9655636bfea98b2b47a16391b";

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

fn sha256(bytes: &[u8]) -> String {
    Sha256::digest(bytes)
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect()
}

fn document_text(bytes: &[u8]) -> String {
    let (_, xml) = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == "word/document.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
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
    assert!(!session.encode_state_as_update_v1().is_empty());
}

fn seeded_session(seed: u128) -> Vec<u8> {
    let session = EditingDoc::open_with(1, &package(), OpenEntropy::Seeded(seed)).unwrap();
    let ctx = EditCtx::local("Agent", DATE);
    session
        .replace_range(&ctx, StoryRange::new("body", 0, 5), "Howdy")
        .unwrap();
    session.encode_state_as_update_v1()
}

fn saved_document() -> Vec<u8> {
    let mut document = Document::open(&package()).unwrap();
    let context = EditCtx::local("Agent", DATE);
    document
        .replace_paragraph_text_at_with(0, "Goodbye DOCX", 1, &context)
        .unwrap();
    document
        .save_with_options(SaveOptions {
            now: DATE.to_owned(),
            ..SaveOptions::default()
        })
        .unwrap()
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_document_opens_edits_and_saves() {
    assert!(document_text(&saved_document()).contains("Goodbye DOCX"));
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_seeded_session_is_the_same_on_every_target() {
    let update = seeded_session(SEED);
    assert_eq!(update, seeded_session(SEED));
    assert_ne!(update, seeded_session(SEED + 1));
    assert_eq!(sha256(&update), SESSION_SHA256);
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_saved_document_is_the_same_on_every_target() {
    assert_eq!(sha256(&saved_document()), SAVE_SHA256);
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn ambient_openings_are_distinct_sessions() {
    let open = || EditingDoc::open_with(1, &package(), OpenEntropy::Ambient).unwrap();
    assert_ne!(open().session_id(), open().session_id());
}
