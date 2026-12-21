use betteroffice_docx::{Document, DocumentModel, EditRequest, Paragraph};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
);
const EDITED: &str = r#"<w:p w14:paraId="1A000001"><w:r><w:t>Edited</w:t></w:r></w:p>"#;
const UNTOUCHED: [&str; 11] = [
    r#"<w:p w14:paraId="1A00000B"><w:r><w:t>Plain</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000002"><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>after the break</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000003"><w:r><w:br w:type="page"/></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000004"><w:r><w:t>Tab</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>separated</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000005"><w:r><w:t>Page</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>"#,
    r#"<w:p w14:paraId="1A000006"><w:r><w:t>Field</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000009"><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr></w:pPr><w:r><w:t>Section end</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A00000A"><w:hyperlink r:id="rIdLink"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>"#,
    r#"<w:p w14:paraId="1A000007"><w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:t>Marked</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#,
    r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000040"><w:r><w:t>Cell</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:tab/></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    r#"<w:p w14:paraId="1A000008"><w:r><w:t>Note</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#,
];
const HEADER: &str = r#"<w:p w14:paraId="1A000050"><w:r><w:t>Head</w:t></w:r><w:r><w:tab/></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:br w:type="page"/></w:r></w:p>"#;
const NOTES: &str = r#"<w:footnote w:id="2"><w:p w14:paraId="1A000060"><w:r><w:footnoteRef/></w:r><w:r><w:t>Note</w:t></w:r><w:r><w:tab/></w:r></w:p></w:footnote>"#;

fn package() -> Vec<u8> {
    let body = [EDITED].into_iter().chain(UNTOUCHED).collect::<String>();
    let xml = |root: &str, inner: &str| {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{root} {NS}>{inner}</w:{root}>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            xml(
                "document",
                &format!(
                    r#"<w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>"#
                ),
            ),
        ),
        ("word/header1.xml", xml("hdr", HEADER)),
        ("word/footnotes.xml", xml("footnotes", NOTES)),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn request(document: &Document, steps: Value) -> EditRequest {
    let request = json!({ "expectVersion": document.version().as_str(), "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn append(para_id: &str, text: &str) -> Value {
    json!({
        "op": "insertText",
        "target": { "kind": "paragraph", "story": "body", "paraId": para_id },
        "at": "end",
        "text": text,
    })
}

fn apply(document: &mut Document, steps: Value) {
    let request = request(document, steps);
    assert!(document.apply_edits(&request).unwrap().unwrap().applied);
}

/// `paragraph` apart from its source ordinal, which counts the paragraphs of the package it
/// was parsed from, and from empty paragraph formatting, which the save writes as none.
fn comparable(paragraph: &Paragraph) -> Paragraph {
    let mut paragraph = paragraph.clone();
    paragraph.source_ordinal = None;
    if paragraph.formatting == Some(Default::default()) {
        paragraph.formatting = None;
    }
    paragraph
}

/// Asserts that `document` holds the model its saved bytes parse to, naming each part that
/// drifts. Source ordinals are left out: an inserted or removed paragraph renumbers the saved
/// package, while the model keeps the numbering its save plan addresses.
fn assert_model_is_saved(document: &Document) {
    let reopened = Document::open(&document.save().unwrap()).unwrap();
    let (model, saved): (&DocumentModel, &DocumentModel) = (document.model(), reopened.model());
    let mut drift = vec![];
    for (name, same) in [
        ("headers", model.headers == saved.headers),
        ("footers", model.footers == saved.footers),
        ("footnotes", model.footnotes == saved.footnotes),
        ("endnotes", model.endnotes == saved.endnotes),
        ("relationships", model.relationships == saved.relationships),
        ("numbering", model.numbering == saved.numbering),
        (
            "final section",
            model.body.final_section_properties == saved.body.final_section_properties,
        ),
        (
            "block count",
            model.body.content.len() == saved.body.content.len(),
        ),
        (
            "section count",
            model.body.sections.as_ref().map(Vec::len)
                == saved.body.sections.as_ref().map(Vec::len),
        ),
    ] {
        if !same {
            drift.push(name.to_owned());
        }
    }
    let (model_paragraphs, saved_paragraphs) = (document.paragraphs(), reopened.paragraphs());
    assert_eq!(model_paragraphs.len(), saved_paragraphs.len());
    for (index, (model, saved)) in model_paragraphs
        .into_iter()
        .zip(saved_paragraphs)
        .enumerate()
    {
        if comparable(model) != comparable(saved) {
            drift.push(format!("paragraph {index}"));
        }
    }
    assert_eq!(drift, Vec::<String>::new());
}

#[test]
fn the_model_after_a_session_edit_is_the_model_of_the_saved_bytes() {
    let mut document = Document::open(&package()).unwrap();
    apply(&mut document, json!([append("1A000001", " twice")]));
    assert_model_is_saved(&document);
}

#[test]
fn the_model_stays_the_saved_model_across_session_edits() {
    let mut document = Document::open(&package()).unwrap();
    apply(&mut document, json!([append("1A000001", " twice")]));
    apply(
        &mut document,
        json!([{
            "op": "insertParagraphs",
            "target": { "story": "body", "paraId": "1A000002" },
            "at": "end",
            "paragraphs": [{ "text": "Inserted" }],
        }]),
    );
    assert_model_is_saved(&document);
    apply(
        &mut document,
        json!([{
            "op": "replaceText",
            "target": { "kind": "paragraph", "story": "body", "paraId": "1A000001" },
            "text": "Edited",
        }]),
    );
    assert_model_is_saved(&document);
}

#[test]
fn a_session_edit_after_a_logged_edit_keeps_the_saved_model() {
    let mut document = Document::open(&package()).unwrap();
    document
        .replace_paragraph_text("1A00000B", "Plain replaced")
        .unwrap();
    apply(&mut document, json!([append("1A000001", " twice")]));
    assert_model_is_saved(&document);
}
