use docx_edit::{EngineSession, seed_from_docx};
use docx_layout::display_list::{DisplayList, Primitive};
use serde_json::{Value, json};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

#[test]
fn native_display_list_paints_inline_fraction() {
    let parts = [
        ("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.as_slice()),
        ("_rels/.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.as_slice()),
        ("word/document.xml", br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#.as_slice()),
    ];
    let bytes =
        ooxml_opc::rezip_parts_borrowed(&parts.map(|(name, xml)| (name.to_owned(), xml))).unwrap();
    let package = docx_parse::parse_docx_s9_wire(&bytes, Default::default())
        .unwrap()
        .document
        .package;
    let engine = EngineSession::new(76606);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let mut request = json!({
        "bodyStory": "body",
        "renderEnv": {},
        "regions": {"sections": [{"properties": package.document.final_section_properties}]},
        "measurement": {
            "fontChains": {},
            "defaults": {"fontFamily": "Calibri", "fontSize": 12},
            "authoritativeShaping": true
        }
    });
    let requirements = engine
        .layout_font_requirements_json(&request.to_string())
        .expect("query font requirements");
    let requirements: Vec<Value> = serde_json::from_str(&requirements).unwrap();
    assert!(
        requirements.iter().any(|requirement| {
            requirement["family"] == "Cambria Math" && requirement["italic"].as_bool() == Some(true)
        }),
        "missing italic Cambria Math requirement: {requirements:?}"
    );
    let font = docx_layout::register_measure_font(FONT).expect("register bundled font");
    for requirement in requirements {
        let key = requirement["key"].as_str().unwrap();
        request["measurement"]["fontChains"][key] = json!([font]);
    }
    let layout = engine
        .layout_document_with_regions_json(&request.to_string())
        .expect("lay out fraction with bundled font");
    let display = engine
        .build_display_list_json(&layout)
        .expect("paint fraction");
    let display: DisplayList = serde_json::from_str(&display).unwrap();
    for glyph in ["x", "2"] {
        assert!(
            display
                .pages
                .iter()
                .flat_map(|page| &page.primitives)
                .any(|primitive| matches!(primitive, Primitive::Text(run) if run.text == glyph))
        );
    }
    assert!(
        display
            .pages
            .iter()
            .flat_map(|page| &page.primitives)
            .any(|primitive| matches!(primitive, Primitive::Line(_)))
    );
}
