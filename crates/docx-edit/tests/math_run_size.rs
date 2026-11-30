//! OMML inline math lowering, sizing, and fallback regression tests.

use docx_edit::{EngineSession, bridge::RenderEnv, seed_from_docx};
use serde_json::Value;

fn docx_bytes(body: &str) -> Vec<u8> {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/document.xml", format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>{body}<w:sectPr/></w:body></w:document>"#)),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(name, value)| (name.to_owned(), value.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

#[test]
fn an_equation_takes_its_run_size() {
    let body = r#"<w:p><m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="48"/></w:rPr><m:t>R</m:t></m:r></m:oMath></w:p>"#;
    let bytes = docx_bytes(body);
    let engine = EngineSession::new(76602);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let lowered: Value = serde_json::from_str(
        &engine
            .lower_story_json("body", &RenderEnv::default())
            .unwrap(),
    )
    .unwrap();
    let item = &lowered[0]["runs"][0]["inlineMath"]["items"][0];
    assert_eq!(item["kind"], "glyph", "{lowered}");
    assert_eq!(item["text"], "R", "{lowered}");
    let size_px = item["size"].as_f64().expect("glyph size in px");
    assert!(
        (size_px - 32.0).abs() < 1e-3,
        "expected 24pt (32px), got {size_px}px: {lowered}"
    );
}

#[test]
fn inline_fraction_lowers_glyphs_rule_and_baseline_depth() {
    let body = r#"<w:p><w:r><w:t>Before </w:t></w:r><m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath><w:r><w:t> after</w:t></w:r></w:p>"#;
    let bytes = docx_bytes(body);
    let engine = EngineSession::new(76603);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let lowered: Value = serde_json::from_str(
        &engine
            .lower_story_json("body", &RenderEnv::default())
            .unwrap(),
    )
    .unwrap();
    let math_run = &lowered[0]["runs"][1];
    assert!(math_run["baselineDepth"].as_f64().unwrap_or(0.0) > 0.0);
    let items = math_run["inlineMath"]["items"].as_array().unwrap();
    assert!(items.iter().any(|item| item["kind"] == "rule"), "{lowered}");
    assert!(
        items
            .iter()
            .any(|item| item["kind"] == "glyph" && item["text"] == "a"),
        "{lowered}"
    );
    assert!(
        items
            .iter()
            .any(|item| item["kind"] == "glyph" && item["text"] == "b"),
        "{lowered}"
    );
}

#[test]
fn deeply_nested_omml_falls_back_to_plain_text_without_crashing() {
    let mut omml = String::from("<m:oMath>");
    for _ in 0..80 {
        omml.push_str("<m:f><m:num>");
    }
    omml.push_str("<m:r><m:t>x</m:t></m:r>");
    for _ in 0..80 {
        omml.push_str("</m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f>");
    }
    omml.push_str("</m:oMath>");
    let body = format!("<w:p>{omml}</w:p>");
    let bytes = docx_bytes(&body);
    let engine = EngineSession::new(76604);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let lowered: Value = serde_json::from_str(
        &engine
            .lower_story_json("body", &RenderEnv::default())
            .unwrap(),
    )
    .unwrap();
    let run = &lowered[0]["runs"][0];
    assert!(run.get("inlineMath").is_none(), "{lowered}");
    assert!(run["text"].as_str().is_some_and(|text| text.contains('x')));
}

#[test]
fn oversized_equation_run_size_falls_back_without_panicking() {
    let body = r#"<w:p><m:oMath><m:r><w:rPr><w:sz w:val="2e38"/></w:rPr><m:t>MMMMMMMMMMMMMMMM</m:t></m:r></m:oMath></w:p>"#;
    let bytes = docx_bytes(body);
    let engine = EngineSession::new(76605);
    seed_from_docx(engine.doc(), &bytes).unwrap();
    let lowered: Value = serde_json::from_str(
        &engine
            .lower_story_json("body", &RenderEnv::default())
            .unwrap(),
    )
    .unwrap();
    let run = &lowered[0]["runs"][0];
    assert!(run.get("inlineMath").is_none(), "{lowered}");
    assert!(run["text"].as_str().is_some_and(|text| text.contains('M')));
}
