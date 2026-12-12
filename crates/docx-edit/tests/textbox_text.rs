//! Text-box text lays out as Word's does: through its paragraph and character styles,
//! and inset by half the box's outline.

use docx_edit::{EngineSession, seed_from_docx};
use serde_json::{Value, json};

const SERIF: &[u8] = include_bytes!("../../../packages/fonts/assets/LiberationSerif-Regular.ttf");
const SANS: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const NOTO_SANS_SC: &[u8] =
    include_bytes!("../../../packages/fonts-cjk/assets/NotoSansSC-Regular.otf.zst");
const PT_PER_PX: f64 = 0.75;

fn collect_lines(primitive: &Value, lines: &mut Vec<(String, f64)>) {
    if primitive["kind"].as_str() == Some("text") {
        let text: String = primitive["text"]
            .as_str()
            .unwrap_or_default()
            .split_whitespace()
            .collect();
        if !text.is_empty() {
            let y = primitive["baselineY"].as_f64().unwrap() * PT_PER_PX;
            if let Some(existing) = lines.iter_mut().find(|(_, ey)| (*ey - y).abs() < 0.01) {
                existing.0.push_str(&text);
            } else {
                lines.push((text, y));
            }
        }
        return;
    }
    for child in primitive["children"].as_array().into_iter().flatten() {
        collect_lines(child, lines);
    }
}

fn layout_texts(bytes: &[u8]) -> Vec<String> {
    let serif = docx_layout::register_measure_font(SERIF).unwrap();
    let sans = docx_layout::register_measure_font(SANS).unwrap();
    let cjk = betteroffice_fonts::decode(NOTO_SANS_SC, None, 64 << 20).unwrap();
    let cjk = docx_layout::register_measure_font(&cjk).unwrap();
    let package = docx_parse::parse_docx_s9_wire(bytes, Default::default())
        .unwrap()
        .document
        .package;
    let engine = EngineSession::new(76600);
    seed_from_docx(engine.doc(), bytes).unwrap();
    let mut request = docx_edit::layout_request::region_layout_request(
        &serde_json::to_value(&package).unwrap(),
        0.0,
    );
    let mut chains = serde_json::Map::new();
    for (family, chain) in [
        ("times new roman", vec![serif, cjk]),
        ("arial", vec![sans, cjk]),
        ("宋体", vec![cjk]),
        ("simsun", vec![cjk]),
    ] {
        for style in ["0|0", "1|0"] {
            chains.insert(format!("{family}|{style}"), json!(chain));
        }
    }
    request["measurement"] = json!({
        "fontChains": chains,
        "defaults": {"fontFamily": "Times New Roman", "fontSize": 12},
        "authoritativeShaping": true
    });
    let layout = engine
        .layout_document_with_regions_json(&request.to_string())
        .unwrap();
    let display: Value =
        serde_json::from_str(&engine.build_display_list_json(&layout).unwrap()).unwrap();
    let mut lines = Vec::new();
    for primitive in display["pages"][0]["primitives"]
        .as_array()
        .into_iter()
        .flatten()
    {
        collect_lines(primitive, &mut lines);
    }
    lines.sort_by(|a, b| a.1.total_cmp(&b.1));
    lines.into_iter().map(|(text, _)| text).collect()
}

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!(
        "{}/tests/fixtures/textbox-text/{name}.docx",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap()
}

fn word_texts(name: &str) -> Vec<String> {
    let word: Value =
        serde_json::from_str(include_str!("fixtures/textbox-text/word.json")).unwrap();
    word[name][0]["lines"]
        .as_array()
        .unwrap()
        .iter()
        .map(|line| line["text"].as_str().unwrap().to_owned())
        .collect()
}

/// The lines break where Word's do; Noto Sans SC stands in for SimSun, so baselines differ.
fn assert_lines_match(name: &str) {
    assert_eq!(layout_texts(&fixture(name)), word_texts(name), "{name}");
}

#[test]
fn text_box_paragraphs_take_their_styles() {
    assert_lines_match("styles");
}

#[test]
fn text_box_text_clears_half_the_outline() {
    assert_lines_match("outline");
}
