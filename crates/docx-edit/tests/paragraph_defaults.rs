//! Without a `w:pPrDefault`, Word spaces paragraphs 8pt apart at 1.15 lines; an empty
//! one means no spacing.

use docx_edit::{EngineSession, seed_from_docx};
use serde_json::{Value, json};

const SERIF: &[u8] = include_bytes!("../../../packages/fonts/assets/LiberationSerif-Regular.ttf");
const PT_PER_PX: f64 = 0.75;

fn collect_baselines(primitive: &Value, out: &mut Vec<(String, f64)>) {
    if primitive["kind"].as_str() == Some("text") {
        let text: String = primitive["text"]
            .as_str()
            .unwrap_or_default()
            .split_whitespace()
            .collect();
        if !text.is_empty() {
            let y = primitive["baselineY"].as_f64().unwrap() * PT_PER_PX;
            if let Some(existing) = out.iter_mut().find(|(_, ey)| (*ey - y).abs() < 0.01) {
                existing.0.push_str(&text);
            } else {
                out.push((text, y));
            }
        }
        return;
    }
    for child in primitive["children"].as_array().into_iter().flatten() {
        collect_baselines(child, out);
    }
}

fn layout_baseline(bytes: &[u8], target: &str) -> f64 {
    let serif = docx_layout::register_measure_font(SERIF).unwrap();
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
    for style in ["0|0", "1|0"] {
        chains.insert(format!("times new roman|{style}"), json!([serif]));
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
        collect_baselines(primitive, &mut lines);
    }
    lines
        .iter()
        .find(|(text, _)| text == target)
        .unwrap_or_else(|| panic!("no {target} line in {lines:?}"))
        .1
}

fn word_baseline(word: &Value, fixture: &str, text: &str) -> f64 {
    word[fixture][0]["lines"]
        .as_array()
        .unwrap()
        .iter()
        .find(|line| line["text"] == text)
        .unwrap_or_else(|| panic!("Word has no {text} on {fixture}"))["y"]
        .as_f64()
        .unwrap()
}

fn pitch(lines: impl Fn(&str) -> f64) -> f64 {
    lines("LINE2") - lines("LINE1")
}

#[test]
fn an_absent_paragraph_default_adds_words_spacing() {
    let word: Value =
        serde_json::from_str(include_str!("fixtures/paragraph-defaults/word.json")).unwrap();
    let engine = |name: &str| {
        let bytes = std::fs::read(format!(
            "{}/tests/fixtures/paragraph-defaults/{name}.docx",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap();
        pitch(|text| layout_baseline(&bytes, text))
    };
    let expected = pitch(|text| word_baseline(&word, "absent", text))
        - pitch(|text| word_baseline(&word, "empty", text));
    let grown = engine("absent") - engine("empty");
    assert!((grown - expected).abs() < 0.5, "{grown} vs {expected}");
}
