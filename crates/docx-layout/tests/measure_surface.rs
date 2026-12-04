//! Native smoke test for the measurement surface exported from this crate:
//! the thread_local font registry wiring, not the measurement math (that is
//! covered in `ooxml-text`'s own suites). Only success paths run here — the
//! error paths construct `JsValue`s, which are wasm-only at runtime.

use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
use docx_layout::types::BlockExtent::Paragraph;
use docx_layout::types::LayoutBlock;
use docx_layout::{
    clear_measure_fonts, measure_paragraph_json, register_measure_font, with_measure_font_store,
};
use ooxml_text::FontStore;
use serde_json::json;

const FIXTURE: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

#[test]
fn register_measure_clear_round_trip() {
    let id = register_measure_font(FIXTURE).expect("fixture font registers");
    assert_eq!(id, 0);

    let input = serde_json::json!({
        "block": {
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0 0" }]
        },
        "maxWidth": 200.0,
        "fontChains": { "liberation sans|0|0": [id] },
        "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" }
    })
    .to_string();

    let out = measure_paragraph_json(&input).expect("simple paragraph measures");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["kind"], "paragraph");
    assert_eq!(v["lines"].as_array().unwrap().len(), 1);
    assert!(v["totalHeight"].as_f64().unwrap() > 0.0);

    // ids restart after clearing
    clear_measure_fonts();
    let id = register_measure_font(FIXTURE).expect("re-registers after clear");
    assert_eq!(id, 0);
}

#[test]
fn picture_bullet_follows_text_marker_raise() {
    let mut fonts = FontStore::new();
    let arial = fonts.register_slice(FIXTURE).unwrap();
    let symbol = fonts.register_named_substitute(arial, "Symbol").unwrap();
    let config = MeasurementConfig {
        font_chains: serde_json::from_value(json!({
            "arial|0|0": [arial.to_u32()], "symbol|0|0": [symbol.to_u32()]
        }))
        .unwrap(),
        defaults: json!({"fontFamily": "Arial", "fontSize": 10}),
        authoritative_shaping: true,
        ..Default::default()
    };
    let text = json!({
        "kind": "paragraph", "id": 0,
        "attrs": {
            "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
            "spacing": {"lineRule": "auto", "lineUnit": "multiplier", "line": 1.0}
        },
        "runs": [{"kind": "text", "text": "First"}]
    });
    let mut picture = text.clone();
    picture["attrs"]["leadingInlineBox"] = json!({"width": 8, "height": 7});
    let mut body = text.clone();
    body["attrs"]["listMarkerHidden"] = json!(true);
    let mut blocks: [LayoutBlock; 3] =
        serde_json::from_value(json!([picture, text, body])).unwrap();
    let extents =
        with_measure_font_store(&mut fonts, || measure_blocks(&mut blocks, 300.0, &config))
            .unwrap();
    let [Paragraph(picture), Paragraph(text), Paragraph(body)] = extents.as_slice() else {
        panic!("expected three paragraph extents");
    };
    let picture = &picture.lines[0];
    let text = &text.lines[0];
    let body = &body.lines[0];
    assert_eq!(picture.left_offset, Some(8.0));
    assert!(text.ascent > body.ascent);
    assert!(text.line_height > body.line_height);
    assert_eq!(picture.ascent, text.ascent);
    assert_eq!(picture.descent, text.descent);
    assert!((picture.line_height - text.line_height).abs() < 1e-5);
}
