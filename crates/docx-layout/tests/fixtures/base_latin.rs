use docx_layout::display_list::{DisplayList, build_display_list_value_from_resident_with_fonts};
use ooxml_text::FontStore;
use serde_json::{Value, json};

pub fn measured_document(fonts: &FontStore, ids: &[u32], text: &str, bold: bool) -> DisplayList {
    let block = json!({
        "kind": "paragraph", "id": 0,
        "runs": [{
            "kind": "text", "text": text, "fontFamily": "Missing",
            "fontSize": 11, "bold": bold, "pmStart": 1, "pmEnd": 1 + text.encode_utf16().count()
        }]
    });
    let key = format!("missing|{}|0", u8::from(bold));
    let chains = json!({(key): ids});
    measured_block(fonts, block, chains, 340)
}

pub fn justified_wrap(fonts: &mut FontStore) -> DisplayList {
    let bytes = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    let face = fonts.register_slice(bytes).unwrap();
    let block = json!({
        "kind": "paragraph", "id": 0, "attrs": {"alignment": "justify"},
        "runs": [{"kind": "text", "text": "a b WW", "fontFamily": "Face", "fontSize": 12,
                  "pmStart": 1, "pmEnd": 7, "underline": true, "highlight": "#FFFF00"}]
    });
    measured_block(fonts, block, json!({"face|0|0": [face.to_u32()]}), 36)
}

fn measured_block(fonts: &FontStore, block: Value, chains: Value, width: u32) -> DisplayList {
    let request = json!({
        "block": block, "maxWidth": width,
        "fontChains": chains, "authoritativeShaping": true,
        "defaults": {"fontFamily": "Missing", "fontSize": 11}
    });
    let extent: Value = serde_json::from_str(
        &ooxml_text::measure::measure_paragraph_json(fonts, &request.to_string()).unwrap(),
    )
    .unwrap();
    let mut input = serde_json::from_value(json!({
        "measured": [{"block": block, "measure": extent}],
        "options": {
            "pageSize": {"w": width + 20, "h": 200},
            "margins": {"top": 10, "right": 10, "bottom": 10, "left": 10}, "pageGap": 0
        },
    }))
    .unwrap();
    let layout = docx_layout::compute_layout_input(&mut input).unwrap();
    build_display_list_value_from_resident_with_fonts(
        &input,
        &layout,
        &json!({"fontChains": chains}).to_string(),
        fonts,
    )
    .unwrap()
}
