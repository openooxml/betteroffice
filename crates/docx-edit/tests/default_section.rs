//! A package with no `w:sectPr` lays out on Word's default section (A4, 3.17cm sides, a
//! 312-twip line grid), and a `w:sectPr` without margins keeps Word's 3.17cm sides. Page
//! dimensions in `word.json` come from Word 16.114's PDF export.

use docx_edit::{EngineSession, seed_from_docx};
use serde_json::{Value, json};

const SERIF: &[u8] = include_bytes!("../../../packages/fonts/assets/LiberationSerif-Regular.ttf");
const PT_PER_PX: f64 = 0.75;

struct PageGeometry {
    width: f64,
    height: f64,
    left_x: f64,
}

fn layout_pages(bytes: &[u8]) -> (Value, Vec<PageGeometry>) {
    let serif = docx_layout::register_measure_font(SERIF).unwrap();
    let package = docx_parse::parse_docx_s9_wire(bytes, Default::default())
        .unwrap()
        .document
        .package;
    let package_json = serde_json::to_value(&package).unwrap();
    let engine = EngineSession::new(76600);
    seed_from_docx(engine.doc(), bytes).unwrap();
    let mut request = docx_edit::layout_request::region_layout_request(&package_json, 0.0);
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
    let layout_value: Value = serde_json::from_str(&layout).unwrap();
    let layout_pages = layout_value["layout"]["pages"].as_array().unwrap();
    let display: Value =
        serde_json::from_str(&engine.build_display_list_json(&layout).unwrap()).unwrap();
    let pages = display["pages"]
        .as_array()
        .unwrap()
        .iter()
        .zip(layout_pages)
        .map(|(page, layout_page)| {
            let mut lines: Vec<(f64, f64)> = page["primitives"]
                .as_array()
                .into_iter()
                .flatten()
                .filter(|p| p["kind"].as_str() == Some("text"))
                .map(|p| {
                    (
                        p["x"].as_f64().unwrap() * PT_PER_PX,
                        p["baselineY"].as_f64().unwrap() * PT_PER_PX,
                    )
                })
                .collect();
            lines.sort_by(|a, b| a.1.total_cmp(&b.1));
            let left_x = lines.first().map_or(0.0, |l| l.0);
            PageGeometry {
                width: layout_page["size"]["w"].as_f64().unwrap() * PT_PER_PX,
                height: layout_page["size"]["h"].as_f64().unwrap() * PT_PER_PX,
                left_x,
            }
        })
        .collect();
    (package_json, pages)
}

fn assert_geometry_matches_word(name: &str) -> (Value, Vec<PageGeometry>) {
    let word: Value =
        serde_json::from_str(include_str!("fixtures/default-section/word.json")).unwrap();
    let bytes = std::fs::read(format!(
        "{}/tests/fixtures/default-section/{name}.docx",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap();
    let (package, pages) = layout_pages(&bytes);
    assert_eq!(pages.len(), word[name].as_array().unwrap().len(), "{name}");
    assert!(
        (pages[0].width - word[name][0]["width"].as_f64().unwrap()).abs() < 0.3,
        "{name} page width: {} vs {}",
        pages[0].width,
        word[name][0]["width"]
    );
    assert!(
        (pages[0].height - word[name][0]["height"].as_f64().unwrap()).abs() < 0.3,
        "{name} page height: {} vs {}",
        pages[0].height,
        word[name][0]["height"]
    );
    assert!(
        (pages[0].left_x - 90.0).abs() < 0.3,
        "{name} left margin: expected 90 pt (3.17 cm), got {} pt",
        pages[0].left_x
    );
    (package, pages)
}

#[test]
fn no_sectpr_uses_word_defaults() {
    let (package, _) = assert_geometry_matches_word("no-sectpr");
    let props = &package["document"]["sections"][0]["properties"];
    assert_eq!(props["docGrid"]["type"].as_str(), Some("lines"));
    assert_eq!(props["docGrid"]["linePitch"].as_f64(), Some(312.0));
}

#[test]
fn empty_sectpr_keeps_letter_with_wide_sides() {
    assert_geometry_matches_word("empty-sectpr");
}

#[test]
fn sectpr_with_only_a_page_size_keeps_wide_sides() {
    assert_geometry_matches_word("pgsz-only");
}
