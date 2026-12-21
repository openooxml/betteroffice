use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{EditCtx, EngineSession, FormatPolicy, Position, RunInheritance, seed_from_docx};
use serde_json::{Value, json};
use yrs::Any;

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

fn open(bytes: &[u8]) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.open_docx(bytes, true, None, None).unwrap();
    session
}

fn package(bytes: &[u8]) -> Value {
    let parsed = docx_parse::parse_docx_s9_wire(bytes, Default::default()).unwrap();
    serde_json::to_value(parsed.document.package).unwrap()
}

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");

fn request(package: &Value, font: u32) -> Value {
    let mut request = docx_edit::layout_request::region_layout_request(package, 0.0);
    request["measurement"] = docx_edit::layout_request::measurement(package);
    request["measurement"]["fontChains"] = json!({"calibri|0|0": [font]});
    request
}

fn assert_incremental(engine: &EngineSession, request: &str) {
    engine
        .layout_document_with_regions_retained_json(request)
        .unwrap();
    engine
        .doc()
        .insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 2),
            "edited ",
            FormatPolicy::Inherit,
        )
        .unwrap();
    let before = engine.stats().incremental_pagination_calls;
    let incremental = engine
        .layout_document_with_regions_retained_json(request)
        .unwrap();
    assert_eq!(engine.stats().incremental_pagination_calls, before + 1);
    let fresh = EngineSession::new(76603);
    fresh
        .doc()
        .apply_update_v1(&engine.doc().encode_state_as_update_v1())
        .unwrap();
    assert_eq!(
        incremental,
        fresh
            .layout_document_with_regions_retained_json(request)
            .unwrap()
    );
}

#[test]
fn missing_paragraph_defaults_resolve_to_word_spacing() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(CARLITO).unwrap();
    let cases: Vec<Value> =
        serde_json::from_str(include_str!("fixtures/paragraph-defaults/cases.json")).unwrap();
    let body: String = (1..=64)
        .map(|id| fixture::para(&format!("{id:08X}"), &fixture::run("Body")))
        .collect();
    for present in [false, true] {
        for case in &cases {
            let mut source = fixture::Package::new(&body);
            if present {
                source = source.styles(&format!(
                    r#"<w:styles {} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">{}</w:styles>"#,
                    fixture::NS,
                    case["xml"].as_str().unwrap()
                ));
            }
            let bytes = source.bytes();
            let parsed = package(&bytes);
            let expected = if present { case } else { &cases[0] };
            let after = expected["after"].as_f64();
            let line = expected["line"].as_f64();
            let rule = line.map(|_| "auto");
            let check = |props: &Value| {
                assert_eq!(props["spaceAfter"].as_f64(), after, "{case}");
                assert_eq!(props["lineSpacing"].as_f64(), line, "{case}");
                assert_eq!(props["lineSpacingRule"].as_str(), rule, "{case}");
            };
            if present {
                let defaults = &parsed["styles"]["docDefaults"];
                check(&defaults["pPr"]);
                if line.is_none() {
                    assert_eq!(defaults, &json!({}));
                }
            } else {
                assert!(parsed.get("styles").is_none());
            }
            let projection = docx_parse::parse_docx_s3_projection(&bytes).unwrap();
            assert_eq!(json!(projection.styles), parsed["styles"]);
            let mut resolver = RunInheritance::new(parsed.get("styles"));
            check(&resolver.paragraph_formatting(None, None).unwrap_or_default());
            let engine = EngineSession::new(76601);
            seed_from_docx(engine.doc(), &bytes).unwrap();
            let props = &engine.doc().paragraphs("body").unwrap()[0].properties;
            assert_eq!(props.get("spaceAfter"), after.map(Any::Number).as_ref());
            assert_eq!(props.get("lineSpacing"), line.map(Any::Number).as_ref());
            assert_eq!(props.get("lineSpacingRule"), rule.map(Any::from).as_ref());
            let session = open(&bytes);
            let paragraphs: Value =
                serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
            check(&paragraphs[0]["properties"]);
            if line.is_none() {
                let request = request(&parsed, session.register_measure_font(CARLITO).unwrap());
                let saved = session.save_docx(&SessionSaveOptions::default()).unwrap();
                assert_eq!(saved.bytes, bytes);
                let layout = session
                    .layout_document_with_regions_json(&request.to_string())
                    .unwrap();
                let layout: Value = serde_json::from_str(&layout).unwrap();
                let fragments = &layout["layout"]["pages"][0]["fragments"];
                let pitch =
                    fragments[1]["y"].as_f64().unwrap() - fragments[0]["y"].as_f64().unwrap();
                assert!((pitch - fragments[0]["height"].as_f64().unwrap()).abs() < 1e-6);
            }
            assert_incremental(&engine, &request(&parsed, font).to_string());
            let id = paragraphs[0]["paraId"].as_str().unwrap();
            session
                .insert_text("body", id, 2, "edited ", None, None)
                .unwrap();
            let saved = session.save_docx(&SessionSaveOptions::default()).unwrap();
            let parts: BTreeMap<_, _> = ooxml_opc::unzip_parts(&saved.bytes)
                .unwrap()
                .into_iter()
                .collect();
            let original: BTreeMap<_, _> = source.parts().into_iter().collect();
            assert_eq!(parts.get("word/styles.xml"), original.get("word/styles.xml"));
            let xml = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
            assert!(!xml.contains("<w:spacing"));
            let reopened = open(&saved.bytes);
            let paragraphs: Value =
                serde_json::from_str(&reopened.paragraphs("body").unwrap()).unwrap();
            check(&paragraphs[0]["properties"]);
        }
    }
}

fn word_fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!(
        "{}/tests/fixtures/paragraph-defaults/{name}.docx",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap()
}

#[test]
fn paragraph_spacing_preserves_layout_font_and_style_defaults() {
    let body = fixture::para("00000001", &fixture::run("Body"));
    for present in [false, true] {
        let mut source = fixture::Package::new(&body);
        if present {
            source = source.styles(&format!(
                r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/></w:styles>"#,
                fixture::NS
            ));
        }
        let bytes = source.bytes();
        let parsed = package(&bytes);
        let input = docx_edit::layout_request::region_layout_request(&parsed, 0.0);
        let env = &input["renderEnv"];
        if present {
            assert_eq!(env["docDefaultFontSize"], 10);
            assert_eq!(env["paragraphStyleFontSizes"], json!({"Normal": 10}));
            assert_eq!(env["defaultParagraphStyleId"], "Normal");
        } else {
            assert!(env.get("docDefaultFontSize").is_none());
            assert!(env.get("paragraphStyleFontSizes").is_none());
            assert!(env.get("defaultParagraphStyleId").is_none());
        }
        for key in [
            "docDefaultLanguage",
            "hyperlinkStyleFontSizes",
            "tableStyleCellMargins",
            "defaultTableStyleId",
        ] {
            assert!(env.get(key).is_none(), "{key}");
        }
        assert_eq!(
            docx_edit::layout_request::measurement(&parsed)["defaults"],
            json!({"fontSize": 11, "fontFamily": "Calibri"})
        );
        let session = open(&bytes);
        let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
        let props = &paragraphs[0]["properties"];
        assert_eq!(props["spaceAfter"].as_f64(), Some(160.0));
        assert_eq!(props["lineSpacing"].as_f64(), Some(278.0));
        assert_eq!(props["lineSpacingRule"], "auto");
    }
}

fn layout_request(session: &EditSessionCore, bytes: &[u8], word_template: bool) -> Value {
    let base = session.register_measure_font(CARLITO).unwrap();
    let font = session
        .register_substitute_measure_font(base, "Calibri")
        .unwrap();
    let parsed = package(bytes);
    let mut input = request(&parsed, font);
    if word_template && parsed["styles"]["docDefaults"]["rPr"]["fontSize"].is_null() {
        input["renderEnv"]["docDefaultFontSize"] = json!(11);
        input["renderEnv"]["paragraphStyleFontSizes"] = json!({"Normal": 11});
    }
    input
}

#[test]
fn nostyles_keeps_the_unsized_text_height() {
    let bytes = word_fixture("nostyles");
    let session = open(&bytes);
    let mut input = layout_request(&session, &bytes, false);
    assert!(input["renderEnv"].get("docDefaultFontSize").is_none());
    let first_line = |input: &Value| {
        let layout = session
            .layout_document_with_regions_json(&input.to_string())
            .unwrap();
        let output: Value = serde_json::from_str(&layout).unwrap();
        let measured = &output["measured"][0];
        assert_eq!(measured["block"]["runs"][0]["fontSize"], 10.0);
        measured["measure"]["lines"][0]["lineHeight"]
            .as_f64()
            .unwrap()
    };
    let height = first_line(&input);
    input["renderEnv"]["docDefaultFontSize"] = json!(10);
    assert_eq!(height, first_line(&input));
}

fn page_starts(session: &EditSessionCore, bytes: &[u8], word_template: bool) -> Vec<usize> {
    let input = layout_request(session, bytes, word_template);
    let output = session
        .layout_document_with_regions_json(&input.to_string())
        .unwrap();
    let output: Value = serde_json::from_str(&output).unwrap();
    let mut next = 1;
    let mut starts = Vec::new();
    for page in output["layout"]["pages"].as_array().unwrap() {
        starts.push(next);
        next += page["fragments"].as_array().unwrap().len();
    }
    assert_eq!(next, 81);
    starts
}

#[test]
fn page_two_starts_at_words_paragraph() {
    let expected: BTreeMap<String, usize> =
        serde_json::from_str(include_str!("fixtures/paragraph-defaults/page-two.json")).unwrap();
    let no_spacing = expected["control"];
    let calibri_11 = expected["nopprdefault"];
    for (name, word) in expected {
        let bytes = word_fixture(&name);
        let actual = page_starts(&open(&bytes), &bytes, true)[1];
        let main = match name.as_str() {
            "emptydd" | "nodocdefaults" | "nostyles" => no_spacing,
            "nodefaultstyle" => {
                let mut parts = ooxml_opc::unzip_parts(&word_fixture("control")).unwrap();
                let (_, styles) = parts
                    .iter_mut()
                    .find(|(path, _)| path == "word/styles.xml")
                    .unwrap();
                *styles = std::str::from_utf8(styles)
                    .unwrap()
                    .replace(r#"w:after="0""#, r#"w:after="160""#)
                    .replace(r#"w:line="240""#, r#"w:line="259""#)
                    .into_bytes();
                let baseline = ooxml_opc::rezip_parts(&parts).unwrap();
                page_starts(&open(&baseline), &baseline, true)[1]
            }
            _ => {
                assert_eq!(actual, word, "{name}");
                continue;
            }
        };
        assert_eq!(actual, calibri_11, "{name} with Calibri 11");
        assert!(actual.abs_diff(word) <= 1, "{name}: {actual} vs {word}");
        assert!(actual.abs_diff(word) <= main.abs_diff(word), "{name}");
    }
}

#[test]
fn setting_style_language_preserves_every_page_start() {
    let bytes = word_fixture("nodocdefaults");
    let session = open(&bytes);
    let pages = |session: &EditSessionCore, bytes: &[u8]| {
        [false, true].map(|template| page_starts(session, bytes, template))
    };
    let before = pages(&session, &bytes);
    assert_eq!(before[1][1], 28);
    assert!(
        session
            .set_style_language(None, r#"{"lang":"de-DE"}"#)
            .unwrap()
    );
    assert_eq!(pages(&session, &bytes), before);
    assert!(matches!(
        session.save_docx(&SessionSaveOptions::default()),
        Err(SessionSaveError::Unsupported(Unsupported::StyleLanguages))
    ));
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, styles) = parts
        .iter_mut()
        .find(|(path, _)| path == "word/styles.xml")
        .unwrap();
    let xml = session
        .patch_style_languages_xml(std::str::from_utf8(styles).unwrap())
        .unwrap();
    assert!(xml.contains("docDefaults") && xml.contains("de-DE"));
    assert!(!xml.contains("pPrDefault") && !xml.contains("<w:spacing"));
    *styles = xml.into_bytes();
    let saved = ooxml_opc::rezip_parts(&parts).unwrap();
    assert_eq!(pages(&open(&saved), &saved), before);
}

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
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let serif = docx_layout::register_measure_font_bytes(SERIF).unwrap();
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
        let bytes = word_fixture(name);
        pitch(|text| layout_baseline(&bytes, text))
    };
    let expected = pitch(|text| word_baseline(&word, "absent", text))
        - pitch(|text| word_baseline(&word, "empty", text));
    let grown = engine("absent") - engine("empty");
    assert!((grown - expected).abs() < 0.5, "{grown} vs {expected}");
}
