use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{EngineSession, seed_from_docx};
use docx_parse::namespaces::W;
use serde_json::{Value, json};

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

fn spacing(session: &EditSessionCore) -> Value {
    let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
    assert_eq!(paragraphs.as_array().unwrap().len(), 1);
    let props = &paragraphs[0]["properties"];
    json!([
        props["spaceAfter"].as_f64(),
        props["lineSpacing"].as_f64(),
        props["lineSpacingRule"]
    ])
}

#[test]
fn styles_part_lookup_in_s3_and_s9() {
    let body = fixture::para("00000001", &fixture::run("Body"));
    let styles = format!(
        "<w:styles {}><w:docDefaults><w:pPrDefault/></w:docDefaults></w:styles>",
        fixture::NS
    );
    let explicit = docx_parse::StyleDefinitions {
        doc_defaults: Some(docx_parse::DocDefaults::default()),
        ..Default::default()
    };
    let word = docx_parse::StyleDefinitions {
        doc_defaults: Some(docx_parse::DocDefaults {
            p_pr: Some(docx_parse::ParagraphFormatting {
                space_after: Some(160.0),
                line_spacing: Some(278.0),
                line_spacing_rule: Some("auto".to_owned()),
                ..Default::default()
            }),
            r_pr: None,
        }),
        ..Default::default()
    };
    let omitted = format!("<w:styles xmlns:w='{W}'/>");
    let xml = styles.as_str();
    for (name, xml, s3, s9) in [
        (
            "customStyles.xml",
            xml,
            Some(explicit.clone()),
            Some(explicit.clone()),
        ),
        (
            "customStyles.xml",
            omitted.as_str(),
            Some(word.clone()),
            Some(word.clone()),
        ),
        ("Styles.xml", xml, None, Some(explicit.clone())),
        ("Styles.xml", omitted.as_str(), None, Some(word.clone())),
        (
            "styles.xml",
            omitted.as_str(),
            Some(word.clone()),
            Some(word),
        ),
        ("styles.xml", "", Some(Default::default()), None),
        ("styles.xml", xml, Some(explicit.clone()), Some(explicit)),
    ] {
        let bytes = fixture::Package::new(&body)
            .part(name, "rIdStyles", "styles", "styles", xml)
            .bytes();
        let projection = docx_parse::parse_docx_s3_projection(&bytes).unwrap();
        let wire = docx_parse::parse_docx_s9_wire(&bytes, Default::default()).unwrap();
        assert_eq!(projection.styles, s3, "{name}");
        assert_eq!(wire.document.package.styles, s9, "{name}");
        let expected = if xml == omitted {
            json!([160.0, 278.0, "auto"])
        } else {
            json!([null, null, null])
        };
        assert_eq!(spacing(&open(&bytes)), expected, "{name}: {xml}");
    }
}

#[test]
fn inherited_spacing_stays_out_of_saved_parts() {
    let body = fixture::para("00000001", &fixture::run("Body"));
    let styles = format!("<w:styles {}/>", fixture::NS);
    let bytes = fixture::Package::new(&body).styles(&styles).bytes();
    let session = open(&bytes);
    let options = SessionSaveOptions::default();
    assert_eq!(session.save_docx(&options).unwrap().bytes, bytes);
    session
        .insert_text("body", "00000001", 2, "edited ", None, None)
        .unwrap();
    let saved = session.save_docx(&options).unwrap();
    let parts: BTreeMap<_, _> = ooxml_opc::unzip_parts(&saved.bytes)
        .unwrap()
        .into_iter()
        .collect();
    assert_eq!(parts["word/styles.xml"], styles.as_bytes());
    let xml = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
    assert!(xml.contains("edited "));
    assert!(!xml.contains("<w:spacing"));
    let reopened = open(&saved.bytes);
    let paragraphs: Value = serde_json::from_str(&reopened.paragraphs("body").unwrap()).unwrap();
    let props = &paragraphs[0]["properties"];
    assert_eq!(props["spaceAfter"].as_f64(), Some(160.0));
    assert_eq!(props["lineSpacing"].as_f64(), Some(278.0));
    assert_eq!(props["lineSpacingRule"], "auto");
}

fn word_fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!(
        "{}/tests/fixtures/paragraph-defaults/{name}.docx",
        env!("CARGO_MANIFEST_DIR")
    ))
    .unwrap()
}

#[test]
fn unlinked_styles_keep_the_layout_font_size() {
    for contents in [
        "",
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>",
        "<w:docDefaults><w:rPrDefault><w:rPr><w:shd/></w:rPr></w:rPrDefault></w:docDefaults>",
    ] {
        let xml = format!("<w:styles xmlns:w='{W}'>{contents}</w:styles>");
        let bytes = fixture::Package::new("<w:p/>")
            .part("styles.xml", "", "", "styles", &xml)
            .bytes();
        let input = docx_edit::layout_request::region_layout_request(&package(&bytes), 0.0);
        assert_eq!(input["renderEnv"]["docDefaultFontSize"], 10);
    }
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
fn page_two_matches_word_within_one_paragraph() {
    let expected: BTreeMap<String, usize> =
        serde_json::from_str(include_str!("fixtures/paragraph-defaults/page-two.json")).unwrap();
    assert_eq!(expected.len(), 9);
    for (name, &word) in &expected {
        let bytes = word_fixture(name);
        let actual = page_starts(&open(&bytes), &bytes, true)[1];
        match name.as_str() {
            "nostyles" | "emptydd" | "nodocdefaults" | "nodefaultstyle" => {
                assert_eq!(actual, 28, "{name}");
                assert!(actual.abs_diff(word) <= 1, "{name}: {actual} vs {word}");
            }
            _ => assert_eq!(actual, word, "{name}"),
        }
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
    let saved = save_language(&session, &bytes);
    let defaults = &package(&saved)["styles"]["docDefaults"];
    assert_eq!(defaults["rPr"]["language"]["latin"], "de-DE");
    assert_eq!(pages(&open(&saved), &saved), before);
}

fn save_language(session: &EditSessionCore, bytes: &[u8]) -> Vec<u8> {
    patch_language(session, bytes, |xml| {
        assert!(xml.contains("docDefaults") && xml.contains("de-DE"));
    })
}

fn patch_language(session: &EditSessionCore, bytes: &[u8], check: impl FnOnce(&str)) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, styles) = parts
        .iter_mut()
        .find(|(path, _)| path == "word/styles.xml")
        .unwrap();
    let xml = session
        .patch_style_languages_xml(std::str::from_utf8(styles).unwrap())
        .unwrap();
    check(&xml);
    assert!(!xml.contains("pPrDefault") && !xml.contains("<w:spacing"));
    *styles = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn language_spacing(styles: &str) -> (Value, Value) {
    let body = fixture::para("00000001", &fixture::run("Body"));
    let bytes = fixture::Package::new(&body).styles(styles).bytes();
    let session = open(&bytes);
    let before = spacing(&session);
    assert!(
        session
            .set_style_language(None, r#"{"lang":"de-DE"}"#)
            .unwrap()
    );
    assert_eq!(spacing(&session), before, "{styles}");
    let saved = save_language(&session, &bytes);
    (before, spacing(&open(&saved)))
}

#[test]
fn setting_style_language_preserves_implicit_word_spacing() {
    for xml in [
        format!("<w:styles xmlns:w='{W}'/>"),
        format!("<w:styles xmlns:w='{W}'><w:style w:styleId='Normal'/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><w:style xmlns:r='urn:other'/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><w:docDefaults/></w:styles>"),
        format!(
            "<w:styles xmlns:w='{W}'><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val='22'/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"
        ),
    ] {
        let (before, reopened) = language_spacing(&xml);
        assert_eq!(before, json!([160.0, 278.0, "auto"]), "{xml}");
        assert_eq!(reopened, before, "{xml}");
    }
}

#[test]
fn setting_style_language_preserves_spacing_with_other_namespace_bindings() {
    let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    for xml in [
        format!("<styles xmlns='{W}'><docDefaults/></styles>"),
        format!("<s:styles xmlns:s='{W}'><s:docDefaults/></s:styles>"),
        format!("<w:styles xmlns:w='{W}' xmlns:s='{strict}'><s:docDefaults/></w:styles>"),
        format!("<w:styles xmlns:w='{W}' xmlns:s='{W}'><s:docDefaults/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><docDefaults/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns:w='{W}'/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns:w='{strict}'/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns='urn:other'/></w:styles>"),
        format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns:s='urn:other'/></w:styles>"),
    ] {
        let (before, reopened) = language_spacing(&xml);
        assert_eq!(before, json!([null, null, null]), "{xml}");
        assert_eq!(reopened, before, "{xml}");
    }
}

#[test]
fn creating_language_defaults_replaces_synthetic_spacing_on_other_roots() {
    for xml in [
        format!("<styles xmlns='{W}'/>"),
        format!("<s:styles xmlns:s='{W}'/>"),
    ] {
        let (before, reopened) = language_spacing(&xml);
        assert_eq!(before, json!([160.0, 259.0, "auto"]), "{xml}");
        assert_eq!(reopened, json!([null, null, null]), "{xml}");
    }
}

#[test]
fn clearing_a_language_preserves_spacing_after_reopen() {
    let body = fixture::para("00000001", &fixture::run("Body"));
    let word = json!([160.0, 278.0, "auto"]);
    for lang in [
        format!("<w:lang xmlns:w='{W}' w:val='en-US'/>"),
        format!("<x:lang xmlns:x='{W}' xmlns:w='urn:other' x:val='en-US'/>"),
        "<w:lang xmlns:r='urn:other' w:val='en-US'/>".to_owned(),
    ] {
        let run = format!("<w:rPr>{lang}</w:rPr>");
        let defaults = format!("<w:docDefaults><w:rPrDefault>{run}</w:rPrDefault></w:docDefaults>");
        let style = format!("<w:style w:type='paragraph' w:styleId='T'>{run}</w:style>");
        for (id, inner) in [(None, defaults), (Some("T"), style)] {
            let xml = format!("<w:styles xmlns:w='{W}'>{inner}</w:styles>");
            let bytes = fixture::Package::new(&body).styles(&xml).bytes();
            let session = open(&bytes);
            assert_eq!(spacing(&session), word, "{xml}");
            assert!(session.set_style_language(id, r#"{"lang":null}"#).unwrap());
            assert_eq!(spacing(&session), word, "{xml}");
            let saved = patch_language(&session, &bytes, |patched| {
                assert!(!patched.contains("lang"), "{patched}");
            });
            assert_eq!(spacing(&open(&saved)), word, "{xml}");
        }
    }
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
fn contextual_spacing_suppresses_the_eight_points_without_styles() {
    let run = fixture::run("Body");
    let body = format!(
        "<w:p>{run}</w:p><w:p><w:pPr><w:contextualSpacing/></w:pPr>{run}</w:p><w:p>{run}</w:p>"
    );
    let bytes = fixture::Package::new(&body).bytes();
    let session = open(&bytes);
    let input = layout_request(&session, &bytes, false);
    let output = session
        .layout_document_with_regions_json(&input.to_string())
        .unwrap();
    let output: Value = serde_json::from_str(&output).unwrap();
    let fragments = &output["layout"]["pages"][0]["fragments"];
    for (i, twips) in [160.0, 0.0].into_iter().enumerate() {
        let gap = fragments[i + 1]["y"].as_f64().unwrap()
            - fragments[i]["y"].as_f64().unwrap()
            - fragments[i]["height"].as_f64().unwrap();
        assert!((gap - twips / 15.0).abs() < 0.01, "{gap}");
    }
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
