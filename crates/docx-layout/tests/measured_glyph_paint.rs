//! Joining and Indic lines paint the glyphs measurement shaped them with.

use betteroffice_fonts::{LastResortOffice, resolve_last_resort_face};
use docx_layout::display_list::{
    DisplayList, GlyphRunPrimitive, Primitive, build_display_list_json_with_fonts,
    build_display_list_value_from_resident_with_fonts,
};
use docx_layout::hit::{caret_rect, hit_test, range_rects};
use ooxml_text::{
    FontId, FontStore, GlyphRunWriter, ShapeDirection, ShapeFeature, shape_with_direction,
    unpack_glyph_runs,
};
use serde_json::{Value, json};

const LATIN: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const NASKH: &[u8] = include_bytes!("../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf");
const DEVANAGARI: &[u8] =
    include_bytes!("../../../packages/fonts-intl/assets/NotoSansDevanagari-Regular.ttf.zst");
const SYRIAC: &[u8] =
    include_bytes!("../../../packages/fonts-intl/assets/NotoSansSyriac-Regular.ttf.zst");
const JAPANESE: &[u8] =
    include_bytes!("../../../packages/fonts-cjk/assets/NotoSansJP-Regular.otf.zst");
const KERN_OFF: [ShapeFeature; 1] = [ShapeFeature {
    tag: *b"kern",
    value: 0,
}];
const SIZE_PX: f32 = 16.0;
const FRAG_X: f64 = 96.0;
const FRAG_WIDTH: f64 = 624.0;
const ARABIC: &str = "مرحبا بالعالم";

struct Fixture {
    store: FontStore,
    latin: FontId,
    face: FontId,
}

fn fixture(face: &[u8]) -> Fixture {
    let mut store = FontStore::new();
    let latin = store.register(LATIN.to_vec()).unwrap();
    let face = store.register(face.to_vec()).unwrap();
    Fixture { store, latin, face }
}

fn compressed(bytes: &[u8]) -> Vec<u8> {
    betteroffice_fonts::decode(bytes, None, 64 << 20).unwrap()
}

fn text_run(text: &str, pm_start: i64) -> Value {
    json!({
        "kind": "text", "text": text, "fontFamily": "Face", "fontSize": 12.0,
        "pmStart": pm_start,
        "pmEnd": pm_start + text.encode_utf16().count() as i64
    })
}

struct Built {
    measure: Value,
    input: Value,
}

fn build(fixture: &Fixture, runs: Value, attrs: Value, width: f64) -> Built {
    let chain = [fixture.face.to_u32(), fixture.latin.to_u32()];
    let chains = json!({ "face|0|0": chain, "face|0|1": chain });
    build_with_chains(fixture, runs, attrs, width, chains)
}

fn build_with_chains(
    fixture: &Fixture,
    runs: Value,
    attrs: Value,
    width: f64,
    chains: Value,
) -> Built {
    let block = json!({ "kind": "paragraph", "id": 0, "runs": runs, "attrs": attrs, "pmStart": 1, "pmEnd": 200 });
    let mut measure_block = block.clone();
    for run in measure_block["runs"].as_array_mut().unwrap() {
        run["wordFeatures"] = json!(ooxml_text::ligature_features(
            run["ligatures"].as_str(),
            run["contextualAlternates"].as_bool(),
        ));
    }
    let measure: Value = serde_json::from_str(
        &ooxml_text::measure_paragraph_json(
            &fixture.store,
            &json!({
                "block": measure_block,
                "maxWidth": width,
                "fontChains": chains,
                "authoritativeShaping": true,
                "defaults": { "fontSize": 12.0, "fontFamily": "Face" }
            })
            .to_string(),
        )
        .unwrap(),
    )
    .unwrap();
    let line_count = measure["lines"].as_array().unwrap().len();
    let input = json!({
        "measured": [{ "block": block, "measure": measure }],
        "fontChains": chains,
        "options": {},
        "layout": { "pages": [{
            "size": { "w": 816.0, "h": 1056.0 },
            "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
            "number": 1,
            "fragments": [{
                "kind": "paragraph", "blockId": 0,
                "x": FRAG_X, "y": 96.0, "width": FRAG_WIDTH, "height": 20.0 * line_count as f64,
                "fromLine": 0, "toLine": line_count, "pmStart": 1, "pmEnd": 200
            }]
        }] }
    });
    Built { measure, input }
}

fn list_of(fixture: &Fixture, input: &Value) -> DisplayList {
    serde_json::from_str(
        &build_display_list_json_with_fonts(&input.to_string(), &fixture.store).unwrap(),
    )
    .unwrap()
}

fn painted(fixture: &Fixture, built: &Built) -> DisplayList {
    list_of(fixture, &built.input)
}

#[test]
fn bold_calibri_light_heading_uses_carlito_bold_advances() {
    let mut store = FontStore::new();
    let regular = store
        .register(include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf").to_vec())
        .unwrap();
    let bold = store
        .register(include_bytes!("../../../packages/fonts/assets/Carlito-Bold.ttf").to_vec())
        .unwrap();
    let family = "Calibri Light";
    let text = "Heading 1";
    let size_pt = 16.0;
    let face = resolve_last_resort_face(family, true, false, LastResortOffice::Word);
    let base = match face.file.as_str() {
        "Carlito-Bold.ttf.zst" => bold,
        "Carlito-Regular.ttf.zst" => regular,
        file => panic!("unexpected substitute for {family}: {file}"),
    };
    let substitute = store.register_named_substitute(base, family).unwrap();
    let mut run = text_run(text, 1);
    run["fontFamily"] = json!(family);
    run["fontSize"] = json!(size_pt);
    run["bold"] = json!(true);
    let input = json!({
        "block": { "kind": "paragraph", "runs": [run] },
        "maxWidth": FRAG_WIDTH,
        "fontChains": { "calibri light|1|0": [substitute.to_u32()] },
        "authoritativeShaping": true,
        "defaults": { "fontSize": size_pt, "fontFamily": family }
    });
    let measured: Value = serde_json::from_str(
        &ooxml_text::measure_paragraph_json(&store, &input.to_string()).unwrap(),
    )
    .unwrap();
    let lines = measured["lines"].as_array().unwrap();
    assert_eq!(lines.len(), 1);
    let runs = ooxml_text::unpack_glyph_runs(lines[0]["glyphRuns"].as_str().unwrap()).unwrap();
    assert_eq!(runs.len(), 1);
    assert_eq!(
        store
            .byte_owner(FontId::from_u32(runs[0].head.font_id))
            .unwrap(),
        bold
    );
    let width_with = |id| {
        shape_with_direction(
            &store,
            id,
            text,
            size_pt * 96.0 / 72.0,
            &KERN_OFF,
            ShapeDirection::Ltr,
        )
        .unwrap()
        .iter()
        .map(|glyph| f64::from(glyph.x_advance))
        .sum::<f64>()
    };
    let width = lines[0]["width"].as_f64().unwrap();
    assert!((width - width_with(bold)).abs() < 0.0001);
    assert!((width - width_with(regular)).abs() > 0.0001);
}

#[test]
fn carlito_paints_the_measured_optional_ligatures() {
    let fixture = fixture(include_bytes!(
        "../../../packages/fonts/assets/Carlito-Regular.ttf"
    ));
    let mut counts = Vec::new();
    for setting in [None, Some("none"), Some("standardContextual")] {
        let mut run = text_run("fi ti", 1);
        if let Some(setting) = setting {
            run["ligatures"] = json!(setting);
        }
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let measured =
            ooxml_text::unpack_glyph_runs(built.measure["lines"][0]["glyphRuns"].as_str().unwrap())
                .unwrap();
        let expected: Vec<_> = measured
            .iter()
            .flat_map(|run| run.glyphs.iter().map(|glyph| glyph.id))
            .collect();
        for list in [painted(&fixture, &built), reshaped(&fixture, &built)] {
            let actual: Vec<_> = glyph_runs(&list).iter().flat_map(|run| ids(run)).collect();
            assert_eq!(actual, expected);
            for run in glyph_runs(&list) {
                let encoded = serde_json::to_value(run).unwrap();
                if setting == Some("standardContextual") {
                    assert_eq!(encoded["fontFeatures"], json!(["liga", "clig"]));
                } else {
                    assert!(encoded.get("fontFeatures").is_none());
                }
            }
        }
        counts.push(expected.len());
    }
    assert_eq!(counts[0], 5);
    assert_eq!(counts[1], counts[0]);
    assert!(counts[2] < counts[0]);
}

fn reshaped(fixture: &Fixture, built: &Built) -> DisplayList {
    let mut input = built.input.clone();
    for line in input["measured"][0]["measure"]["lines"]
        .as_array_mut()
        .unwrap()
    {
        line.as_object_mut().unwrap().remove("glyphRuns");
    }
    list_of(fixture, &input)
}

fn glyph_runs(list: &DisplayList) -> Vec<&GlyphRunPrimitive> {
    list.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::GlyphRun(run) => Some(run),
            _ => None,
        })
        .collect()
}

fn ids(run: &GlyphRunPrimitive) -> Vec<u32> {
    run.glyphs.iter().map(|glyph| glyph.id).collect()
}

fn whole_ids(fixture: &Fixture, text: &str, direction: ShapeDirection) -> Vec<u32> {
    shape_with_direction(
        &fixture.store,
        fixture.face,
        text,
        SIZE_PX,
        &KERN_OFF,
        direction,
    )
    .unwrap()
    .iter()
    .map(|glyph| glyph.glyph_id)
    .collect()
}

fn right_edge(runs: &[&GlyphRunPrimitive]) -> f64 {
    runs.iter()
        .flat_map(|run| run.glyphs.iter())
        .map(|glyph| glyph.x + glyph.advance)
        .fold(f64::MIN, f64::max)
}

/// Total paint width per UTF-16 offset in the document, whichever primitive holds it.
fn cluster_widths(runs: &[&GlyphRunPrimitive]) -> Vec<(i64, f64)> {
    let mut widths = std::collections::BTreeMap::new();
    for run in runs {
        for glyph in &run.glyphs {
            let offset = run.text[..glyph.cluster as usize].encode_utf16().count() as i64;
            *widths
                .entry(run.attrs.doc_start.unwrap() + offset)
                .or_insert(0.0) += glyph.advance;
        }
    }
    widths.into_iter().collect()
}

fn assert_same_widths(left: &[(i64, f64)], right: &[(i64, f64)]) {
    assert_eq!(left.len(), right.len(), "{left:?} {right:?}");
    for (left, right) in left.iter().zip(right) {
        assert_eq!(left.0, right.0);
        assert!((left.1 - right.1).abs() < 0.01, "{left:?} {right:?}");
    }
}

#[test]
fn an_arabic_line_paints_one_run_of_contextual_glyphs() {
    let fixture = fixture(NASKH);
    let built = build(
        &fixture,
        json!([text_run(ARABIC, 1)]),
        json!({ "bidi": true }),
        FRAG_WIDTH,
    );
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), 1, "{runs:?}");
    let run = runs[0];
    assert_eq!(run.text, ARABIC);
    assert_eq!(run.font_id, fixture.face.to_u32());
    assert_eq!(run.rtl, Some(true));
    assert_eq!(
        (run.attrs.doc_start, run.attrs.doc_end),
        (Some(1), Some(1 + ARABIC.encode_utf16().count() as i64))
    );
    assert_eq!(ids(run), whole_ids(&fixture, ARABIC, ShapeDirection::Rtl));
    let before = reshaped(&fixture, &built);
    let isolated: Vec<u32> = glyph_runs(&before)
        .iter()
        .flat_map(|run| ids(run))
        .collect();
    assert_ne!(
        ids(run),
        isolated,
        "cluster-by-cluster shaping loses the joins"
    );
    let clusters: Vec<u32> = run.glyphs.iter().map(|glyph| glyph.cluster).collect();
    assert!(
        clusters.windows(2).all(|pair| pair[0] >= pair[1]),
        "{clusters:?}"
    );
    assert!(run.glyphs.iter().all(|glyph| glyph.bidi_level == Some(1)));
    assert_eq!(
        run.attrs.fallback_font,
        glyph_runs(&before)[0].attrs.fallback_font
    );
}

#[test]
fn devanagari_and_syriac_lines_paint_their_measured_glyphs() {
    for (font, text, direction, attrs) in [
        (DEVANAGARI, "क्षत्रिय नमस्ते", ShapeDirection::Ltr, json!({})),
        (
            SYRIAC,
            "ܫܠܡܐ ܥܠܡܐ",
            ShapeDirection::Rtl,
            json!({ "bidi": true }),
        ),
    ] {
        let fixture = fixture(&compressed(font));
        let built = build(&fixture, json!([text_run(text, 1)]), attrs, FRAG_WIDTH);
        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        assert_eq!(runs.len(), 1, "{text}: {runs:?}");
        assert_eq!(runs[0].text, text);
        assert_eq!(ids(runs[0]), whole_ids(&fixture, text, direction), "{text}");
        let before = reshaped(&fixture, &built);
        assert_same_widths(
            &cluster_widths(&runs),
            &cluster_widths(&glyph_runs(&before)),
        );
    }
}

#[test]
fn a_justified_arabic_line_keeps_its_widths_and_end() {
    let fixture = fixture(NASKH);
    let text = "مرحبا بالعالم الجميل";
    let built = build(
        &fixture,
        json!([text_run(text, 1), { "kind": "lineBreak", "pmStart": 21 }]),
        json!({ "bidi": true, "alignment": "justify" }),
        FRAG_WIDTH,
    );
    let list = painted(&fixture, &built);
    let before = reshaped(&fixture, &built);
    let (runs, old) = (glyph_runs(&list), glyph_runs(&before));
    assert_eq!(runs.len(), 1);
    assert!(runs[0].word_spacing.is_some(), "the line stretches");
    assert!((right_edge(&runs) - right_edge(&old)).abs() < 0.01);
    assert_same_widths(&cluster_widths(&runs), &cluster_widths(&old));
}

#[test]
fn letter_spacing_lands_on_each_cluster() {
    let fixture = fixture(NASKH);
    let mut run = text_run(ARABIC, 1);
    run["letterSpacing"] = json!(2.0);
    let built = build(&fixture, json!([run]), json!({ "bidi": true }), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    let before = reshaped(&fixture, &built);
    let (runs, old) = (glyph_runs(&list), glyph_runs(&before));
    assert_eq!(runs.len(), 1);
    assert_eq!(
        ids(runs[0]),
        whole_ids(&fixture, ARABIC, ShapeDirection::Rtl)
    );
    assert_same_widths(&cluster_widths(&runs), &cluster_widths(&old));
    let measured: f64 = built.measure["lines"][0]["clusterAdvances"]
        .as_array()
        .unwrap()
        .iter()
        .map(|cluster| cluster["advance"].as_f64().unwrap())
        .sum();
    let painted: f64 = runs[0].glyphs.iter().map(|glyph| glyph.advance).sum();
    assert!((measured - painted).abs() < 0.02, "{measured} {painted}");
}

#[test]
fn a_mixed_bidi_line_merges_only_the_arabic() {
    let fixture = fixture(NASKH);
    let mut run = text_run("abc سلام def", 1);
    run["fontFamily"] = json!("Face");
    let chains = json!({ "face|0|0": [fixture.latin.to_u32(), fixture.face.to_u32()] });
    let mut built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let block = built.input["measured"][0]["block"].clone();
    built.measure = serde_json::from_str(
        &ooxml_text::measure_paragraph_json(
            &fixture.store,
            &json!({
                "block": block, "maxWidth": FRAG_WIDTH, "fontChains": chains,
                "authoritativeShaping": true,
                "defaults": { "fontSize": 12.0, "fontFamily": "Face" }
            })
            .to_string(),
        )
        .unwrap(),
    )
    .unwrap();
    built.input["measured"][0]["measure"] = built.measure.clone();
    built.input["fontChains"] = chains;
    let list = painted(&fixture, &built);
    let before = reshaped(&fixture, &built);
    let runs = glyph_runs(&list);
    let arabic: Vec<_> = runs
        .iter()
        .filter(|run| run.text.chars().any(ooxml_text::is_joining_or_indic))
        .collect();
    assert_eq!(arabic.len(), 1);
    assert_eq!(arabic[0].text, "سلام");
    assert_eq!(arabic[0].rtl, Some(true));
    assert_eq!(
        ids(arabic[0]),
        whole_ids(&fixture, "سلام", ShapeDirection::Rtl)
    );
    let latin = |runs: &[&GlyphRunPrimitive]| -> Vec<GlyphRunPrimitive> {
        runs.iter()
            .filter(|run| !run.text.chars().any(ooxml_text::is_joining_or_indic))
            .map(|run| (*run).clone())
            .collect()
    };
    assert_eq!(latin(&runs), latin(&glyph_runs(&before)));
    let starts: Vec<f64> = runs.iter().map(|run| run.glyphs[0].x).collect();
    assert!(
        starts.windows(2).all(|pair| pair[0] < pair[1]),
        "{starts:?}"
    );
}

#[test]
fn a_word_cut_across_lines_keeps_its_glyphs() {
    let fixture = fixture(NASKH);
    let text = "مستقبل".repeat(4);
    let built = build(
        &fixture,
        json!([text_run(&text, 1)]),
        json!({ "bidi": true }),
        60.0,
    );
    assert!(built.measure["lines"].as_array().unwrap().len() > 1);
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), built.measure["lines"].as_array().unwrap().len());
    let cut: Vec<u32> = runs.iter().rev().flat_map(|run| ids(run)).collect();
    assert_eq!(cut, whole_ids(&fixture, &text, ShapeDirection::Rtl));
}

#[test]
fn a_field_and_a_tab_beside_arabic_keep_their_own_paint() {
    let fixture = fixture(NASKH);
    let built = build(
        &fixture,
        json!([
            text_run("سلام", 1),
            { "kind": "tab", "fontFamily": "Face", "fontSize": 12.0, "pmStart": 5, "pmEnd": 6 },
            text_run("عالم", 6),
            { "kind": "field", "fieldType": "MERGEFIELD", "fallback": "مرحبا", "fontFamily": "Face", "fontSize": 12.0, "pmStart": 10, "pmEnd": 11 }
        ]),
        json!({ "bidi": true }),
        FRAG_WIDTH,
    );
    let list = painted(&fixture, &built);
    let before = reshaped(&fixture, &built);
    let runs = glyph_runs(&list);
    for word in ["سلام", "عالم"] {
        let run = runs.iter().find(|run| run.text == word).expect(word);
        assert_eq!(ids(run), whole_ids(&fixture, word, ShapeDirection::Rtl));
    }
    let field = |runs: &[&GlyphRunPrimitive]| -> Vec<GlyphRunPrimitive> {
        runs.iter()
            .filter(|run| run.attrs.field.is_some())
            .map(|run| (*run).clone())
            .collect()
    };
    assert!(!field(&runs).is_empty());
    assert_eq!(field(&runs), field(&glyph_runs(&before)));
    assert!((right_edge(&runs) - right_edge(&glyph_runs(&before))).abs() < 0.01);
}

fn field_result(fixture: &Fixture, kind: &str, text: &str, rtl: bool) -> Built {
    build(
        fixture,
        json!([{
            "kind": "field", "fieldType": kind, "fallback": text,
            "fontFamily": "Face", "fontSize": 12.0, "pmStart": 1, "pmEnd": 2
        }]),
        json!({ "bidi": rtl }),
        FRAG_WIDTH,
    )
}

#[test]
fn a_two_digit_page_number_reads_left_to_right_in_an_rtl_paragraph() {
    let fixture = fixture(LATIN);
    let mut built = field_result(&fixture, "PAGE", "12", true);
    built.input["layout"]["pages"][0]["number"] = json!(12);
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), 1);
    let run = runs[0];
    assert_eq!(run.text, "12");
    assert_eq!(ids(run), whole_ids(&fixture, "12", ShapeDirection::Ltr));
    assert_eq!(run.attrs.bidi_level, Some(1));
    assert_eq!(run.rtl, None);
    let left = run.glyphs[0].x;
    let right = left + built.measure["lines"][0]["width"].as_f64().unwrap();
    assert!((right_edge(&runs) - right).abs() < 0.01);
    assert!((caret_rect(&list, 1).unwrap().x - right).abs() < 0.01);
    assert_eq!(caret_rect(&list, 2).unwrap().x, left);
}

#[test]
fn rtl_dates_and_times_keep_the_digits_and_separators_in_order() {
    let fixture = fixture(LATIN);
    for (kind, text) in [
        ("DATE", "23.12.2026"),
        ("DATE", "12/2026"),
        ("TIME", "10:45"),
    ] {
        let built = field_result(&fixture, kind, text, true);
        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        assert_eq!(runs.len(), 1);
        assert_eq!(ids(runs[0]), whole_ids(&fixture, text, ShapeDirection::Ltr));
    }
}

fn assert_number_left_of_word(list: &DisplayList, text: &str, start: i64) {
    let runs: Vec<_> = glyph_runs(list)
        .into_iter()
        .filter(|run| run.attrs.field.is_some())
        .collect();
    let source: String = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(source, text);
    for run in &runs {
        assert_eq!(run.attrs.doc_start, Some(start));
        assert_eq!(run.attrs.doc_end, Some(start + 1));
    }
    let number = runs.iter().find(|run| run.text == "12").unwrap();
    assert_eq!(number.rtl, None);
    assert_eq!((number.glyphs[0].cluster, number.glyphs[1].cluster), (0, 1));
    let word = runs[0];
    assert_eq!(word.rtl, Some(true));
    assert!(number.glyphs[1].x < word.glyphs[0].x);
    assert!(
        word.glyphs
            .windows(2)
            .all(|pair| pair[0].cluster >= pair[1].cluster)
    );
}

#[test]
fn digits_paint_left_of_arabic_in_either_paragraph_direction_and_across_fonts() {
    let mut fixture = fixture(NASKH);
    for latin_first in [false, true] {
        if latin_first {
            std::mem::swap(&mut fixture.face, &mut fixture.latin);
        }
        for rtl in [false, true] {
            let built = field_result(&fixture, "OTHER", "مرحبا 12", rtl);
            let list = painted(&fixture, &built);
            assert_number_left_of_word(&list, "مرحبا 12", 1);
            let width = built.measure["lines"][0]["width"].as_f64().unwrap();
            let rects = range_rects(&list, 1, 2);
            assert_eq!(rects.len(), 1);
            assert!((rects[0].width - width).abs() < 0.01);
            let start = caret_rect(&list, 1).unwrap().x;
            let end = caret_rect(&list, 2).unwrap().x;
            assert_eq!(start > end, rtl);
            assert!(((end - start).abs() - width).abs() < 0.01);
            if latin_first {
                let runs = glyph_runs(&list);
                assert_ne!(runs[0].font_id, runs.last().unwrap().font_id);
            }
        }
    }
}

#[test]
fn scaled_pieces_of_a_reordered_field_touch_at_their_painted_edges() {
    let fixture = fixture(LATIN);
    for percent in [200.0, 50.0] {
        let mut built = field_result(&fixture, "OTHER", "אבג 12", true);
        built.input["measured"][0]["block"]["runs"][0]["horizontalScale"] = json!(percent);
        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        assert_eq!(runs.len(), 2);
        let (word, number) = (runs[0], runs[1]);
        let left = number.glyphs[0].x;
        let split = word.glyphs[0].x;
        let scale = percent / 100.0;
        assert!((left + (right_edge(&[number]) - left) * scale - split).abs() < 0.01);
        let right = split + (right_edge(&[word]) - split) * scale;
        assert!((caret_rect(&list, 1).unwrap().x - right).abs() < 0.01);
        assert_eq!(caret_rect(&list, 2).unwrap().x, left);
    }
}

#[test]
fn a_year_in_an_rtl_field_fits_its_measured_width_without_an_east_asian_gap() {
    let fixture = fixture(&compressed(JAPANESE));
    let built = field_result(&fixture, "OTHER", "2026年", true);
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    let glyphs = &runs[0].glyphs;
    let width = built.measure["lines"][0]["width"].as_f64().unwrap();
    let year = shape_with_direction(
        &fixture.store,
        fixture.face,
        "年",
        SIZE_PX,
        &KERN_OFF,
        ShapeDirection::Ltr,
    )
    .unwrap();
    let end = glyphs.last().unwrap().x + f64::from(year[0].x_advance);
    assert!((end - glyphs[0].x - width).abs() < 0.01);
}

#[test]
fn estimated_lines_order_a_hebrew_field_once_and_keep_its_single_position() {
    let fixture = fixture(LATIN);
    let mut built = build(
        &fixture,
        json!([
            text_run("א ", 1),
            {"kind": "field", "fieldType": "OTHER", "fallback": "אבג 12",
             "fontFamily": "Face", "fontSize": 12, "pmStart": 3, "pmEnd": 4},
            text_run(" b", 4)
        ]),
        json!({}),
        FRAG_WIDTH,
    );
    let line = built.input["measured"][0]["measure"]["lines"][0]
        .as_object_mut()
        .unwrap();
    for key in ["bidiSlices", "clusterAdvances", "runAdvances", "glyphRuns"] {
        line.remove(key);
    }
    let list = painted(&fixture, &built);
    assert_number_left_of_word(&list, "אבג 12", 3);
    let runs = glyph_runs(&list);
    let before = runs.iter().find(|run| run.text == "א ").unwrap();
    assert!(runs[0].glyphs[0].x < before.glyphs[0].x);
    assert_eq!(runs.last().unwrap().text, " b");
}

/// Two fields in a row, each with text for three lines: measurement puts each on one line.
fn assert_long_fields_answer_on_their_own_line(fixture: &Fixture, text: &str, rtl: bool) {
    let attrs = json!({ "bidi": rtl });
    let typed = build(fixture, json!([text_run(text, 1)]), attrs.clone(), 200.0);
    assert!(typed.measure["lines"].as_array().unwrap().len() >= 3);
    let field = |start: i64| {
        json!({
            "kind": "field", "fieldType": "OTHER", "rawType": "REF", "fallback": text,
            "fontFamily": "Face", "fontSize": 12.0, "pmStart": start, "pmEnd": start + 1
        })
    };
    // The words around a field decide its direction.
    let (before, after) = if rtl { ("אב", "גד") } else { ("No", "end") };
    let runs = json!([text_run(before, 1), field(3), field(4), text_run(after, 5)]);
    let list = painted(fixture, &build(fixture, runs, attrs, 200.0));
    let mut baselines = Vec::new();
    for start in [3, 4] {
        let glyphs: Vec<_> = glyph_runs(&list)
            .into_iter()
            .filter(|run| run.attrs.doc_start == Some(start))
            .flat_map(|run| &run.glyphs)
            .collect();
        // Arabic letters hang a little below the baseline.
        let y = glyphs.iter().map(|glyph| glyph.y).fold(f64::MAX, f64::min);
        assert!(glyphs.iter().all(|glyph| glyph.y - y < 8.0));
        let left = glyphs.iter().map(|glyph| glyph.x).fold(f64::MAX, f64::min);
        let right = glyphs
            .iter()
            .map(|glyph| glyph.x + glyph.advance)
            .fold(f64::MIN, f64::max);
        let (first, last, inward) = if rtl {
            (right, left, -2.0)
        } else {
            (left, right, 2.0)
        };
        assert_eq!(hit_test(&list, 0, first + inward, y - 4.0), Some(start));
        assert_eq!(hit_test(&list, 0, last - inward, y - 4.0), Some(start + 1));
        let caret = caret_rect(&list, start).unwrap();
        assert!((caret.x - first).abs() < 0.01);
        assert!(caret.y < y && y < caret.y + caret.height);
        let rects = range_rects(&list, start, start + 1);
        assert_eq!(rects.len(), 1);
        assert!((rects[0].x - left).abs() < 0.01);
        assert!((rects[0].width - (right - left)).abs() < 0.01);
        assert!(rects[0].y < y && y < rects[0].y + rects[0].height);
        baselines.push(y);
    }
    assert!(baselines[0] < baselines[1]);
}

#[test]
fn long_latin_fields_answer_clicks_carets_and_selections_on_their_own_line() {
    let text = "The quick brown fox jumps over the lazy dog and runs back to the river again";
    assert_long_fields_answer_on_their_own_line(&fixture(LATIN), text, false);
}

#[test]
fn long_hebrew_fields_with_numbers_answer_clicks_carets_and_selections_on_their_own_line() {
    let text = "אבג דהו 12 זחט יכל 345 מנס עפצ 6 קרש תאב גדה 78 וזח טיכ למנ 90 סעפ צקר";
    for rtl in [false, true] {
        assert_long_fields_answer_on_their_own_line(&fixture(LATIN), text, rtl);
    }
}

#[test]
fn long_arabic_fields_in_two_fonts_answer_clicks_carets_and_selections_on_their_own_line() {
    let mut fixture = fixture(NASKH);
    std::mem::swap(&mut fixture.face, &mut fixture.latin);
    let text = "بجد هوز 12 حطي كلم 345 نسع فصق 6 رشت بجد هوز 78 حطي كلم نسع 90 فصق رشت";
    for rtl in [false, true] {
        assert_long_fields_answer_on_their_own_line(&fixture, text, rtl);
    }
}

#[test]
fn single_direction_fields_keep_the_same_primitives_as_unsplit_text() {
    for (font, text, rtl) in [(LATIN, "Page 12", false), (NASKH, "مرحبا", true)] {
        let fixture = fixture(font);
        let mut built = field_result(&fixture, "OTHER", text, rtl);
        let mut list = painted(&fixture, &built);
        let end = text.encode_utf16().count();
        let measured = &mut built.input["measured"][0];
        measured["block"]["runs"][0] = text_run(text, 1);
        let line = &mut measured["measure"]["lines"][0];
        line["tailChar"] = json!(end);
        line["bidiSlices"][0]["endChar"] = json!(end);
        let control = painted(&fixture, &built);
        assert_eq!(glyph_runs(&list).len(), 1);
        for primitive in &mut list.pages[0].primitives {
            if let Primitive::GlyphRun(run) = primitive {
                assert!(run.attrs.field.take().is_some());
                run.attrs.doc_end = Some(1 + end as i64);
            }
        }
        assert_eq!(list.pages[0].primitives, control.pages[0].primitives);
    }
}

#[test]
fn a_left_to_right_field_in_two_fonts_keeps_per_font_document_ranges() {
    let mut fixture = fixture(&compressed(JAPANESE));
    std::mem::swap(&mut fixture.face, &mut fixture.latin);
    let built = field_result(&fixture, "OTHER", "中12", false);
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), 2);
    assert_ne!(runs[0].font_id, runs[1].font_id);
    assert_eq!(
        runs.iter()
            .map(|run| (run.text.as_str(), run.attrs.doc_start, run.attrs.doc_end))
            .collect::<Vec<_>>(),
        [("中", Some(1), Some(2)), ("12", Some(2), Some(2))]
    );
}

#[test]
fn browser_clusters_keep_a_two_digit_rtl_field_in_reading_order() {
    let mut fixture = fixture(&compressed(JAPANESE));
    let view = fixture
        .store
        .register_named_substitute(fixture.face, "MS Mincho")
        .unwrap();
    let mut built = field_result(&fixture, "OTHER", "12", true);
    let run = &mut built.input["measured"][0]["block"]["runs"][0];
    run["fontFamily"] = json!("MS Mincho");
    run["textShadow"] = json!(true);
    built.input["fontChains"] = json!({ "ms mincho|0|0": [view.to_u32()] });
    let list = painted(&fixture, &built);
    let Primitive::Text(run) = &list.pages[0].primitives[0] else {
        panic!("expected browser text");
    };
    let clusters = run.attrs.canvas_clusters.as_ref().unwrap();
    assert_eq!(clusters[0].text, "1");
    assert_eq!(clusters[1].text, "2");
    assert!(clusters[0].offset.as_f64() < clusters[1].offset.as_f64());
}

#[test]
fn browser_text_draws_a_reordered_field_with_brackets_as_a_whole() {
    for (rtl, clustered) in [(false, true), (true, false)] {
        let mut fixture = fixture(&compressed(JAPANESE));
        let view = fixture
            .store
            .register_named_substitute(fixture.face, "MS Mincho")
            .unwrap();
        let mut built = field_result(&fixture, "OTHER", "a(b)c", rtl);
        let run = &mut built.input["measured"][0]["block"]["runs"][0];
        run["fontFamily"] = json!("MS Mincho");
        run["textShadow"] = json!(true);
        built.input["fontChains"] = json!({ "ms mincho|0|0": [view.to_u32()] });
        let list = painted(&fixture, &built);
        let Primitive::Text(run) = &list.pages[0].primitives[0] else {
            panic!("expected browser text");
        };
        assert_eq!(run.attrs.canvas_clusters.is_some(), clustered, "rtl {rtl}");
    }
}

#[test]
fn a_line_without_glyph_runs_reshapes_its_clusters() {
    let fixture = fixture(NASKH);
    let built = build(
        &fixture,
        json!([text_run(ARABIC, 1)]),
        json!({ "bidi": true }),
        FRAG_WIDTH,
    );
    let before = reshaped(&fixture, &built);
    let runs = glyph_runs(&before);
    assert_eq!(runs.len(), ARABIC.chars().count());
    for run in runs {
        assert_eq!(
            ids(run),
            whole_ids(&fixture, &run.text, ShapeDirection::Rtl)
        );
    }
}

#[test]
fn horizontal_scale_keeps_measured_glyphs_per_cluster() {
    let fixture = fixture(NASKH);
    let mut run = text_run(ARABIC, 1);
    run["horizontalScale"] = json!(80.0);
    let built = build(&fixture, json!([run]), json!({ "bidi": true }), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    let before = reshaped(&fixture, &built);
    let (runs, old) = (glyph_runs(&list), glyph_runs(&before));
    assert_eq!(runs.len(), old.len());
    let painted_ids: Vec<u32> = runs.iter().flat_map(|run| ids(run)).collect();
    assert_eq!(
        painted_ids,
        whole_ids(&fixture, ARABIC, ShapeDirection::Rtl)
    );
    for (run, old) in runs.iter().zip(&old) {
        assert_eq!(run.horizontal_scale, old.horizontal_scale);
        assert_eq!(run.attrs.doc_start, old.attrs.doc_start);
        let last = run.glyphs.last().unwrap();
        let old_last = old.glyphs.last().unwrap();
        assert!((last.x + last.advance - old_last.x - old_last.advance).abs() < 0.01);
    }
}

#[test]
fn a_complex_script_size_paints_at_that_size() {
    let fixture = fixture(NASKH);
    let mut run = text_run("مرحبا", 1);
    run["fontSizeCs"] = json!(18.0);
    let built = build(&fixture, json!([run]), json!({ "bidi": true }), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(glyph_runs(&list)[0].size, 24.0);
}

#[test]
fn only_italic_text_on_an_upright_face_needs_synthetic_italic() {
    let upright = fixture(LATIN);
    let italic = fixture(include_bytes!(
        "../../../packages/fonts/assets/LiberationSans-Italic.ttf"
    ));
    for (fixture, requested, expected) in [
        (&upright, true, true),
        (&italic, true, false),
        (&upright, false, false),
    ] {
        let mut run = text_run("fi", 1);
        run["ligatures"] = json!("standardContextual");
        run["italic"] = json!(requested);
        let built = build(fixture, json!([run]), json!({}), FRAG_WIDTH);
        for list in [painted(fixture, &built), reshaped(fixture, &built)] {
            let runs = glyph_runs(&list);
            assert!(!runs.is_empty());
            for run in runs {
                assert_eq!(
                    fixture.store.canonical_face(FontId::from_u32(run.font_id)),
                    fixture.store.canonical_face(fixture.face)
                );
                assert_eq!(run.synthetic_italic, expected);
            }
        }
    }
}

#[test]
fn carets_and_ranges_resolve_inside_a_merged_run() {
    let fixture = fixture(NASKH);
    let built = build(
        &fixture,
        json!([text_run(ARABIC, 1)]),
        json!({ "bidi": true }),
        FRAG_WIDTH,
    );
    let list = painted(&fixture, &built);
    let before = reshaped(&fixture, &built);
    for position in 1..=ARABIC.chars().count() as i64 {
        let (now, then) = (
            caret_rect(&list, position).unwrap(),
            caret_rect(&before, position).unwrap(),
        );
        assert!(
            (now.x - then.x).abs() < 1.0,
            "{position}: {} {}",
            now.x,
            then.x
        );
    }
    let width =
        |list: &DisplayList| -> f64 { range_rects(list, 2, 5).iter().map(|rect| rect.width).sum() };
    assert!((width(&list) - width(&before)).abs() < 1.0);
}

#[test]
fn tabs_around_a_number_on_one_position_are_read_before_and_after_all_of_it() {
    let fixture = fixture(LATIN);
    let numbers = ["104", "\u{5d9}\u{5d0}", "\u{5e7}\u{5db}\u{5d2}"];
    for (number, rtl) in numbers
        .into_iter()
        .flat_map(|number| [(number, false), (number, true)])
    {
        let tab = |at: i64| json!({ "kind": "tab", "pmStart": at, "pmEnd": at + 1 });
        let mut run = text_run(number, 3);
        run["pmEnd"] = json!(4);
        let runs = json!([text_run("a", 1), tab(2), run, tab(4)]);
        let list = painted(
            &fixture,
            &build(&fixture, runs, json!({ "bidi": rtl }), FRAG_WIDTH),
        );
        let mut read = glyph_runs(&list);
        read.sort_by_key(|run| run.attrs.logical_order);
        let read: String = read
            .iter()
            .flat_map(|run| {
                [
                    run.attrs.separator_before.as_ref().map_or("", |text| text),
                    run.text.as_str(),
                    run.attrs.separator_after.as_ref().map_or("", |text| text),
                ]
            })
            .collect();
        assert_eq!(read, format!("a\t{number}\t"), "right to left: {rtl}");
    }
}

#[test]
fn joining_and_indic_runs_never_echo() {
    for (font, text) in [(NASKH.to_vec(), "مرحبا"), (compressed(DEVANAGARI), "नमस्ते")]
    {
        let fixture = fixture(&font);
        let built = build(&fixture, json!([text_run(text, 1)]), json!({}), FRAG_WIDTH);
        for list in [painted(&fixture, &built), reshaped(&fixture, &built)] {
            let runs = glyph_runs(&list);
            assert!(!runs.is_empty());
            assert!(runs.iter().all(|run| run.echo.is_none()), "{text}");
        }
    }
}

fn wrapped(fixture: &Fixture, run: &Value, alignment: &str, width: f64) -> Built {
    let attrs = json!({ "alignment": alignment });
    let mut built = build(fixture, json!([run]), attrs, width);
    built.input["layout"]["pages"][0]["fragments"][0]["width"] = json!(width);
    assert_eq!(built.measure["lines"].as_array().unwrap().len(), 2);
    built
}

fn pagination_input(built: &Built, width: f64) -> docx_layout::types::Input {
    let mut input: docx_layout::types::Input = serde_json::from_value(built.input.clone()).unwrap();
    input.options.page_size = Some(docx_layout::types::Size {
        w: FRAG_X + width,
        h: 1056.0,
    });
    input.options.margins = Some(
        serde_json::from_value(json!({
            "top": 96, "right": 0, "bottom": 96, "left": FRAG_X
        }))
        .unwrap(),
    );
    input
}

fn paginated(fixture: &Fixture, built: &Built, width: f64) -> DisplayList {
    let mut input = pagination_input(built, width);
    let layout = docx_layout::compute_layout_input(&mut input).unwrap();
    build_display_list_value_from_resident_with_fonts(
        &input,
        &layout,
        &json!({"fontChains": built.input["fontChains"]}).to_string(),
        &fixture.store,
    )
    .unwrap()
}

#[test]
fn inserting_a_paragraph_without_marks_disables_stretch_for_the_page() {
    let fixture = fixture(&compressed(JAPANESE));
    let built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    let mut input = pagination_input(&built, 33.25);
    let mut layout = docx_layout::compute_layout_input(&mut input).unwrap();
    let extras = json!({"fontChains": built.input["fontChains"]}).to_string();
    let paint = |layout: &docx_layout::types::Layout| {
        build_display_list_value_from_resident_with_fonts(&input, layout, &extras, &fixture.store)
            .unwrap()
    };
    assert_eq!(glyph_runs(&paint(&layout))[0].glyphs[0].advance, 17.25);
    let fragments = &mut layout.pages[0].fragments;
    let extra = fragments[0].clone();
    fragments[0].shift_y(100.0);
    fragments.insert(0, extra);
    let list = paint(&layout);
    let advances: Vec<_> = glyph_runs(&list)
        .iter()
        .map(|run| run.glyphs[0].advance)
        .collect();
    assert_eq!(advances, [16.0; 8]);
}

#[test]
fn hand_built_json_cannot_mark_body_lines() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    built.input["layout"]["pages"][0]["unobstructedLines"] = json!([[true, true]]);
    assert_measured_advances(&fixture, built.input, "");
}

#[test]
fn block_sdt_break_uses_the_physical_sections_header_band() {
    use docx_layout::header_footer::{
        HeaderFooterKind, HeaderFooterMetrics, HeaderFooterType, header_footer_float_bands,
        measure_header_footer,
    };
    use docx_layout::regions::{apply_document_regions, apply_section_geometry};

    let mut fixture = fixture(&compressed(JAPANESE));
    let built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    let size = docx_layout::types::Size {
        w: 225.25,
        h: 300.0,
    };
    let margins = serde_json::from_value(json!({
        "top": 96, "right": 96, "bottom": 96, "left": 96
    }))
    .unwrap();
    let metrics = HeaderFooterMetrics {
        kind: HeaderFooterKind::Header,
        page_size: &size,
        margins: &margins,
    };
    let header = measure_header_footer(
        "header".into(),
        HeaderFooterKind::Header,
        HeaderFooterType::Default,
        0,
        serde_json::from_value(json!([{
            "kind": "image", "id": "picture", "src": "picture", "width": 33, "height": 300,
            "anchor": {"isAnchored": true, "wrapType": "topAndBottom",
                       "position": {"vertical": {"relativeTo": "page", "align": "top"}}}
        }]))
        .unwrap(),
        33.25,
        metrics,
        &Default::default(),
    )
    .unwrap()
    .unwrap();
    let bands = header_footer_float_bands(&header, metrics);
    let mut body = built.input["measured"][0].clone();
    body["block"]["id"] = json!("under-header");
    body["block"]["attrs"]["widowControl"] = json!(false);
    let mut input = serde_json::from_value(json!({
        "measured": [
            built.input["measured"][0],
            {"block": {"kind": "sectionBreak", "id": "break", "type": "nextPage",
                       "sdtGroups": [{"id": "sdt@0", "sdtType": "richText"}],
                       "pageSize": size, "margins": margins},
             "measure": {"kind": "sectionBreak"}},
            body
        ],
        "options": {"sectionPageFloatBands": [{}, {"default": bands}]}
    }))
    .unwrap();
    let regions = serde_json::from_value(json!({"sections": [{
        "pageSize": size, "margins": margins, "sectionStart": "nextPage",
        "titlePg": true, "headerFooterRefs": {"headerDefault": "header"}
    }]}))
    .unwrap();
    apply_section_geometry(&mut input, &regions);
    let mut layout = docx_layout::compute_layout_input(&mut input).unwrap();
    apply_document_regions(&mut layout, &regions);
    assert!(!layout.pages[0].has_float_bands());
    assert!(layout.pages[1].has_float_bands());
    assert_eq!(layout.pages[1].section_index, Some(0));
    let extras = json!({
        "fontChains": built.input["fontChains"],
        "headersFooters": {"titlePg": true, "variants": [header]}
    });
    let typed = build_display_list_value_from_resident_with_fonts(
        &input,
        &layout,
        &extras.to_string(),
        &fixture.store,
    )
    .unwrap();
    let mut wire = extras;
    wire["measured"] = json!(input.measured);
    wire["options"] = json!(input.options);
    wire["layout"] = json!(layout);
    assert!(
        wire["layout"]["pages"][0]
            .get("unobstructedLines")
            .is_none()
    );
    let saved = docx_layout::with_measure_font_store(&mut fixture.store, || {
        docx_layout::build_display_list_from_layout(wire).unwrap()
    });
    assert_eq!(glyph_runs(&typed)[0].glyphs[0].advance, 17.25);
    assert_eq!(glyph_runs(&saved)[0].glyphs[0].advance, 16.0);
    for list in [&typed, &saved] {
        assert!(list.pages[1].header.is_some());
        let line = list.pages[1].primitives.iter().filter_map(|p| match p {
            Primitive::GlyphRun(run) => Some(run.glyphs[0].x),
            _ => None,
        });
        assert_eq!(line.collect::<Vec<_>>(), [FRAG_X, FRAG_X + 16.0]);
    }
}

#[test]
fn justified_east_asian_gaps_follow_the_shaped_clusters() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut run = text_run("中、あ字ア文日本語日本語", 1);
    run["underline"] = json!(true);
    run["strike"] = json!(true);
    run["highlight"] = json!("#FFFF00");
    let built = wrapped(&fixture, &run, "justify", 102.25);
    let list = paginated(&fixture, &built, 102.25);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), 12);
    assert_eq!(right_edge(&runs[..6]), FRAG_X + 102.25);
    assert_eq!(right_edge(&runs[6..]), FRAG_X + 96.0);
    for (index, run) in runs.iter().enumerate() {
        let glyph = &run.glyphs[0];
        assert_eq!(glyph.cluster, 0);
        assert!(run.word_spacing.is_none());
        assert_eq!(glyph.advance, if index < 5 { 17.25 } else { 16.0 });
        if index < 6 {
            assert_eq!(run.echo.as_ref().unwrap().stretch, Some(96.0));
            assert_eq!(glyph.x, FRAG_X + 17.25 * index as f64);
        }
    }
    for pair in runs[..6].windows(2) {
        let pos = pair[1].attrs.doc_start.unwrap();
        let next = &pair[1].glyphs[0];
        assert_eq!(caret_rect(&list, pos).unwrap().x, next.x);
        assert_eq!(hit_test(&list, 0, next.x - 1.0, next.y), Some(pos));
        let rects = range_rects(&list, pos - 1, pos);
        assert_eq!(rects.len(), 1);
        assert_eq!(rects[0].x, pair[0].glyphs[0].x);
        assert_eq!(rects[0].x + rects[0].width, next.x);
    }
    let mut marks = 0;
    for primitive in &list.pages[0].primitives {
        if let Primitive::Decoration(mark) = primitive
            && mark.attrs.doc_start == Some(1)
        {
            assert_eq!(mark.w.as_f64(), Some(17.25));
            marks += 1;
        }
    }
    assert_eq!(marks, 3);
}

#[test]
fn ideographic_space_between_han_words_keeps_measured_glyph_positions() {
    let fixture = fixture(&compressed(JAPANESE));
    let run = text_run("中文\u{3000}日本語文章", 1);
    let built = wrapped(&fixture, &run, "justify", 84.0);
    assert_eq!(built.measure["lines"][0]["tailChar"], 5);
    let typed = paginated(&fixture, &built, 84.0);
    let saved = painted(&fixture, &built);
    let first_line = |list: &DisplayList| {
        glyph_runs(list)
            .into_iter()
            .filter(|run| run.attrs.line_index == Some(0))
            .flat_map(|run| run.glyphs.iter().cloned())
            .collect::<Vec<_>>()
    };
    let glyphs = first_line(&typed);
    assert_eq!(glyphs.len(), 5);
    assert_eq!(glyphs[4].x, FRAG_X + 64.0);
    assert_eq!(glyphs, first_line(&saved));
}

#[test]
fn east_asian_justification_includes_the_gap_limit() {
    let fixture = fixture(&compressed(JAPANESE));
    let run = text_run("中文日本", 1);
    for (width, advance) in [(33.279, 17.279), (33.28, 17.28)] {
        let list = paginated(&fixture, &wrapped(&fixture, &run, "justify", width), width);
        assert_eq!(glyph_runs(&list)[0].glyphs[0].advance, advance);
    }

    let mut built = wrapped(&fixture, &run, "justify", 33.281);
    let mut list = paginated(&fixture, &built, 33.281);
    assert_eq!(glyph_runs(&list)[0].glyphs[0].advance, 16.0);
    for primitive in &mut list.pages[0].primitives {
        if let Primitive::GlyphRun(run) = primitive
            && run.attrs.line_index == Some(0)
        {
            let echo = run.echo.as_mut().unwrap();
            assert_eq!(echo.stretch.take(), Some(32.0));
        }
    }
    built.input["measured"][0]["block"]["attrs"]["alignment"] = json!("left");
    assert_eq!(list, paginated(&fixture, &built, 33.281));
}

#[test]
fn east_asian_gap_limit_includes_the_largest_run_letter_spacing() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut middle = text_run("文", 2);
    middle["letterSpacing"] = json!(0.5);
    let built = build(
        &fixture,
        json!([text_run("中", 1), middle, text_run("字日本", 3)]),
        json!({ "alignment": "justify" }),
        50.062,
    );
    assert_eq!(built.measure["lines"][0]["width"].as_f64(), Some(48.5));
    for (width, advance) in [(50.06, 16.78), (50.062, 16.0)] {
        let list = paginated(&fixture, &built, width);
        let runs = glyph_runs(&list);
        assert_eq!(runs[0].glyphs[0].advance, advance);
        assert_eq!(runs[1].glyphs[0].advance, advance + 0.5);
    }
}

#[test]
fn east_asian_justification_distinguishes_wrap_and_internal_spaces() {
    let fixture = fixture(&compressed(JAPANESE));
    let built = wrapped(&fixture, &text_run("中文 日本", 1), "justify", 33.25);
    let list = paginated(&fixture, &built, 33.25);
    let runs = glyph_runs(&list);
    assert_eq!(runs[0].glyphs[0].advance, 17.25);
    assert_eq!(runs[1].glyphs[0].advance, 16.0);
    assert_eq!(runs[2].text, " ");
    assert_eq!(runs[2].glyphs[0].x, FRAG_X + 33.25);
    assert!(runs[..3].iter().all(|run| run.word_spacing.is_none()));

    let built = build(
        &fixture,
        json!([text_run("中 文日本", 1)]),
        json!({ "alignment": "justify" }),
        44.0,
    );
    let list = paginated(&fixture, &built, 44.0);
    let runs = glyph_runs(&list);
    assert_eq!(runs[0].glyphs[0].advance, 16.0);
    assert_eq!(runs[1].text, " ");
    assert!(runs[1].word_spacing.is_some());
    assert_eq!(runs[2].glyphs[0].advance, 16.0);
    assert!((right_edge(&runs[..3]) - FRAG_X - 44.0).abs() < 0.002);
}

#[test]
fn an_item_spanning_two_shaped_clusters_excludes_the_line() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 49.25);
    let slices = built.input["measured"][0]["measure"]["lines"][0]["bidiSlices"]
        .as_array_mut()
        .unwrap();
    assert_eq!(slices.len(), 3);
    slices.remove(1);
    slices[0]["endChar"] = json!(2);
    slices[0]["advance"] = json!(32);
    let list = paginated(&fixture, &built, 49.25);
    let runs = glyph_runs(&list);
    assert_eq!(runs[0].text, "中文");
    assert_eq!(right_edge(&runs[..2]), FRAG_X + 48.0);
}

#[test]
fn east_asian_justification_skips_lines_split_around_a_float() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    built.input["measured"][0]["measure"]["lines"][0]["segments"] = json!([
        {
            "headRun": 0, "tailRun": 0, "headChar": 0, "tailChar": 1,
            "leftOffset": 0, "availableWidth": 16, "width": 16
        },
        {
            "headRun": 0, "tailRun": 0, "headChar": 1, "tailChar": 2,
            "leftOffset": 17.25, "availableWidth": 16, "width": 16
        }
    ]);
    let list = paginated(&fixture, &built, 33.25);
    assert_eq!(right_edge(&glyph_runs(&list)[..2]), FRAG_X + 32.0);
}

#[test]
fn east_asian_emphasis_marks_keep_the_measured_run_width() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut run = text_run("中文日本", 1);
    run["emphasisMark"] = json!("dot");
    let list = paginated(&fixture, &wrapped(&fixture, &run, "justify", 33.25), 33.25);
    let first = list.pages[0]
        .primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Text(run) if run.text == "中" => Some(run),
            _ => None,
        })
        .unwrap();
    assert_eq!(first.emphasis_mark.as_deref(), Some("dot"));
    assert_eq!(first.width.as_f64(), Some(16.0));
}

fn assert_measured_advances(fixture: &Fixture, mut input: Value, paragraph: &str) {
    let advances = |input: &Value| {
        let list = list_of(fixture, input);
        glyph_runs(&list)
            .into_iter()
            .flat_map(|run| run.glyphs.iter().map(|glyph| glyph.advance))
            .collect::<Vec<_>>()
    };
    let justified = advances(&input);
    let block = input["measured"][0]["block"]
        .pointer_mut(paragraph)
        .unwrap();
    block["attrs"]["alignment"] = json!("left");
    assert_eq!(justified, [16.0; 4]);
    assert_eq!(justified, advances(&input));
}

fn assert_nested_advances(fixture: &Fixture, built: &Built, mut input: Value, path: &str) {
    assert_measured_advances(fixture, input.clone(), path);
    input["measured"]
        .as_array_mut()
        .unwrap()
        .insert(0, built.input["measured"][0].clone());
    let typed = Built {
        measure: built.measure.clone(),
        input,
    };
    let list = paginated(fixture, &typed, 33.25);
    let advances: Vec<_> = glyph_runs(&list)
        .into_iter()
        .flat_map(|run| run.glyphs.iter().map(|glyph| glyph.advance))
        .collect();
    assert_eq!(advances[..4], [17.25, 16.0, 16.0, 16.0]);
    assert_eq!(advances[4..], [16.0; 4], "{path}");
}

#[test]
fn east_asian_text_in_a_cell_keeps_measured_advances() {
    let fixture = fixture(&compressed(JAPANESE));
    let built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    let mut input = built.input.clone();
    input["measured"][0] = json!({
        "block": {
            "kind": "table", "id": 1,
            "rows": [{ "id": "row", "cells": [{
                "id": "cell",
                "blocks": [input["measured"][0]["block"]],
                "padding": { "left": 0, "right": 0, "top": 0, "bottom": 0 }
            }] }]
        },
        "measure": {
            "kind": "table", "columnWidths": [33.25], "totalWidth": 33.25, "totalHeight": 64,
            "rows": [{ "height": 64, "cells": [{
                "width": 33.25, "height": 64, "blocks": [built.measure]
            }] }]
        }
    });
    input["layout"]["pages"][0]["fragments"][0] = json!({
        "kind": "table", "blockId": 1, "x": FRAG_X, "y": 96, "width": 33.25,
        "height": 64, "rowStart": 0, "rowEnd": 1
    });
    assert_nested_advances(&fixture, &built, input, "/rows/0/cells/0/blocks/0");
}

#[test]
fn east_asian_text_in_a_text_box_or_shape_keeps_measured_advances() {
    let fixture = fixture(&compressed(JAPANESE));
    let built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    let paragraph = &built.input["measured"][0]["block"];
    for kind in ["textBox", "shape"] {
        let mut input = built.input.clone();
        let mut block = json!({ "kind": kind, "id": 1, "width": 33.25, "height": 64 });
        let mut measure = json!({ "kind": kind, "width": 33.25, "height": 64 });
        let path = if kind == "textBox" {
            block["margins"] = json!({"left": 0, "right": 0, "top": 0, "bottom": 0});
            block["content"] = json!([paragraph]);
            measure["innerMeasures"] = json!([built.measure]);
            "/content/0"
        } else {
            block["shapeType"] = json!("rect");
            block["geometryPath"] = json!([]);
            block["children"] = json!([]);
            block["innerText"] = json!([paragraph]);
            block["innerMeasures"] = json!([built.measure]);
            "/innerText/0"
        };
        input["measured"][0] = json!({ "block": block, "measure": measure });
        input["layout"]["pages"][0]["fragments"][0] = json!({
            "kind": kind, "blockId": 1, "x": FRAG_X, "y": 96, "width": 33.25, "height": 64
        });
        assert_nested_advances(&fixture, &built, input, path);
    }
}

#[test]
fn east_asian_body_lines_clear_of_a_band_stretch_on_the_same_page() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = build(
        &fixture,
        json!([text_run("中文日本中文", 1)]),
        json!({"alignment": "justify", "widowControl": false}),
        33.25,
    );
    built.input["options"]["sectionPageFloatBands"] =
        json!([{"default": [{"top": 180, "bottom": 220}]}]);
    for offset in ["leftOffset", "rightOffset"] {
        built.input["measured"][0]["measure"]["lines"][0][offset] = json!(1);
        let list = paginated(&fixture, &built, 33.25);
        let runs = glyph_runs(&list);
        assert_eq!(runs[0].glyphs[0].advance, 16.0);
        assert_eq!(runs[2].glyphs[0].advance, 17.25);
        built.input["measured"][0]["measure"]["lines"][0][offset] = Value::Null;
    }
}

#[test]
fn square_wrap_preserves_the_line_beside_the_anchor_and_stretches_below() {
    use docx_layout::measure_blocks::measure_blocks_with_floats;

    let mut fixture = fixture(&compressed(JAPANESE));
    let mut built = build(
        &fixture,
        json!([text_run("中文日本中文日本中文", 1)]),
        json!({"alignment": "justify"}),
        49.25,
    );
    let mut blocks = serde_json::from_value::<Vec<docx_layout::types::LayoutBlock>>(json!([
        {"kind": "shape", "id": 1, "shapeType": "rect", "geometryPath": [], "children": [],
         "width": 16, "height": 10, "wrapType": "square",
         "position": {"horizontal": {"relativeTo": "margin", "align": "left"},
                      "vertical": {"relativeTo": "paragraph", "posOffset": 0}}},
        built.input["measured"][0]["block"]
    ]))
    .unwrap();
    let config = serde_json::from_value(json!({
        "fontChains": built.input["fontChains"],
        "defaults": {"fontFamily": "Face", "fontSize": 12}, "authoritativeShaping": true
    }))
    .unwrap();
    let measures = docx_layout::with_measure_font_store(&mut fixture.store, || {
        measure_blocks_with_floats(&mut blocks, &[49.25; 2], &config, None).unwrap()
    });
    built.input["measured"] = json!([
        {"block": blocks[0], "measure": measures[0]},
        {"block": blocks[1], "measure": measures[1]}
    ]);
    let lines = &built.input["measured"][1]["measure"]["lines"];
    assert_eq!(lines[0]["leftOffset"].as_f64(), Some(16.0));
    assert_eq!(lines[1]["leftOffset"].as_f64().unwrap_or_default(), 0.0);
    let list = paginated(&fixture, &built, 49.25);
    let runs = glyph_runs(&list);
    assert_eq!(runs[0].glyphs[0].x, FRAG_X + 16.0);
    assert_eq!(runs[0].glyphs[0].advance, 16.0);
    assert_eq!(runs[2].glyphs[0].advance, 16.625);
}

fn with_later_anchor(fixture: &Fixture) -> Built {
    let mut built = build(
        fixture,
        json!([text_run("中文日本中文", 1)]),
        json!({"alignment": "justify"}),
        33.25,
    );
    let mut anchor = built.input["measured"][0].clone();
    anchor["block"]["id"] = json!(1);
    anchor["block"]["runs"].as_array_mut().unwrap().push(json!({
        "kind": "image", "src": "float", "width": 10, "height": 8, "displayMode": "float",
        "wrapType": "square",
        "position": {"vertical": {"relativeTo": "margin", "align": "top"}}
    }));
    built.input["measured"].as_array_mut().unwrap().push(anchor);
    built
}

#[test]
fn later_paragraph_anchor_reaches_back_over_only_the_first_line() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = with_later_anchor(&fixture);
    for (wrap, first) in [("square", 16.0), ("behind", 17.25), ("inFront", 17.25)] {
        built.input["measured"][1]["block"]["runs"][1]["wrapType"] = json!(wrap);
        let list = paginated(&fixture, &built, 33.25);
        let runs = glyph_runs(&list);
        assert_eq!(runs[0].glyphs[0].advance, first, "{wrap}");
        assert_eq!(runs[2].glyphs[0].advance, 17.25, "{wrap}");
    }
}

#[test]
fn behind_doc_square_wrap_excludes_the_earlier_paragraph() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = with_later_anchor(&fixture);
    assert_eq!(built.measure["lines"].as_array().unwrap().len(), 3);
    let image = &mut built.input["measured"][1]["block"]["runs"][1];
    image["position"]["behindDoc"] = json!(true);
    image["height"] = json!(2.5 * built.measure["lines"][0]["lineHeight"].as_f64().unwrap());
    let list = paginated(&fixture, &built, 33.25);
    let runs = glyph_runs(&list);
    assert!(runs[..6].iter().all(|run| run.glyphs[0].advance == 16.0));
    assert_eq!(runs[6].glyphs[0].advance, 17.25);
}

#[test]
fn rotated_square_wrap_covers_the_line_above_the_unrotated_shape() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    built.input["measured"].as_array_mut().unwrap().push(json!({
        "block": {
            "kind": "shape", "id": 1, "shapeType": "rect", "geometryPath": [], "children": [],
            "width": 100, "height": 12, "wrapType": "square",
            "position": {"horizontal": {"relativeTo": "page", "posOffset": 56},
                         "vertical": {"relativeTo": "page", "posOffset": 136}}
        },
        "measure": {"kind": "shape", "width": 100, "height": 12}
    }));
    for (rotation, advance) in [(0, 17.25), (90, 16.0)] {
        built.input["measured"][1]["block"]["transform"] = json!({"rotation": rotation});
        let list = paginated(&fixture, &built, 33.25);
        assert_eq!(glyph_runs(&list)[0].glyphs[0].advance, advance);
    }
}

#[test]
fn swapped_paragraphs_keep_their_own_float_exclusions() {
    let fixture = fixture(&compressed(JAPANESE));
    let built = with_later_anchor(&fixture);
    let mut input = pagination_input(&built, 33.25);
    let mut layout = docx_layout::compute_layout_input(&mut input).unwrap();
    let extras = json!({"fontChains": built.input["fontChains"]}).to_string();
    let advances = |layout: &docx_layout::types::Layout| {
        let fonts = &fixture.store;
        let list =
            build_display_list_value_from_resident_with_fonts(&input, layout, &extras, fonts)
                .unwrap();
        let runs = glyph_runs(&list);
        [runs[0].glyphs[0].advance, runs[6].glyphs[0].advance]
    };
    assert_eq!(advances(&layout), [16.0, 17.25]);
    layout.pages[0].fragments.swap(0, 1);
    assert_eq!(advances(&layout), [17.25, 16.0]);
}

#[test]
fn east_asian_text_with_complex_script_formatting_keeps_measured_advances() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut run = text_run("中文日本", 1);
    run["complexScript"] = json!(true);
    let built = wrapped(&fixture, &run, "justify", 33.25);
    let list = paginated(&fixture, &built, 33.25);
    assert_eq!(glyph_runs(&list)[0].glyphs[0].advance, 16.0);
}

fn assert_east_asian_justification_ignores_cs_size(size: f64) {
    let fixture = fixture(&compressed(JAPANESE));
    let paint = |size_cs: f64| {
        let mut run = text_run("中文日本", 1);
        run["fontSizeCs"] = json!(size_cs);
        let built = wrapped(&fixture, &run, "justify", 33.25);
        paginated(&fixture, &built, 33.25)
    };
    let control = paint(12.0);
    assert_eq!(glyph_runs(&control)[0].glyphs[0].advance, 17.25);
    assert_eq!(paint(size), control);
}

#[test]
fn east_asian_justification_ignores_smaller_cs_size() {
    assert_east_asian_justification_ignores_cs_size(10.0);
}

#[test]
fn east_asian_justification_ignores_larger_cs_size() {
    assert_east_asian_justification_ignores_cs_size(14.0);
}

#[test]
fn hebrew_with_a_different_cs_size_keeps_the_unstretched_display_list() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut hebrew = text_run("א", 3);
    hebrew["complexScript"] = json!(true);
    hebrew["fontSizeCs"] = json!(18.0);
    let mut built = build(
        &fixture,
        json!([text_run("中文", 1), hebrew, text_run("日本語日本語", 4)]),
        json!({ "alignment": "justify" }),
        80.0,
    );
    let width = built.measure["lines"][0]["width"].as_f64().unwrap() + 1.0;
    let list = paginated(&fixture, &built, width);
    let runs = glyph_runs(&list);
    assert_eq!(runs[0].glyphs[0].advance, 16.0);
    let aleph = runs.iter().find(|run| run.text == "א").unwrap();
    assert_eq!(aleph.attrs.line_index, Some(0));
    assert_eq!(aleph.attrs.bidi_level, Some(1));

    let mut input = pagination_input(&built, width);
    built.input["layout"] = json!(docx_layout::compute_layout_input(&mut input).unwrap());
    built.input["options"] = json!(input.options);
    built.input["measured"] = json!(input.measured);
    let saved =
        build_display_list_json_with_fonts(&built.input.to_string(), &fixture.store).unwrap();
    assert_eq!(serde_json::to_string(&list).unwrap(), saved);
}

#[test]
fn shared_punctuation_needs_an_east_asian_character_on_the_same_line() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    for mark in "—…·‘’“”".chars() {
        for (start, advance) in [('—', 16.0), ('中', 17.25)] {
            let text = format!("{start}{mark}日本");
            built.input["measured"][0]["block"]["runs"][0]["text"] = json!(text);
            built.input["measured"][0]["measure"]["lines"][0]["glyphRuns"] = Value::Null;
            let list = paginated(&fixture, &built, 33.25);
            assert_eq!(glyph_runs(&list)[0].glyphs[0].advance, advance, "{mark}");
        }
    }
}

#[test]
fn combining_marks_exclude_stretch_even_in_separate_paint_items() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut built = wrapped(&fixture, &text_run("中文日本", 1), "justify", 33.25);
    let voicing_marks = ['\u{3099}', '\u{309a}', '\u{ff9e}', '\u{ff9f}'];
    for mark in ('\u{302a}'..='\u{302f}').chain(voicing_marks) {
        let text = format!("中{mark}日本");
        built.input["measured"][0]["block"]["runs"][0]["text"] = json!(text);
        built.input["measured"][0]["measure"]["lines"][0]["glyphRuns"] = Value::Null;
        let list = paginated(&fixture, &built, 33.25);
        assert_eq!(glyph_runs(&list)[0].glyphs[0].advance, 16.0, "{mark:?}");
    }
}

#[test]
fn multi_scalar_clusters_keep_measured_spacing_and_supplementary_ideographs_count_once() {
    let fixture = fixture(&compressed(JAPANESE));
    for cluster in ["文\u{e0100}", "か\u{3099}", "ｶﾞ", "\u{2000b}"] {
        let run = text_run(&format!("中{cluster}字日本語日本語"), 1);
        let built = build(
            &fixture,
            json!([run]),
            json!({"alignment": "justify"}),
            48.0,
        );
        let line = &built.measure["lines"][0];
        let width = line["width"].as_f64().unwrap() + 1.0;
        let list = paginated(&fixture, &built, width);
        let runs = glyph_runs(&list);
        if cluster == "\u{2000b}" {
            assert_eq!(line["tailChar"], 4);
            assert_eq!(runs[1].text, cluster);
            assert_eq!(runs[0].glyphs[0].advance, 16.5);
            assert_eq!(runs[2].glyphs[0].x, FRAG_X + 33.0);
        } else {
            assert_eq!(runs[0].glyphs[0].advance, 16.0, "{cluster:?}");
        }
    }
}

#[test]
fn negative_letter_spacing_in_one_run_excludes_the_whole_line() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut middle = text_run("文", 2);
    middle["letterSpacing"] = json!(-0.5);
    let built = build(
        &fixture,
        json!([text_run("中", 1), middle, text_run("字日本", 3)]),
        json!({"alignment": "justify"}),
        48.5,
    );
    assert_eq!(built.measure["lines"][0]["width"].as_f64(), Some(47.5));
    let list = paginated(&fixture, &built, 48.5);
    let runs = glyph_runs(&list);
    assert_eq!(runs[0].glyphs[0].advance, 16.0);
    assert_eq!(runs[1].glyphs[0].advance, 15.5);
}

#[test]
fn excluded_east_asian_lines_keep_their_measured_advances() {
    let fixture = fixture(&compressed(JAPANESE));
    let mut cases = vec![
        ("latin", text_run("x", 3)),
        ("digit", text_run("1", 3)),
        ("hangul", text_run("한", 3)),
        ("rtl", text_run("字", 3)),
        ("break", json!({ "kind": "lineBreak", "pmStart": 3 })),
        ("tab", json!({ "kind": "tab", "pmStart": 3, "pmEnd": 4 })),
        (
            "field",
            json!({
                "kind": "field", "fieldType": "MERGEFIELD", "fallback": "字",
                "fontFamily": "Face", "fontSize": 12, "pmStart": 3, "pmEnd": 4
            }),
        ),
    ];
    for (key, value) in [
        ("fontSize", json!(14)),
        ("emphasisMark", json!("dot")),
        ("footnoteRefId", json!(1)),
        ("endnoteRefId", json!(1)),
        ("superscript", json!(true)),
        ("subscript", json!(true)),
        ("hidden", json!(true)),
        ("positionPx", json!(2)),
        ("horizontalScale", json!(90)),
    ] {
        let mut run = text_run("字", 3);
        run[key] = value;
        cases.push((key, run));
    }
    for (name, middle) in cases {
        let mut built = build(
            &fixture,
            json!([
                text_run("中文", 1),
                middle,
                text_run("日本語日本語日本語", 4)
            ]),
            json!({ "alignment": "justify", "bidi": name == "rtl" }),
            112.0,
        );
        assert!(
            built.measure["lines"].as_array().unwrap().len() > 1,
            "{name}"
        );
        let width = built.measure["lines"][0]["width"].as_f64().unwrap() + 1.0;
        let list = paginated(&fixture, &built, width);
        built.input["measured"][0]["block"]["attrs"]["alignment"] = json!("left");
        let plain = paginated(&fixture, &built, width);
        let first = |list: &DisplayList| {
            glyph_runs(list)
                .into_iter()
                .filter(|run| run.attrs.line_index == Some(0))
                .flat_map(|run| run.glyphs.iter().cloned())
                .collect::<Vec<_>>()
        };
        let glyphs = first(&list);
        assert!(glyphs.len() >= 2, "{name}");
        assert_eq!(glyphs, first(&plain), "{name}");
    }
}

#[test]
fn echo_keeps_the_full_unstretched_width_of_a_justified_wrap() {
    let fixture = fixture(LATIN);
    let built = wrapped(&fixture, &text_run("a b WW", 1), "justify", 36.0);
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    let space = runs[3];
    assert_eq!(space.text, " ");
    assert_eq!(space.glyphs[0].x, FRAG_X + 36.0);
    assert_eq!(space.glyphs[0].advance, 0.003);
    assert!(space.glyphs[0].x + space.glyphs[0].advance > right_edge(&runs[..3]));
    assert!(space.word_spacing.is_none());
    let measured = built.measure["lines"][0]["width"].as_f64().unwrap();
    for run in &runs[..4] {
        let stretch = run.echo.as_ref().unwrap().stretch.unwrap();
        assert!((stretch - measured).abs() < 0.001);
    }
}

#[test]
fn clicks_past_a_fractional_line_edge_land_after_the_wrap_space() {
    let fixture = fixture(LATIN);
    let width = 601.7333;
    for alignment in ["right", "justify"] {
        let attrs = json!({ "alignment": alignment, "indent": { "firstLine": width - 32.0 } });
        for letter in ['n', 'e', 'o', 'a', 'd'] {
            for twips in [0, 1] {
                let mut run = text_run(&format!("a {letter} WW"), 1);
                run["fontSize"] = json!(11.0);
                run["letterSpacing"] = json!(f64::from(twips) / 15.0);
                let mut built = build(&fixture, json!([run]), attrs.clone(), width);
                built.input["layout"]["pages"][0]["fragments"][0]["width"] = json!(width);
                let list = painted(&fixture, &built);
                let space = &glyph_runs(&list)[3].glyphs[0];
                assert_eq!(space.x, 697.733);
                let hit = hit_test(&list, 0, FRAG_X + width + 20.0, space.y);
                assert_eq!(hit, Some(5), "{alignment} {letter} {twips}");
            }
        }
    }
}

#[test]
fn an_overhanging_wrap_space_ends_at_the_measured_width() {
    let fixture = fixture(LATIN);
    let run = text_run("a cat WW", 1);
    for alignment in ["right", "justify", "center"] {
        let built = wrapped(&fixture, &run, alignment, 36.0);
        let line = &built.measure["lines"][0];
        let measured = line["width"].as_f64().unwrap();
        let clusters = line["clusterAdvances"].as_array().unwrap();
        let space = clusters.last().unwrap()["advance"].as_f64().unwrap();
        let slack = 36.0 - (measured - space);
        assert!(0.0 < slack && slack < space);

        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        let (left, right) = match alignment {
            "right" => (slack, 0.0),
            "center" => (slack / 2.0, slack / 2.0),
            _ => (0.0, 0.0),
        };
        let edge = FRAG_X + 36.0 - right;
        assert!(
            (runs[0].glyphs[0].x - FRAG_X - left).abs() < 0.002,
            "{alignment}"
        );
        assert!((right_edge(&runs[..5]) - edge).abs() < 0.002, "{alignment}");
        assert_eq!(runs[5].text, " ");
        let glyph = &runs[5].glyphs[0];
        let end = glyph.x + glyph.advance;
        assert!((end - FRAG_X - measured).abs() < 0.002, "{alignment}");
    }
}

#[test]
fn wrapped_ligatures_keep_the_space_selectable_without_painting_its_marks() {
    let fixture = fixture(include_bytes!(
        "../../../packages/fonts/assets/Carlito-Regular.ttf"
    ));
    let mut run = text_run("fi ti WW", 1);
    run["ligatures"] = json!("standardContextual");
    run["commentIds"] = json!([1]);
    run["isInsertion"] = json!(true);
    run["highlight"] = json!("#FFFF00");
    for alignment in ["justify", "center", "right"] {
        let built = wrapped(&fixture, &run, alignment, 36.0);
        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        assert_eq!(runs[0].text, "fi ti");
        assert!(runs[0].glyphs.len() < 5);
        let space = runs[1];
        assert_eq!(space.text, " ");
        assert_eq!(space.attrs.doc_start, Some(6));
        assert_eq!(space.attrs.doc_end, Some(7));
        let glyph = &space.glyphs[0];
        let edge = right_edge(&runs[..1]);
        assert!((edge - glyph.x).abs() < 0.002);
        if alignment == "center" {
            let clusters = built.measure["lines"][0]["clusterAdvances"]
                .as_array()
                .unwrap();
            let advance = clusters.last().unwrap()["advance"].as_f64().unwrap();
            assert!((glyph.advance - advance).abs() < 0.002);
        } else {
            assert!((edge - FRAG_X - 36.0).abs() < 0.002);
            assert_eq!(glyph.advance, 0.003);
            assert_eq!(glyph.x, FRAG_X + 36.0);
        }
        assert!(glyph.x + glyph.advance > edge, "{alignment}");
        let caret = caret_rect(&list, 6).unwrap();
        assert_eq!(caret.x, glyph.x);
        let next = caret_rect(&list, 7).unwrap();
        assert_eq!(next.x, runs[2].glyphs[0].x);
        assert!(next.y > caret.y);
        let y = caret.y + caret.height / 2.0;
        assert_eq!(hit_test(&list, 0, 200.0, y), Some(7), "{alignment}");
        let selection = range_rects(&list, 6, 7);
        assert_eq!(selection.len(), 1);
        assert_eq!(selection[0].x, glyph.x);
        assert!((selection[0].width - glyph.advance.max(1.0)).abs() < 0.002);
        for primitive in &list.pages[0].primitives {
            if let Primitive::Decoration(d) = primitive
                && d.attrs.line_index == Some(0)
            {
                assert!(d.x.as_f64().unwrap() + d.w.as_f64().unwrap() <= edge + 0.002);
            }
        }
    }
}

#[test]
fn clicks_past_a_condensed_line_stop_before_its_zero_width_space() {
    let fixture = fixture(LATIN);
    let mut run = text_run("W ", 1);
    let natural = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let space = &natural.measure["lines"][0]["clusterAdvances"][1];
    run["letterSpacing"] = json!(-space["advance"].as_f64().unwrap());
    for alignment in ["left", "right"] {
        let attrs = json!({ "alignment": alignment });
        let built = build(&fixture, json!([run]), attrs, FRAG_WIDTH);
        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        assert_eq!(runs[1].text, " ");
        assert_eq!(runs[1].glyphs[0].advance, 0.0);
        let y = runs[1].glyphs[0].y;
        assert_eq!(hit_test(&list, 0, FRAG_X + FRAG_WIDTH + 20.0, y), Some(2));
    }
}

#[test]
fn final_multiple_and_condensed_spaces_stay_in_the_centered_run() {
    let fixture = fixture(LATIN);
    let cases = [
        ("a ", 0.0, true),
        ("a  ", 0.0, false),
        ("WWWW ", -6.0, false),
    ];
    for (text, spacing, final_line) in cases {
        let mut run = text_run(text, 1);
        run["ligatures"] = json!("standard");
        run["letterSpacing"] = json!(spacing);
        run["highlight"] = json!("#FFFF00");
        let mut runs = vec![run];
        if !final_line {
            let end = 1 + text.len() as i64;
            runs.push(json!({ "kind": "lineBreak", "pmStart": end }));
            runs.push(text_run("b", end + 1));
        }
        let built = build(
            &fixture,
            json!(runs),
            json!({ "alignment": "center" }),
            FRAG_WIDTH,
        );
        let list = painted(&fixture, &built);
        let first = glyph_runs(&list)[0];
        assert_eq!(first.text, text);
        let width = built.measure["lines"][0]["width"].as_f64().unwrap();
        assert!((first.glyphs[0].x - FRAG_X - (FRAG_WIDTH - width) / 2.0).abs() < 0.002);
    }
}

#[test]
fn excluded_wrap_spaces_count_toward_the_centered_line_width() {
    let fixture = fixture(LATIN);
    let mut footnote = text_run("1", 2);
    footnote["footnoteRefId"] = json!(1);
    let mut endnote = text_run("1", 2);
    endnote["endnoteRefId"] = json!(1);
    let tab = json!({ "kind": "tab", "pmStart": 2, "pmEnd": 3 });
    let field = json!({
        "kind": "field", "fieldType": "MERGEFIELD", "fallback": "x",
        "fontFamily": "Face", "fontSize": 12.0, "pmStart": 2, "pmEnd": 3
    });
    let image = json!({
        "kind": "image", "src": "inline.png", "width": 24.0, "height": 16.0,
        "displayMode": "inline", "pmStart": 2, "pmEnd": 3
    });
    let mut floating = image.clone();
    floating["displayMode"] = json!("float");
    floating["position"] = json!({});
    let cases = [
        ("rtl", "1", text_run("2", 2), "3 "),
        ("tab", "a", tab, "b "),
        ("field", "a", field, "b "),
        ("inline image", "a", image, "b "),
        ("floating image", "a", floating, "b "),
        ("footnote", "a", footnote, "b "),
        ("endnote", "a", endnote, "b "),
        ("mixed bidi", "a", text_run("שלום", 2), "b "),
        ("no-break space", "a", text_run("b", 2), "\u{a0} "),
    ];
    for (name, prefix, middle, suffix) in cases {
        let last = text_run(suffix, middle["pmEnd"].as_i64().unwrap());
        let end = last["pmEnd"].as_i64().unwrap();
        let mut next = text_run("שלום", end + 1);
        next["rtl"] = json!(true);
        let built = build(
            &fixture,
            json!([
                text_run(prefix, 1), middle, last,
                { "kind": "lineBreak", "pmStart": end }, next
            ]),
            json!({ "alignment": "center" }),
            FRAG_WIDTH,
        );
        let lines = built.measure["lines"].as_array().unwrap();
        assert_eq!(lines.len(), 2, "{name}");
        let slices = lines[0]["bidiSlices"].as_array().unwrap();
        assert_eq!(
            slices.iter().any(|slice| slice["bidiLevel"] != 0),
            name == "mixed bidi",
            "{name}"
        );
        let width = lines[0]["width"].as_f64().unwrap();
        let list = painted(&fixture, &built);
        let runs = glyph_runs(&list);
        let first = runs[0];
        assert_eq!(first.text, prefix, "{name}");
        let expected = FRAG_X + (FRAG_WIDTH - width) / 2.0;
        let x = first.glyphs[0].x;
        assert!((x - expected).abs() < 0.002, "{name}: {x} != {expected}");
        let space = runs
            .iter()
            .find(|run| run.attrs.doc_start == Some(end - 1))
            .expect(name);
        assert_eq!(space.text, " ", "{name}");
        let glyph = &space.glyphs[0];
        assert!(glyph.advance > 0.0, "{name}");
        let edge = glyph.x + glyph.advance;
        assert!((edge - expected - width).abs() < 0.002, "{name}");
    }
}

#[test]
fn latin_lines_paint_as_before_and_still_echo() {
    let fixture = fixture(LATIN);
    let built = build(
        &fixture,
        json!([text_run("office AV Wave", 1)]),
        json!({}),
        FRAG_WIDTH,
    );
    let (list, before) = (painted(&fixture, &built), reshaped(&fixture, &built));
    assert_eq!(glyph_runs(&list), glyph_runs(&before));
    assert_eq!(glyph_runs(&list).len(), "office AV Wave".chars().count());
    assert!(glyph_runs(&list).iter().all(|run| run.echo.is_some()));
}

fn capitals(text: &str, pm_start: i64) -> Value {
    let mut run = text_run(text, pm_start);
    run["allCaps"] = json!(true);
    run
}

fn browser_text(list: &DisplayList) -> Vec<String> {
    let texts = list.pages[0].primitives.iter();
    texts
        .filter_map(|primitive| match primitive {
            Primitive::Text(run) => Some(run.text.clone()),
            _ => None,
        })
        .collect()
}

/// Every text cluster of the measured first line starts and ends where it was measured.
fn assert_measured_places(built: &Built, runs: &[&GlyphRunPrimitive], start: f64) {
    for cluster in built.measure["lines"][0]["clusterAdvances"]
        .as_array()
        .unwrap()
    {
        let number = |key: &str| cluster[key].as_f64().unwrap();
        let run_start = built.input["measured"][0]["block"]["runs"]
            [cluster["runIndex"].as_u64().unwrap() as usize]["pmStart"]
            .as_i64()
            .unwrap();
        let position = run_start + number("startChar") as i64;
        let glyphs: Vec<_> = runs
            .iter()
            .flat_map(|run| run.glyphs.iter().map(move |glyph| (run, glyph)))
            .filter(|(run, glyph)| {
                let before = &run.text[..glyph.cluster as usize];
                run.attrs.doc_start.unwrap() + before.encode_utf16().count() as i64 == position
            })
            .map(|(_, glyph)| glyph)
            .collect();
        assert!(!glyphs.is_empty(), "nothing at {position}");
        let left = glyphs.iter().map(|glyph| glyph.x).fold(f64::MAX, f64::min);
        let width: f64 = glyphs.iter().map(|glyph| glyph.advance).sum();
        assert!(
            (left - start - number("xOffset")).abs() < 0.01,
            "{position}: {left}"
        );
        assert!(
            (width - number("advance")).abs() < 0.01,
            "{position}: {width}"
        );
    }
}

#[test]
fn capitals_paint_the_glyphs_of_the_capitals_where_they_were_measured() {
    let fixture = fixture(LATIN);
    let text = "Booking stra\u{df}e, 13";
    let built = build(&fixture, json!([capitals(text, 1)]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), Vec::<String>::new());
    let runs = glyph_runs(&list);
    let glyphs: Vec<u32> = runs.iter().flat_map(|run| ids(run)).collect();
    assert_eq!(
        glyphs,
        whole_ids(&fixture, "BOOKING STRASSE, 13", ShapeDirection::Ltr)
    );
    let source: String = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(source, text);
    assert!(runs.iter().all(|run| run.all_caps && run.echo.is_none()));
    assert_measured_places(&built, &runs, FRAG_X);
}

#[test]
fn capitals_follow_the_language_and_the_final_sigma() {
    let fixture = fixture(LATIN);
    for (text, language, expected) in [
        ("istanbul", "tr-TR", "\u{130}STANBUL"),
        ("istanbul", "en-US", "ISTANBUL"),
        (
            "\u{3bb}\u{3cc}\u{3b3}\u{3bf}\u{3c2}",
            "el-GR",
            "\u{39b}\u{38c}\u{393}\u{39f}\u{3a3}",
        ),
    ] {
        let mut run = capitals(text, 1);
        run["language"] = json!({ "latin": language });
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        assert_eq!(browser_text(&list), Vec::<String>::new());
        let runs = glyph_runs(&list);
        let glyphs: Vec<u32> = runs.iter().flat_map(|run| ids(run)).collect();
        assert_eq!(
            glyphs,
            whole_ids(&fixture, expected, ShapeDirection::Ltr),
            "{expected}"
        );
        assert_measured_places(&built, &runs, FRAG_X);
    }
}

#[test]
fn spaced_and_kerned_capitals_keep_their_measured_places() {
    let fixture = fixture(LATIN);
    for formatting in [
        json!({ "letterSpacing": 3.0 }),
        json!({ "letterSpacing": -1.0 }),
        json!({ "kerningMinPt": 8.0 }),
        json!({ "ligatures": "all", "contextualAlternates": true }),
        json!({ "underline": true, "strike": true, "highlight": "#ffff00" }),
    ] {
        let mut run = capitals("Tavern fi\u{df}", 1);
        run.as_object_mut()
            .unwrap()
            .extend(formatting.as_object().unwrap().clone());
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        assert_eq!(browser_text(&list), Vec::<String>::new(), "{formatting}");
        let runs = glyph_runs(&list);
        let glyphs: Vec<u32> = runs.iter().flat_map(|run| ids(run)).collect();
        assert_eq!(
            glyphs,
            whole_ids(&fixture, "TAVERN FISS", ShapeDirection::Ltr),
            "{formatting}"
        );
        assert_eq!(runs.len(), 10, "{formatting}");
        assert_measured_places(&built, &runs, FRAG_X);
    }
}

#[test]
fn a_justified_line_of_capitals_reaches_its_end() {
    let fixture = fixture(LATIN);
    let text = "the band plays two sets of forty five minutes with a break";
    let run = capitals(text, 1);
    let built = build(
        &fixture,
        json!([run]),
        json!({ "alignment": "justify" }),
        300.0,
    );
    assert!(built.measure["lines"].as_array().unwrap().len() > 1);
    let mut input = built.input.clone();
    input["layout"]["pages"][0]["fragments"][0]["width"] = json!(300.0);
    let list = list_of(&fixture, &input);
    assert_eq!(browser_text(&list), Vec::<String>::new());
    let runs = glyph_runs(&list);
    let first = runs[0].glyphs[0].y;
    let line: Vec<_> = runs
        .into_iter()
        .filter(|run| run.glyphs[0].y == first)
        .collect();
    let end = line
        .iter()
        .filter(|run| run.text != " ")
        .flat_map(|run| run.glyphs.iter())
        .map(|glyph| glyph.x + glyph.advance)
        .fold(f64::MIN, f64::max);
    assert!((end - FRAG_X - 300.0).abs() < 0.05, "{end}");
}

#[test]
fn capitals_beside_arabic_a_tab_and_a_field_keep_their_order() {
    let fixture = fixture(NASKH);
    let field = json!({
        "kind": "field", "fieldType": "MERGEFIELD", "fallback": "vii", "fontFamily": "Face",
        "fontSize": 12.0, "allCaps": true, "pmStart": 17, "pmEnd": 18
    });
    let runs = json!([
        capitals("page \u{633}\u{644}\u{627}\u{645} two", 1),
        { "kind": "tab", "fontFamily": "Face", "fontSize": 12.0, "pmStart": 14, "pmEnd": 15 },
        capitals("no", 15), field
    ]);
    let built = build(&fixture, runs, json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), Vec::<String>::new());
    let runs = glyph_runs(&list);
    let mut latin = String::new();
    for run in runs.iter().filter(|run| run.text.is_ascii()) {
        let upper = run.text.to_uppercase();
        let font = FontId::from_u32(run.font_id);
        let direction = ShapeDirection::Ltr;
        let shaped =
            shape_with_direction(&fixture.store, font, &upper, SIZE_PX, &KERN_OFF, direction);
        let expected: Vec<u32> = shaped.unwrap().iter().map(|glyph| glyph.glyph_id).collect();
        assert_eq!(ids(run), expected, "{upper}");
        latin += upper.trim();
    }
    assert_eq!(latin, "PAGETWONOVII");
    let arabic = runs.iter().find(|run| run.rtl == Some(true)).unwrap();
    assert_eq!(
        ids(arabic),
        whole_ids(
            &fixture,
            "\u{633}\u{644}\u{627}\u{645}",
            ShapeDirection::Rtl
        )
    );
}

#[test]
fn a_capital_the_face_lacks_comes_from_the_next_face() {
    let carlito = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
    let fixture = fixture(carlito);
    // Carlito draws U+0251 but not its capital, and only the letter of the capital of U+1E96.
    let text = "b\u{251}\u{1e96}z";
    let built = build(&fixture, json!([capitals(text, 1)]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), ["\u{1e96}"]);
    let faces: Vec<_> = glyph_runs(&list)
        .iter()
        .map(|run| (run.text.as_str(), run.font_id))
        .collect();
    let (face, next) = (fixture.face.to_u32(), fixture.latin.to_u32());
    assert_eq!(faces, [("b", face), ("\u{251}", next), ("z", face)]);
    for run in glyph_runs(&list) {
        assert!(run.glyphs.iter().all(|glyph| glyph.id != 0), "{}", run.text);
    }
}

#[test]
fn carets_clicks_and_ranges_follow_the_capitals() {
    let fixture = fixture(LATIN);
    let text = "wim stra\u{df}e";
    let built = build(&fixture, json!([capitals(text, 1)]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    let clusters = built.measure["lines"][0]["clusterAdvances"]
        .as_array()
        .unwrap();
    for cluster in clusters {
        let position = 1 + cluster["startChar"].as_i64().unwrap();
        let x = FRAG_X + cluster["xOffset"].as_f64().unwrap();
        let caret = caret_rect(&list, position).unwrap();
        assert!((caret.x - x).abs() < 0.01, "{position}: {} {x}", caret.x);
        assert_eq!(hit_test(&list, 0, x + 0.5, caret.y + 5.0), Some(position));
    }
    let width: f64 = range_rects(&list, 1, 12)
        .iter()
        .map(|rect| rect.width)
        .sum();
    let measured: f64 = clusters
        .iter()
        .map(|cluster| cluster["advance"].as_f64().unwrap())
        .sum();
    assert!((width - measured).abs() < 0.05, "{width} {measured}");
}

#[test]
fn capitals_with_an_effect_stay_with_the_browser() {
    let fixture = fixture(LATIN);
    for caps in ["allCaps", "smallCaps"] {
        for key in ["hidden", "textShadow", "textOutline", "emboss"] {
            let mut run = text_run("Word", 1);
            run[caps] = json!(true);
            run[key] = json!(true);
            let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
            let list = painted(&fixture, &built);
            assert_eq!(browser_text(&list).concat(), "Word", "{caps} {key}");
        }
    }
}

#[test]
fn a_letter_that_the_faces_of_the_capitals_lack_stays_with_the_browser() {
    let mut fixture = fixture(LATIN);
    let japanese = fixture.store.register(compressed(JAPANESE)).unwrap();
    let mut run = capitals("a\u{6f22}", 1);
    run["fontSlots"] = json!({ "ascii": "Face", "hAnsi": "Face", "eastAsia": "Kanji" });
    let block = json!({ "kind": "paragraph", "id": 0, "runs": [run], "attrs": {}, "pmStart": 1, "pmEnd": 3 });
    let chains = json!({ "face|0|0": [fixture.face.to_u32()], "kanji|0|0": [japanese.to_u32()] });
    let mut built = build(&fixture, json!([capitals("a", 1)]), json!({}), FRAG_WIDTH);
    let measure = ooxml_text::measure_paragraph_json(
        &fixture.store,
        &json!({
            "block": block, "maxWidth": FRAG_WIDTH, "fontChains": chains,
            "authoritativeShaping": true,
            "defaults": { "fontSize": 12.0, "fontFamily": "Face" }
        })
        .to_string(),
    );
    built.input["measured"][0]["block"] = block;
    built.input["measured"][0]["measure"] = serde_json::from_str(&measure.unwrap()).unwrap();
    built.input["fontChains"] = chains;
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), ["\u{6f22}"]);
    assert!(glyph_runs(&list).iter().all(|run| ids(run)[0] != 0));
}

#[test]
fn capitals_with_optional_ligatures_paint_letter_by_letter() {
    let carlito = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
    let fixture = fixture(carlito);
    let mut run = capitals("fi\u{1e96}t", 1);
    run["ligatures"] = json!("all");
    run["letterSpacing"] = json!(3.0);
    let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), ["\u{1e96}"]);
    let letters: Vec<_> = glyph_runs(&list)
        .iter()
        .map(|run| run.text.clone())
        .collect();
    assert_eq!(letters, ["f", "i", "t"]);
}

#[test]
fn a_field_in_capitals_of_two_faces_keeps_its_one_position() {
    let carlito = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
    let fixture = fixture(carlito);
    let field = json!({
        "kind": "field", "fieldType": "MERGEFIELD", "fallback": "b\u{251}z", "fontFamily": "Face",
        "fontSize": 12.0, "allCaps": true, "pmStart": 1, "pmEnd": 2
    });
    let runs = json!([field, text_run("next", 2)]);
    let built = build(&fixture, runs, json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), ["b\u{251}z"]);
    let runs = glyph_runs(&list);
    assert!(runs.iter().all(|run| run.attrs.doc_start >= Some(2)));
}

#[test]
fn a_scaled_letter_of_two_capitals_keeps_its_caret() {
    let fixture = fixture(LATIN);
    for text in ["\u{df}", "wim"] {
        let mut run = capitals(text, 1);
        run["horizontalScale"] = json!(25.0);
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        let mut x = FRAG_X;
        for (index, cluster) in built.measure["lines"][0]["clusterAdvances"]
            .as_array()
            .unwrap()
            .iter()
            .enumerate()
        {
            x += cluster["advance"].as_f64().unwrap();
            let caret = caret_rect(&list, index as i64 + 2).unwrap().x;
            assert!((caret - x).abs() < 0.01, "{text} {index}: {caret} {x}");
        }
        assert_eq!(browser_text(&list).is_empty(), text == "wim");
    }
}

#[test]
fn a_field_in_capitals_reads_left_to_right_in_a_right_to_left_paragraph() {
    let fixture = fixture(LATIN);
    let field = json!({
        "kind": "field", "fieldType": "MERGEFIELD", "fallback": "12", "fontFamily": "Face",
        "fontSize": 12.0, "allCaps": true, "pmStart": 1, "pmEnd": 2
    });
    let attrs = json!({ "bidi": true });
    for run in [field, capitals("12", 1)] {
        let built = build(&fixture, json!([run]), attrs.clone(), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        let mut seen = browser_text(&list).concat();
        for run in glyph_runs(&list) {
            assert!(run.glyphs.is_sorted_by_key(|glyph| glyph.cluster));
            seen += &run.text;
        }
        assert_eq!(seen, "12");
    }
}

#[test]
fn a_right_to_left_field_in_capitals_stays_one_text_of_the_browser() {
    let fixture = fixture(LATIN);
    for text in ["12", "אב 12"] {
        let mut built = field_result(&fixture, "MERGEFIELD", text, true);
        built.input["measured"][0]["block"]["runs"][0]["allCaps"] = json!(true);
        let list = painted(&fixture, &built);
        assert_eq!(browser_text(&list), [text]);
        assert!(glyph_runs(&list).is_empty(), "{text}");
    }
}

#[test]
fn a_reordered_field_in_capitals_answers_only_at_its_outer_edges() {
    let fixture = fixture(LATIN);
    let fields: [(&str, &[&str]); 4] = [
        ("Aא", &["A", "א"]),
        ("ab אב", &["ab ", "אב"]),
        ("אב 12", &["אב ", "12"]),
        ("אבג", &["אבג"]),
    ];
    for (text, pieces) in fields {
        let mut built = field_result(&fixture, "MERGEFIELD", text, false);
        built.input["measured"][0]["block"]["runs"][0]["allCaps"] = json!(true);
        let list = painted(&fixture, &built);
        assert!(browser_text(&list).is_empty(), "{text}");
        let runs = glyph_runs(&list);
        let texts: Vec<_> = runs.iter().map(|run| run.text.as_str()).collect();
        assert_eq!(texts, pieces);
        for run in &runs {
            let direction = if run.rtl == Some(true) {
                ShapeDirection::Rtl
            } else {
                ShapeDirection::Ltr
            };
            let painted = run.text.to_uppercase();
            assert_eq!(ids(run), whole_ids(&fixture, &painted, direction));
        }
        let glyphs = runs.iter().flat_map(|run| &run.glyphs);
        let left = glyphs.map(|glyph| glyph.x).fold(f64::MAX, f64::min);
        let right = right_edge(&runs);
        assert!(
            (caret_rect(&list, 1).unwrap().x - left).abs() < 0.01,
            "{text}"
        );
        assert!(
            (caret_rect(&list, 2).unwrap().x - right).abs() < 0.01,
            "{text}"
        );
        let selection = &range_rects(&list, 1, 2)[0];
        assert!((selection.width - (right - left)).abs() < 0.01, "{text}");
    }
}

#[test]
fn one_letter_of_a_field_in_capitals_follows_the_language_in_right_to_left_text() {
    let fixture = fixture(LATIN);
    let mut built = field_result(&fixture, "MERGEFIELD", "i", true);
    let run = &mut built.input["measured"][0]["block"]["runs"][0];
    run["allCaps"] = json!(true);
    run["language"] = json!({ "latin": "tr-TR", "bidi": "tr-TR" });
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), 1, "{runs:?}");
    assert_eq!(
        ids(runs[0]),
        whole_ids(&fixture, "\u{130}", ShapeDirection::Ltr)
    );
}

#[test]
fn a_joining_letter_that_every_face_lacks_stays_with_the_browser() {
    let fixture = fixture(NASKH);
    let run = capitals("\u{645}\u{717}\u{645}", 1);
    let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    assert_eq!(browser_text(&list), ["\u{717}"]);
    assert_eq!(glyph_runs(&list).len(), 2);
}

#[test]
fn scaled_capitals_of_two_faces_stay_together() {
    let carlito = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
    let fixture = fixture(carlito);
    let mut run = capitals("b\u{251}z", 1);
    run["horizontalScale"] = json!(150.0);
    let mut built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let line = &mut built.input["measured"][0]["measure"]["lines"][0];
    for places in ["clusterAdvances", "bidiSlices"] {
        line.as_object_mut().unwrap().remove(places);
    }
    assert_eq!(browser_text(&painted(&fixture, &built)), ["b\u{251}z"]);
}

#[test]
fn typed_and_made_capitals_have_one_size() {
    let fixture = fixture(LATIN);
    let mut run = capitals("Aa", 1);
    let complex = json!({ "ligatures": "all", "complexScript": true, "fontSizeCs": 24.0 });
    run.as_object_mut()
        .unwrap()
        .extend(complex.as_object().unwrap().clone());
    let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[0].size, runs[1].size);
}

fn small_capitals(text: &str, pm_start: i64) -> Value {
    let mut run = text_run(text, pm_start);
    run["smallCaps"] = json!(true);
    run
}

fn percentage(run: &GlyphRunPrimitive) -> Option<u8> {
    run.small_caps_scale.map(|scale| scale.get())
}

/// The drawing takes the face, the glyphs, the size and the places from the measure.
fn assert_drawn_as_measured<'a>(
    built: &Built,
    list: &'a DisplayList,
) -> Vec<&'a GlyphRunPrimitive> {
    assert_eq!(browser_text(list), Vec::<String>::new());
    let runs = glyph_runs(list);
    let packed = built.measure["lines"][0]["glyphRuns"].as_str().unwrap();
    let measured = unpack_glyph_runs(packed).unwrap();
    assert_eq!(runs.len(), measured.len());
    for (run, piece) in runs.iter().zip(&measured) {
        let glyphs: Vec<u32> = piece.glyphs.iter().map(|glyph| glyph.id).collect();
        assert_eq!((run.font_id, ids(run)), (piece.head.font_id, glyphs));
        let scale = piece.head.small_caps.then_some(80);
        assert_eq!(percentage(run), scale, "{}", run.text);
        assert!(run.small_caps);
        assert!(run.echo.is_none());
    }
    assert_measured_places(built, &runs, FRAG_X);
    runs
}

#[test]
fn a_word_in_small_capitals_is_selected_in_one_piece() {
    let fixture = fixture(LATIN);
    for size in [9.0, 10.5, 11.0, 12.0, 14.5] {
        let [plain, small] = [false, true].map(|small| {
            let mut runs = [
                text_run("the ", 1),
                text_run("Booking", 5),
                text_run(" end", 12),
            ];
            runs.iter_mut()
                .for_each(|run| run["fontSize"] = json!(size));
            runs[1]["smallCaps"] = json!(small);
            painted(
                &fixture,
                &build(&fixture, json!(runs), json!({}), FRAG_WIDTH),
            )
        });
        let text: String = glyph_runs(&small)
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        assert_eq!(text, "the Booking end");
        for (from, to) in [(5, 12), (6, 7), (5, 8), (1, 16)] {
            let [wanted, rects] = [&plain, &small].map(|list| range_rects(list, from, to));
            assert_eq!(
                (wanted.len(), rects.len()),
                (1, 1),
                "{size} pt, {from} to {to}"
            );
            assert_eq!(
                (rects[0].y, rects[0].height),
                (wanted[0].y, wanted[0].height)
            );
        }
        for at in 1..=16 {
            let [wanted, caret] = [&plain, &small].map(|list| caret_rect(list, at).unwrap());
            assert_eq!(
                (caret.y, caret.height),
                (wanted.y, wanted.height),
                "{size} pt, {at}"
            );
        }
    }
}

#[test]
fn small_capitals_across_a_line_end_are_selected_line_by_line() {
    let fixture = fixture(LATIN);
    let text = "Booking Booking Booking";
    for size in [9.0, 11.0, 12.0] {
        let [plain, small] = [text_run(text, 1), small_capitals(text, 1)].map(|mut run| {
            run["fontSize"] = json!(size);
            let built = build(&fixture, json!([run]), json!({}), size * 7.0);
            assert_eq!(built.measure["lines"].as_array().unwrap().len(), 3);
            painted(&fixture, &built)
        });
        for (from, to) in [(1, 24), (3, 20), (8, 9), (8, 12)] {
            let boxes = |list| -> Vec<(f64, f64)> {
                let rects = range_rects(list, from, to);
                rects.iter().map(|rect| (rect.y, rect.height)).collect()
            };
            assert_eq!(boxes(&small), boxes(&plain), "{size} pt, {from} to {to}");
        }
    }
}

#[test]
fn small_capitals_are_drawn_as_they_were_measured() {
    let roboto = include_bytes!("../../../packages/fonts/assets/Roboto-Regular.ttf");
    let carlito = include_bytes!("../../../packages/fonts/assets/Carlito-Regular.ttf");
    for (face, own) in [(LATIN, false), (carlito.as_slice(), false), (roboto, true)] {
        let fixture = fixture(face);
        for formatting in [
            json!({}),
            json!({ "letterSpacing": 3.0 }),
            json!({ "letterSpacing": -1.0 }),
            json!({ "kerningMinPt": 8.0 }),
            json!({ "ligatures": "all", "contextualAlternates": true }),
            json!({ "underline": true, "strike": true, "highlight": "#ffff00" }),
            json!({ "superscript": true }),
        ] {
            let text = "Tavern fi, Cafe\u{301} \u{e9}\u{df} 13";
            let mut run = small_capitals(text, 1);
            let formatting = formatting.as_object().unwrap();
            run.as_object_mut().unwrap().extend(formatting.clone());
            let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
            let list = painted(&fixture, &built);
            let runs = assert_drawn_as_measured(&built, &list);
            let source: String = runs.iter().map(|run| run.text.as_str()).collect();
            assert_eq!(source, text);
            assert_eq!(
                runs.iter().any(|run| run.small_caps_scale.is_some()),
                !own,
                "{formatting:?}"
            );
            assert!(runs.iter().all(|run| run.size == runs[0].size));
        }
    }
}

#[test]
fn small_letters_become_capitals_of_the_same_face() {
    let fixture = fixture(LATIN);
    let run = small_capitals("Booking stra\u{df}e 13", 1);
    let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    let pieces: Vec<_> = assert_drawn_as_measured(&built, &list)
        .iter()
        .map(|run| (run.text.as_str(), percentage(run), run.size, ids(run)))
        .collect();
    let capitals = |text: &str| whole_ids(&fixture, text, ShapeDirection::Ltr);
    assert_eq!(
        pieces,
        [
            ("B", None, 16.0, capitals("B")),
            ("ooking", Some(80), 16.0, capitals("OOKING")),
            (" ", None, 16.0, capitals(" ")),
            ("stra\u{df}e", Some(80), 16.0, capitals("STRASSE")),
            (" 13", None, 16.0, capitals(" 13")),
        ]
    );
}

#[test]
fn a_font_with_small_capitals_for_some_letters_scales_the_others() {
    let montserrat = include_bytes!("../../../packages/fonts/assets/Montserrat-Regular.ttf");
    let fixture = fixture(montserrat);
    let run = small_capitals("a\u{431}a", 1);
    let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let list = painted(&fixture, &built);
    let small: Vec<bool> = assert_drawn_as_measured(&built, &list)
        .iter()
        .map(|run| run.small_caps_scale.is_some())
        .collect();
    assert_eq!(small, [false, true, false]);
}

#[test]
fn small_capitals_take_the_face_and_the_size_of_their_slot() {
    let roboto = include_bytes!("../../../packages/fonts/assets/Roboto-Regular.ttf");
    let fixture = fixture(roboto);
    let chains =
        json!({ "face|0|0": [fixture.latin.to_u32()], "other|0|0": [fixture.face.to_u32()] });
    for (formatting, face, size) in [
        (
            json!({ "fontSlots": { "ascii": "Other", "hAnsi": "Other" } }),
            fixture.face,
            16.0,
        ),
        (
            json!({ "complexScript": true, "fontSizeCs": 8.4 }),
            fixture.latin,
            11.2,
        ),
    ] {
        let mut run = small_capitals("Word", 1);
        run.as_object_mut()
            .unwrap()
            .extend(formatting.as_object().unwrap().clone());
        let built = build_with_chains(
            &fixture,
            json!([run]),
            json!({}),
            FRAG_WIDTH,
            chains.clone(),
        );
        let list = painted(&fixture, &built);
        for run in assert_drawn_as_measured(&built, &list) {
            assert_eq!(run.font_id, face.to_u32());
            assert!((run.size - size).abs() < 0.001, "{}", run.size);
        }
    }
}

/// No supplied font has Adlam, so its measured glyphs are made up.
#[test]
fn small_capitals_of_a_joining_script_keep_their_measured_size() {
    let fixture = fixture(LATIN);
    let run = small_capitals("\u{1e922}\u{1e923}", 1);
    let mut built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let line = &mut built.input["measured"][0]["measure"]["lines"][0];
    let mut packed = GlyphRunWriter::default();
    for mut run in unpack_glyph_runs(line["glyphRuns"].as_str().unwrap()).unwrap() {
        run.glyphs.iter_mut().for_each(|glyph| glyph.id = 36);
        packed.push(run.head, &run.glyphs);
    }
    line["glyphRuns"] = json!(packed.finish());
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert!(!runs.is_empty());
    assert!(
        runs.iter()
            .all(|run| percentage(run) == Some(80) && ids(run)[0] == 36)
    );
}

#[test]
fn carets_clicks_and_ranges_follow_small_capitals() {
    let fixture = fixture(LATIN);
    let text = "Wim Stra\u{df}e";
    for formatting in [
        json!({}),
        json!({ "horizontalScale": 150.0 }),
        json!({ "horizontalScale": 25.0 }),
        json!({ "letterSpacing": 4.0 }),
    ] {
        let mut run = small_capitals(text, 1);
        run.as_object_mut()
            .unwrap()
            .extend(formatting.as_object().unwrap().clone());
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        assert_eq!(browser_text(&list), Vec::<String>::new());
        let clusters = built.measure["lines"][0]["clusterAdvances"]
            .as_array()
            .unwrap();
        for cluster in clusters {
            let position = 1 + cluster["startChar"].as_i64().unwrap();
            let x = FRAG_X + cluster["xOffset"].as_f64().unwrap();
            let caret = caret_rect(&list, position).unwrap();
            assert!(
                (caret.x - x).abs() < 0.01,
                "{formatting} {position}: {} {x}",
                caret.x
            );
            assert_eq!(hit_test(&list, 0, x + 0.3, caret.y + 5.0), Some(position));
        }
        let end: f64 = clusters
            .iter()
            .map(|cluster| cluster["advance"].as_f64().unwrap())
            .sum();
        let caret = caret_rect(&list, 1 + text.chars().count() as i64).unwrap();
        assert!(
            (caret.x - FRAG_X - end).abs() < 0.05,
            "{formatting}: {} {end}",
            caret.x
        );
    }
}

#[test]
fn a_justified_line_of_small_capitals_reaches_its_end() {
    let fixture = fixture(LATIN);
    let text = "The Band plays two sets of forty five minutes with a break";
    let attrs = json!({ "alignment": "justify" });
    let built = build(&fixture, json!([small_capitals(text, 1)]), attrs, 300.0);
    assert!(built.measure["lines"].as_array().unwrap().len() > 1);
    let mut input = built.input.clone();
    input["layout"]["pages"][0]["fragments"][0]["width"] = json!(300.0);
    let list = list_of(&fixture, &input);
    assert_eq!(browser_text(&list).concat().trim(), "");
    let runs = glyph_runs(&list);
    let end = runs
        .iter()
        .flat_map(|run| run.glyphs.iter().map(move |glyph| (run, glyph)))
        .filter(|(run, glyph)| {
            glyph.y == runs[0].glyphs[0].y && !run.text[glyph.cluster as usize..].starts_with(' ')
        })
        .map(|(_, glyph)| glyph.x + glyph.advance)
        .fold(f64::MIN, f64::max);
    assert!((end - FRAG_X - 300.0).abs() < 0.05, "{end}");
}

#[test]
fn capitals_win_over_small_capitals() {
    let fixture = fixture(LATIN);
    let field = json!({
        "kind": "field", "fieldType": "MERGEFIELD", "fallback": "Bz", "fontFamily": "Face",
        "fontSize": 12.0, "allCaps": true, "smallCaps": true, "pmStart": 1, "pmEnd": 2
    });
    let built = build(
        &fixture,
        json!([field, text_run("", 2)]),
        json!({}),
        FRAG_WIDTH,
    );
    let list = painted(&fixture, &built);
    let runs = glyph_runs(&list);
    assert_eq!(ids(runs[0]), whole_ids(&fixture, "BZ", ShapeDirection::Ltr));
    assert_eq!(runs[0].small_caps_scale, None);
}

#[test]
fn small_capitals_without_measured_letters_stay_with_the_browser() {
    let fixture = fixture(NASKH);
    let field = |text: &str| {
        json!({
            "kind": "field", "fieldType": "MERGEFIELD", "fallback": text, "fontFamily": "Face",
            "fontSize": 12.0, "smallCaps": true, "pmStart": 1, "pmEnd": 2
        })
    };
    for (run, bidi, stays) in [
        (field("Bz"), false, "Bz"),
        (field("12"), true, "12"),
        (small_capitals("\u{645}\u{717}\u{645}", 1), false, "\u{717}"),
    ] {
        let built = build(&fixture, json!([run]), json!({ "bidi": bidi }), FRAG_WIDTH);
        assert_eq!(browser_text(&painted(&fixture, &built)), [stays]);
    }
}

#[test]
fn a_line_without_letter_places_keeps_all_of_its_small_capitals() {
    let fixture = fixture(LATIN);
    let run = small_capitals("Booking", 1);
    let mut built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
    let line = &mut built.input["measured"][0]["measure"]["lines"][0];
    for places in ["clusterAdvances", "bidiSlices"] {
        line.as_object_mut().unwrap().remove(places);
    }
    assert_eq!(browser_text(&painted(&fixture, &built)), ["Booking"]);
}

#[test]
fn scaled_small_capitals_have_one_size() {
    for (face, text, small) in [
        (LATIN, "stra\u{df}e", true),
        (NASKH, "\u{645}\u{64e}\u{631}", false),
    ] {
        let fixture = fixture(face);
        let mut run = small_capitals(text, 1);
        run["horizontalScale"] = json!(150.0);
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        assert_eq!(browser_text(&list), Vec::<String>::new());
        let expected = small.then_some(80);
        let runs = glyph_runs(&list);
        assert!(runs.iter().all(|run| percentage(run) == expected), "{text}");
        assert!(runs.iter().any(|run| run.glyphs.len() == 2), "{text}");
    }
}

#[test]
fn lines_and_marks_follow_the_size_of_small_capitals() {
    let fixture = fixture(LATIN);
    let decorations = |formatting: Value| -> Vec<Value> {
        let mut run = small_capitals("Word", 1);
        let marks = json!({ "underline": true, "strike": true, "highlight": "#ffff00" });
        for part in [formatting, marks] {
            run.as_object_mut()
                .unwrap()
                .extend(part.as_object().unwrap().clone());
        }
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        let primitives = serde_json::to_value(&list.pages[0].primitives).unwrap();
        let parts = primitives.as_array().unwrap().iter();
        parts
            .filter(|part| part["kind"] == "decoration")
            .map(|part| json!([part["deco"], part["y"], part["h"], part["x"], part["w"]]))
            .collect()
    };
    let complex = json!({ "complexScript": true, "fontSize": 9.0, "fontSizeCs": 36.0 });
    let drawn = decorations(complex);
    assert!(drawn.len() >= 3);
    assert_eq!(drawn, decorations(json!({ "fontSize": 36.0 })));
}

#[test]
fn small_capitals_with_a_dashed_outline_stay_with_the_browser() {
    let fixture = fixture(LATIN);
    for (dash, stays) in [
        (json!("sysDash"), true),
        (json!("solid"), false),
        (json!(null), false),
    ] {
        let mut run = small_capitals("Word", 1);
        run["modernEffects"] = json!({ "textOutline": { "width": 1.0, "dash": dash } });
        let built = build(&fixture, json!([run]), json!({}), FRAG_WIDTH);
        let list = painted(&fixture, &built);
        let expected = if stays { "Word" } else { "" };
        assert_eq!(browser_text(&list).concat(), expected, "{dash}");
    }
}

fn assert_number_right_of_letters(font: &[u8], letters: &str, number: &str) {
    let fixture = fixture(font);
    let label = format!("{letters}{number}");
    let digit = number.find(|ch: char| ch.is_ascii_digit()).unwrap();
    let marked = format!("{letters}{}\u{200e}{}", &number[..digit], &number[digit..]);
    for hanging in [0.0, 72.0] {
        let built = build(
            &fixture,
            json!([text_run("Item", 1)]),
            json!({
                "listMarker": label, "listMarkerDrawn": marked,
                "listMarkerFontFamily": "Face", "listMarkerFontSize": 12,
                "indent": {"left": hanging, "hanging": hanging}
            }),
            FRAG_WIDTH,
        );
        let list = painted(&fixture, &built);
        if hanging > 0.0 {
            let text = list.pages[0]
                .primitives
                .iter()
                .find_map(|primitive| match primitive {
                    Primitive::Text(run) if run.attrs.list_marker == Some(true) => Some(run),
                    _ => None,
                })
                .unwrap();
            assert_eq!(text.text, label);
            assert_eq!(text.paint_text.as_deref(), Some(&marked));
            continue;
        }
        let runs: Vec<_> = glyph_runs(&list)
            .into_iter()
            .filter(|run| run.attrs.list_marker == Some(true))
            .collect();
        let texts: Vec<_> = runs.iter().map(|run| run.text.as_str()).collect();
        assert_eq!(texts.concat(), label);
        assert_eq!(texts[0], letters);
        for run in &runs {
            assert!(!run.glyphs.is_empty());
            for glyph in &run.glyphs {
                assert_ne!(glyph.id, 0);
                assert!(run.text[glyph.cluster as usize..].chars().next().is_some());
            }
        }
        let left_of = |text: &str| {
            let (from, to) = (label.find(text).unwrap(), label.len());
            let mut start = 0;
            runs.iter()
                .flat_map(|run| {
                    let offset = start;
                    start += run.text.len();
                    run.glyphs.iter().filter(move |glyph| {
                        (from..to).contains(&(offset + glyph.cluster as usize))
                    })
                })
                .map(|glyph| glyph.x)
                .fold(f64::INFINITY, f64::min)
        };
        let letters_end = right_edge(&runs[..1]);
        assert!(left_of(&number[digit..]) >= letters_end - 0.01);
    }
}

#[test]
fn a_marked_label_paints_its_number_to_the_right_of_its_letters() {
    assert_number_right_of_letters(LATIN, "אבג", "1");
    assert_number_right_of_letters(LATIN, "אבג", " 1.2)");
    assert_number_right_of_letters(NASKH, "ابج", "12.");
}
