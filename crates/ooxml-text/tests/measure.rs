//! Integration tests for the paragraph measurement pipeline against the
//! vendored Liberation Sans fixture (see `tests/ooxml_text.rs` for the
//! hand-computed table values these expectations derive from).
//!
//! At 12pt (16px) with upem 2048 the scale is 1/128, so all expected
//! values below are dyadic and exact in f32 unless noted:
//!   '0' = 1139/128 = 8.8984375     ' ' = 569/128 = 4.4453125
//!   'A' = 1366/128 = 10.671875
//!   ascent  = 16 × (1854+67)/2048 = 15.0078125
//!   descent = 16 ×  434/2048      =  3.390625
//!   single line = 16 × (1854+434+67)/2048 = 18.3984375
//!   The hhea line gap rides above the ascender, inside the ascent.
//!
//! Because the numbers are exact, expectations are written as literal
//! arithmetic rather than tolerances, and wrap behaviour is pinned by feeding
//! a width one pixel either side of a computed threshold. Tests run through
//! [`measure_paragraph_json`], so they also pin the serialized field names and
//! the omission of unset optional fields.
//!
//! The numbered sections run from the core wrap and spacing rules through
//! tabs, fields, list markers, images, small caps, bidi, indents and float
//! exclusion zones.
//!
//! `tests/fixtures/line-spacing-baseline.docx` carries the line rules that
//! sections 6a–6c pin, for opening in Word beside these expectations.

use ooxml_text::{
    FontId, FontStore, ParagraphExtentOut, TypesetRowOut, measure_paragraph, measure_paragraph_json,
};
use serde_json::{Value, json};

const FIXTURE: &[u8] = include_bytes!("fonts/LiberationSans-Regular.ttf");
const NOTO_NASKH_ARABIC: &[u8] =
    include_bytes!("../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf");

const W0: f64 = 1139.0 / 128.0;
const SP: f64 = 569.0 / 128.0;
const WA: f64 = 1366.0 / 128.0;
const ASC: f64 = 15.0078125;
const DESC: f64 = 3.390625;
const LH: f64 = ASC + DESC;

fn store() -> FontStore {
    let mut s = FontStore::new();
    s.register(FIXTURE.to_vec()).expect("fixture registers");
    s
}

fn arabic_store() -> FontStore {
    let mut s = FontStore::new();
    s.register(NOTO_NASKH_ARABIC.to_vec())
        .expect("Arabic fixture registers");
    s
}

/// Measure runs at `max_width` with the standard single-font chain.
fn measure(runs: Value, max_width: f64) -> Result<Value, String> {
    measure_with(json!({ "kind": "paragraph", "runs": runs }), max_width)
}

fn measure_with(block: Value, max_width: f64) -> Result<Value, String> {
    measure_with_shaping(block, max_width, false)
}

fn measure_with_shaping(
    block: Value,
    max_width: f64,
    authoritative_shaping: bool,
) -> Result<Value, String> {
    let input = json!({
        "block": block,
        "maxWidth": max_width,
        "fontChains": { "liberation sans|0|0": [0] },
        "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" },
        "authoritativeShaping": authoritative_shaping
    });
    let out = measure_paragraph_json(&store(), &input.to_string())?;
    Ok(serde_json::from_str(&out).expect("output is valid JSON"))
}

fn measure_arabic(runs: Value, max_width: f64) -> Result<Value, String> {
    let input = json!({
        "block": { "kind": "paragraph", "runs": runs, "attrs": { "bidi": true } },
        "maxWidth": max_width,
        "fontChains": { "noto naskh arabic|0|0": [0] },
        "defaults": { "fontSize": 12.0, "fontFamily": "Noto Naskh Arabic" }
    });
    let out = measure_paragraph_json(&arabic_store(), &input.to_string())?;
    Ok(serde_json::from_str(&out).expect("output is valid JSON"))
}

fn approx(actual: f64, expected: f64, what: &str) {
    assert!(
        (actual - expected).abs() < 1e-3,
        "{what}: expected {expected}, got {actual}"
    );
}

fn spans(v: &Value) -> Vec<(u64, u64, u64, u64)> {
    v["lines"]
        .as_array()
        .unwrap()
        .iter()
        .map(|l| {
            (
                l["headRun"].as_u64().unwrap(),
                l["headChar"].as_u64().unwrap(),
                l["tailRun"].as_u64().unwrap(),
                l["tailChar"].as_u64().unwrap(),
            )
        })
        .collect()
}

// 1. single line fits: one TypesetRow covering the whole run
#[test]
fn single_line_fits() {
    let v = measure(json!([{ "kind": "text", "text": "0 0 0" }]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 5)]);
    let line = &v["lines"][0];
    approx(
        line["width"].as_f64().unwrap(),
        3.0 * W0 + 2.0 * SP,
        "width",
    );
    approx(line["ascent"].as_f64().unwrap(), ASC, "ascent");
    approx(line["descent"].as_f64().unwrap(), DESC, "descent");
    approx(line["lineHeight"].as_f64().unwrap(), LH, "lineHeight");
    approx(v["totalHeight"].as_f64().unwrap(), LH, "totalHeight");
}

// 2. forced wrap keeps the trailing space in the first line's width
#[test]
fn wrap_at_space_keeps_trailing_space_in_line_width() {
    let v = measure(json!([{ "kind": "text", "text": "00 00" }]), 30.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 3), (0, 3, 0, 5)]);
    let lines = v["lines"].as_array().unwrap();
    approx(
        lines[0]["width"].as_f64().unwrap(),
        2.0 * W0 + SP,
        "line 1 width includes the trailing space",
    );
    approx(
        lines[1]["width"].as_f64().unwrap(),
        2.0 * W0,
        "line 2 width",
    );
    approx(v["totalHeight"].as_f64().unwrap(), 2.0 * LH, "totalHeight");
}

#[test]
fn words_wrap_on_subpixel_overflow() {
    let text = json!([{ "kind": "text", "text": "00 00" }]);
    let width = 4.0 * W0 + SP;
    for overflow in [0.01, 0.05, 0.25] {
        let value = measure(text.clone(), width - overflow).unwrap();
        assert_eq!(spans(&value), vec![(0, 0, 0, 3), (0, 3, 0, 5)]);
    }
    let value = measure(text, width).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 5)]);
}

#[test]
fn unbreakable_words_wrap_on_subpixel_overflow() {
    let text = json!([{ "kind": "text", "text": "000" }]);
    let value = measure(text.clone(), 3.0 * W0 - 0.05).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 2), (0, 2, 0, 3)]);
    let value = measure(text, 3.0 * W0).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 3)]);
}

#[test]
fn trailing_spaces_can_overhang_without_wrapping_the_word() {
    for spaces in [" ", "   "] {
        let text = format!("0 00{spaces}0");
        let value = measure(json!([{ "kind": "text", "text": text }]), 3.0 * W0 + SP).unwrap();
        let end = 4 + spaces.len() as u64;
        assert_eq!(spans(&value), vec![(0, 0, 0, end), (0, end, 0, end + 1)]);
        approx(
            value["lines"][0]["width"].as_f64().unwrap(),
            3.0 * W0 + (spaces.len() + 1) as f64 * SP,
            "retained whitespace advance",
        );
    }
    let value = measure(json!([{ "kind": "text", "text": "00 " }]), 2.0 * W0).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 3)]);
    let value = measure(json!([{ "kind": "text", "text": "0000   " }]), 2.0 * W0).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 2), (0, 2, 0, 7)]);
    let value = measure(json!([{ "kind": "text", "text": "00\u{00a0}" }]), 2.0 * W0).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 2), (0, 2, 0, 3)]);
}

#[test]
fn trailing_ideographic_spaces_overhang_like_ascii_spaces() {
    const W_IDEO: f64 = 16.0;
    let value = measure(json!([{ "kind": "text", "text": "00\u{3000}" }]), 2.0 * W0).unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 3)]);
    approx(
        value["lines"][0]["width"].as_f64().unwrap(),
        2.0 * W0 + W_IDEO,
        "retained ideographic advance",
    );
    let value = measure(
        json!([{ "kind": "text", "text": "00\u{3000}\u{3000}\u{3000}" }]),
        2.0 * W0,
    )
    .unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 5)]);
    approx(
        value["lines"][0]["width"].as_f64().unwrap(),
        2.0 * W0 + 3.0 * W_IDEO,
        "retained ideographic advances",
    );
}

#[test]
fn ideographic_space_breaks_words_keeping_full_advance() {
    const W_IDEO: f64 = 16.0;
    let value = measure(
        json!([{ "kind": "text", "text": "00\u{3000}00" }]),
        2.0 * W0 + 1.0,
    )
    .unwrap();
    assert_eq!(spans(&value), vec![(0, 0, 0, 3), (0, 3, 0, 5)]);
    let lines = value["lines"].as_array().unwrap();
    approx(
        lines[0]["width"].as_f64().unwrap(),
        2.0 * W0 + W_IDEO,
        "first line keeps the trailing ideographic advance",
    );
    approx(
        lines[1]["width"].as_f64().unwrap(),
        2.0 * W0,
        "second line width",
    );
}

#[test]
fn justified_text_does_not_compress_ideographic_spaces() {
    const W_IDEO: f64 = 16.0;
    let natural = 12.0 * W0 + 3.0 * W_IDEO;
    let minimum = natural - 0.25 * 3.0 * W_IDEO;
    for (alignment, width, expected_lines) in [
        ("justify", natural, 1),
        ("justify", minimum, 2),
        ("left", minimum, 2),
    ] {
        let input = json!({
            "block":{"kind":"paragraph","runs":[{"kind":"text","text":"000\u{3000}000\u{3000}000\u{3000}000"}],"attrs":{"alignment":alignment}},
            "maxWidth":width,"fontChains":{"liberation sans|0|0":[0]},
            "defaults":{"fontFamily":"Liberation Sans","fontSize":12},"authoritativeShaping":true
        });
        let measured: Value =
            serde_json::from_str(&measure_paragraph_json(&store(), &input.to_string()).unwrap())
                .unwrap();
        assert_eq!(
            measured["lines"].as_array().unwrap().len(),
            expected_lines,
            "{alignment} at {width}"
        );
    }
    let input = json!({
        "block":{"kind":"paragraph","runs":[{"kind":"text","text":"000\u{3000}000\u{3000}000\u{3000}000"}]},
        "maxWidth":natural,"fontChains":{"liberation sans|0|0":[0]},
        "defaults":{"fontFamily":"Liberation Sans","fontSize":12},"authoritativeShaping":true
    });
    let measured: Value =
        serde_json::from_str(&measure_paragraph_json(&store(), &input.to_string()).unwrap())
            .unwrap();
    approx(
        measured["lines"][0]["clusterAdvances"][3]["advance"]
            .as_f64()
            .unwrap(),
        W_IDEO,
        "ideographic advance uncompressed",
    );
}

#[test]
fn justified_mixed_ascii_and_trailing_ideographic_keeps_spaces_uncompressed() {
    const W_IDEO: f64 = 16.0;
    let natural = 12.0 * W0 + 3.0 * SP;
    for trailing in ["\u{3000}", "\u{3000}\u{3000}"] {
        let count = trailing.chars().count() as f64;
        let text = format!("000 000 000 000{trailing}");
        let input = json!({
            "block":{"kind":"paragraph","runs":[{"kind":"text","text":text}],"attrs":{"alignment":"justify"}},
            "maxWidth":natural,"fontChains":{"liberation sans|0|0":[0]},
            "defaults":{"fontFamily":"Liberation Sans","fontSize":12},"authoritativeShaping":true
        });
        let measured: Value =
            serde_json::from_str(&measure_paragraph_json(&store(), &input.to_string()).unwrap())
                .unwrap();
        assert_eq!(
            measured["lines"].as_array().unwrap().len(),
            1,
            "trailing {count}"
        );
        let line = &measured["lines"][0];
        approx(
            line["width"].as_f64().unwrap(),
            natural + count * W_IDEO,
            "full width retained",
        );
        for idx in [3, 7, 11] {
            approx(
                line["clusterAdvances"][idx]["advance"].as_f64().unwrap(),
                SP,
                "ascii space uncompressed",
            );
        }
        approx(
            line["clusterAdvances"][0]["advance"].as_f64().unwrap(),
            W0,
            "unchanged glyph advance",
        );
        let base = 15;
        for offset in 0..count as usize {
            approx(
                line["clusterAdvances"][base + offset]["advance"]
                    .as_f64()
                    .unwrap(),
                W_IDEO,
                "trailing ideographic advance",
            );
        }
    }
}

#[test]
fn ideographic_space_only_run_measures_like_empty_paragraph() {
    for text in ["\u{3000}", "\u{3000}\u{3000}"] {
        let v = measure(json!([{ "kind": "text", "text": text }]), 200.0).unwrap();
        assert_eq!(spans(&v), vec![(0, 0, 0, 0)]);
        assert_eq!(v["lines"][0]["width"].as_f64().unwrap(), 0.0);
    }
}

#[test]
fn justified_text_compresses_spaces_before_wrapping() {
    let natural = 12.0 * W0 + 3.0 * SP;
    let minimum = natural - 0.25 * 3.0 * SP;
    for (alignment, width, expected_lines) in [
        ("left", minimum, 2),
        ("justify", minimum, 1),
        ("justify", minimum - 1.0, 2),
    ] {
        let input = json!({
            "block":{"kind":"paragraph","runs":[{"kind":"text","text":"000 000 000 000"}],"attrs":{"alignment":alignment}},
            "maxWidth":width,"fontChains":{"liberation sans|0|0":[0]},
            "defaults":{"fontFamily":"Liberation Sans","fontSize":12},"authoritativeShaping":true
        });
        let measured: Value =
            serde_json::from_str(&measure_paragraph_json(&store(), &input.to_string()).unwrap())
                .unwrap();
        assert_eq!(measured["lines"].as_array().unwrap().len(), expected_lines);
        if expected_lines == 1 {
            let line = &measured["lines"][0];
            approx(
                line["width"].as_f64().unwrap(),
                width,
                "compressed line width",
            );
            approx(
                line["clusterAdvances"][3]["advance"].as_f64().unwrap(),
                SP * 0.75,
                "compressed space",
            );
            approx(
                line["clusterAdvances"][0]["advance"].as_f64().unwrap(),
                W0,
                "unchanged glyph advance",
            );
        }
    }
}

#[test]
fn default_space_shrink_limit_preserves_non_docx_measurement() {
    let width = 12.0 * W0 + (1.0 - 0.22) * 3.0 * SP;
    let mut input = json!({
        "block": {"kind": "paragraph", "runs": [{"kind": "text", "text": "000 000 000 000"}],
                  "attrs": {"alignment": "justify"}},
        "maxWidth": width, "fontChains": {"liberation sans|0|0": [0]},
        "defaults": {"fontFamily": "Liberation Sans", "fontSize": 12},
        "authoritativeShaping": true
    });
    for limit in [None, Some(0.25), Some(0.0)] {
        input["compat"] = json!({"spaceShrinkLimit": limit});
        let out = measure_paragraph_json(&store(), &input.to_string()).unwrap();
        let out: Value = serde_json::from_str(&out).unwrap();
        assert_eq!(
            out["lines"].as_array().unwrap().len(),
            if limit == Some(0.0) { 2 } else { 1 }
        );
        if limit != Some(0.0) {
            approx(
                out["lines"][0]["width"].as_f64().unwrap(),
                width,
                "line width",
            );
        }
    }
}

fn measure_aligned(text: &str, alignment: &str, width: f64) -> Value {
    let input = json!({
        "block": {"kind": "paragraph", "runs": [{"kind": "text", "text": text}],
                  "attrs": {"alignment": alignment}},
        "maxWidth": width, "fontChains": {"liberation sans|0|0": [0]},
        "defaults": {"fontFamily": "Liberation Sans", "fontSize": 12},
        "authoritativeShaping": true
    });
    serde_json::from_str(&measure_paragraph_json(&store(), &input.to_string()).unwrap()).unwrap()
}

const SIX_WORDS_THEN_SHORT: &str = "000 000 000 000 000 000 0";

fn short_word_overflow_width(overflow: f64) -> f64 {
    19.0 * W0 + 6.0 * SP - overflow
}

#[test]
fn justified_short_word_moves_down_when_overflow_exceeds_half_the_stretch() {
    let width = short_word_overflow_width(1.25 * SP);
    let v = measure_aligned(SIX_WORDS_THEN_SHORT, "justify", width);
    assert_eq!(spans(&v), vec![(0, 0, 0, 24), (0, 24, 0, 25)]);
    let first = &v["lines"][0];
    approx(
        first["clusterAdvances"][3]["advance"].as_f64().unwrap(),
        SP,
        "pushed-down word leaves the spaces uncompressed",
    );
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        W0,
        "last line keeps its natural width",
    );
}

#[test]
fn justified_short_word_stays_by_compressing_when_overflow_is_small() {
    let width = short_word_overflow_width(0.5 * SP);
    let v = measure_aligned(SIX_WORDS_THEN_SHORT, "justify", width);
    assert_eq!(spans(&v), vec![(0, 0, 0, 25)]);
    let line = &v["lines"][0];
    approx(line["width"].as_f64().unwrap(), width, "compressed width");
    approx(
        line["clusterAdvances"][3]["advance"].as_f64().unwrap(),
        SP - 0.5 * SP / 6.0,
        "compressed space",
    );
}

#[test]
fn justified_acceptance_excludes_the_line_trailing_space() {
    let width = short_word_overflow_width(0.85 * SP);
    let v = measure_aligned(SIX_WORDS_THEN_SHORT, "justify", width);
    assert_eq!(spans(&v), vec![(0, 0, 0, 25)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        width,
        "compressed width",
    );
}

#[test]
fn justified_acceptance_excludes_the_word_trailing_space() {
    let width = short_word_overflow_width(0.5 * SP);
    let v = measure_aligned("000 000 000 000 000 000 0 000", "justify", width);
    assert_eq!(spans(&v), vec![(0, 0, 0, 26), (0, 26, 0, 29)]);
    approx(
        v["lines"][0]["clusterAdvances"][3]["advance"]
            .as_f64()
            .unwrap(),
        SP - 0.5 * SP / 6.0,
        "compressed space",
    );
}

#[test]
fn justified_acceptance_keeps_a_word_split_across_runs_together() {
    let width = 20.0 * W0 + 6.0 * SP - 0.85 * SP;
    let measure_runs = |runs: Value| {
        let input = json!({
            "block": {"kind": "paragraph", "runs": runs, "attrs": {"alignment": "justify"}},
            "maxWidth": width, "fontChains": {"liberation sans|0|0": [0]},
            "defaults": {"fontFamily": "Liberation Sans", "fontSize": 12},
            "authoritativeShaping": true
        });
        let out = measure_paragraph_json(&store(), &input.to_string()).unwrap();
        serde_json::from_str::<Value>(&out).unwrap()
    };
    let whole = measure_runs(json!([{"kind": "text", "text": "000 000 000 000 000 000 00"}]));
    let split = measure_runs(json!([
        {"kind": "text", "text": "000 000 000 000 000 000 0"},
        {"kind": "text", "text": "0"}
    ]));
    assert_eq!(spans(&whole), vec![(0, 0, 0, 26)]);
    assert_eq!(spans(&split), vec![(0, 0, 1, 1)]);
}

#[test]
fn natural_fit_keeps_the_exact_slack_comparison() {
    let v = measure_aligned(SIX_WORDS_THEN_SHORT, "left", f64::from(195.741_18_f32));
    assert_eq!(spans(&v), vec![(0, 0, 0, 25)]);
}

#[test]
fn shrink_acceptance_leaves_unjustified_and_natural_lines_alone() {
    for overflow in [0.5 * SP, 1.25 * SP] {
        let width = short_word_overflow_width(overflow);
        let v = measure_aligned(SIX_WORDS_THEN_SHORT, "left", width);
        assert_eq!(spans(&v), vec![(0, 0, 0, 24), (0, 24, 0, 25)]);
    }
    let natural = short_word_overflow_width(0.0);
    for alignment in ["left", "justify"] {
        let v = measure_aligned(SIX_WORDS_THEN_SHORT, alignment, natural);
        assert_eq!(spans(&v), vec![(0, 0, 0, 25)], "{alignment}");
        approx(
            v["lines"][0]["clusterAdvances"][3]["advance"]
                .as_f64()
                .unwrap(),
            SP,
            "natural space",
        );
    }
}

// 3. overlong unbreakable word hard-breaks mid-word, minimum 1 char/line
#[test]
fn overlong_word_hard_breaks() {
    // 3 zeros (26.7px) fit in 30px; 4 (35.6px) do not
    let v = measure(json!([{ "kind": "text", "text": "0000000000" }]), 30.0).unwrap();
    assert_eq!(
        spans(&v),
        vec![(0, 0, 0, 3), (0, 3, 0, 6), (0, 6, 0, 9), (0, 9, 0, 10)]
    );
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        3.0 * W0,
        "chunk width",
    );

    // nothing fits: one forced char per line
    let v = measure(json!([{ "kind": "text", "text": "000" }]), 5.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1), (0, 1, 0, 2), (0, 2, 0, 3)]);
}

// 4. soft return (LineBreakRun) forces a new line
#[test]
fn soft_return_forces_new_line() {
    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "lineBreak" },
            { "kind": "text", "text": "0" }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 0), (2, 0, 2, 1)]);

    // A trailing soft return takes the paragraph mark's own face.
    let v = measure(
        json!([{ "kind": "text", "text": "0" }, { "kind": "lineBreak" }]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 0), (2, 0, 2, 0)]);
    let last = &v["lines"][1];
    approx(last["ascent"].as_f64().unwrap(), ASC, "mark ascent");
    approx(last["descent"].as_f64().unwrap(), DESC, "mark descent");
    approx(last["lineHeight"].as_f64().unwrap(), LH, "mark lineHeight");
}

// 5. multi-run line: metrics follow the largest font on the line
#[test]
fn multi_run_line_takes_max_font_basis() {
    let mut s = FontStore::new();
    s.register(FIXTURE.to_vec()).unwrap();
    s.register(FIXTURE.to_vec()).unwrap(); // stands in for the bold face
    let input = json!({
        "block": { "kind": "paragraph", "runs": [
            { "kind": "text", "text": "0" },
            { "kind": "text", "text": "0", "bold": true, "fontSize": 24.0 }
        ]},
        "maxWidth": 200.0,
        "fontChains": {
            "liberation sans|0|0": [0],
            "liberation sans|1|0": [1]
        },
        "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" }
    });
    let out = measure_paragraph_json(&s, &input.to_string()).unwrap();
    let v: Value = serde_json::from_str(&out).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    let line = &v["lines"][0];
    approx(line["width"].as_f64().unwrap(), W0 + 2.0 * W0, "width");
    approx(line["ascent"].as_f64().unwrap(), 2.0 * ASC, "24pt ascent");
    approx(
        line["descent"].as_f64().unwrap(),
        2.0 * DESC,
        "24pt descent",
    );
    approx(line["lineHeight"].as_f64().unwrap(), 2.0 * LH, "24pt line");
}

#[test]
fn wrapped_runs_only_contribute_metrics_to_the_lines_they_occupy() {
    let preceding = json!({ "kind": "text", "text": "0".repeat(22) });
    let small = measure(json!([preceding]), 200.0).unwrap();
    let large = measure(
        json!([{ "kind": "text", "text": "0", "fontSize": 24.0 }]),
        200.0,
    )
    .unwrap();
    for following in [
        json!([{ "kind": "text", "text": "00", "fontSize": 24.0 }]),
        json!([{ "kind": "text", "text": "0".repeat(20), "fontSize": 24.0 }]),
        json!([{ "kind": "field", "fallback": "00", "fontSize": 24.0 }]),
        json!([
            { "kind": "tab", "fontSize": 24.0 },
            { "kind": "text", "text": "00" }
        ]),
    ] {
        let mut runs = vec![preceding.clone()];
        runs.extend(following.as_array().unwrap().iter().cloned());
        let measured = measure(json!(runs), 200.0).unwrap();
        let lines = measured["lines"].as_array().unwrap();
        assert!(lines.len() >= 2);
        assert_eq!(spans(&measured)[0], (0, 0, 0, 22));
        for metric in ["ascent", "descent", "lineHeight"] {
            assert_eq!(
                lines[0][metric], small["lines"][0][metric],
                "{following}: {metric}"
            );
            for line in &lines[1..] {
                assert_eq!(
                    line[metric], large["lines"][0][metric],
                    "{following}: {metric}"
                );
            }
        }
    }
}

#[test]
fn empty_runs_still_contribute_metrics_before_a_wrap() {
    let measured = measure(
        json!([
            { "kind": "text", "text": "0".repeat(22) },
            { "kind": "text", "text": "", "fontSize": 24.0 },
            { "kind": "text", "text": "00" }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&measured), vec![(0, 0, 1, 0), (2, 0, 2, 2)]);
    approx(
        measured["lines"][0]["lineHeight"].as_f64().unwrap(),
        2.0 * LH,
        "empty 24pt run contributes to its line",
    );
    approx(
        measured["lines"][1]["lineHeight"].as_f64().unwrap(),
        LH,
        "following line only contains 12pt text",
    );
}

#[test]
fn empty_run_without_a_matching_face_uses_font_zero_at_the_run_size() {
    use ooxml_text::measure::{FontChainDependencies, FontChains, MeasureInput};

    let mut input: MeasureInput = serde_json::from_value(json!({
        "block": {
            "kind": "paragraph",
            "attrs": {"defaultFontFamily": "Paragraph Mark"},
            "runs": [
                {"kind": "text", "text": "0", "fontFamily": "Liberation Sans"},
                {"kind": "text", "text": "", "fontFamily": "Missing", "fontSize": 24}
            ]
        },
        "maxWidth": 200,
        "fontChains": {"liberation sans|0|0": [0]},
        "defaults": {"fontSize": 12, "fontFamily": "Default"}
    }))
    .unwrap();
    let mut fonts = store();
    let (cached, reads) =
        FontChainDependencies::capture(|| measure_paragraph(&fonts, &input).unwrap());
    assert_eq!(
        line_box(&cached.lines[0]),
        (2.0 * ASC as f32, 2.0 * DESC as f32, 2.0 * LH as f32)
    );
    input
        .font_chains
        .insert("missing|0|0".to_owned(), vec![1, 0]);
    assert!(!reads.matches(FontChains::Hash(&input.font_chains)));
    let extent = measure_paragraph(&fonts, &input).unwrap();
    assert_eq!(
        line_box(&extent.lines[0]),
        (ASC as f32, DESC as f32, LH as f32)
    );
    input.font_chains.remove("missing|0|0");
    let id = fonts.register_slice(NOTO_NASKH_ARABIC).unwrap();
    assert!(reads.matches(FontChains::Hash(&input.font_chains)));
    for key in [
        "paragraph mark|0|0",
        "@betteroffice/fonts/paragraph-mark",
        "default|0|0",
    ] {
        input.font_chains.insert(key.to_owned(), vec![id.to_u32()]);
        assert!(
            !reads.matches(FontChains::Hash(&input.font_chains)),
            "{key}"
        );
        let warm = measure_paragraph(&fonts, &input).unwrap();
        let mut cold_fonts = store();
        assert_eq!(cold_fonts.register_slice(NOTO_NASKH_ARABIC).unwrap(), id);
        let cold = measure_paragraph(&cold_fonts, &input).unwrap();
        assert_ne!(
            line_box(&warm.lines[0]),
            line_box(&cached.lines[0]),
            "{key}"
        );
        assert_eq!(
            serde_json::to_vec(&warm).unwrap(),
            serde_json::to_vec(&cold).unwrap(),
            "{key}"
        );
        input.font_chains.remove(key);
    }
}

#[cfg(feature = "base-latin")]
#[test]
fn empty_run_uses_the_builtin_paragraph_mark_without_registered_fonts() {
    let store = FontStore::new();
    let id = FontId::base_latin(false, false).to_u32();
    let measure = |text: &str, chains: Value| {
        let input = serde_json::from_value(json!({
            "block": {
                "kind": "paragraph",
                "runs": [
                    {"kind": "text", "text": text, "fontFamily": "Run", "fontSize": 24},
                    {"kind": "lineBreak"}
                ]
            },
            "maxWidth": 200,
            "fontChains": chains,
            "defaults": {"fontSize": 12, "fontFamily": "Default"}
        }))
        .unwrap();
        let extent = measure_paragraph(&store, &input).unwrap();
        line_box(&extent.lines[0])
    };
    let mark = measure("", json!({"@betteroffice/fonts/paragraph-mark": [id]}));
    assert_eq!(mark, measure("0", json!({"run|0|0": [id]})));
    assert_ne!(mark, measure("", json!({})));
    assert_eq!(store.font_count(), 0);
}

#[test]
fn empty_run_metrics_are_independent_of_font_registration_order() {
    let metrics = |faces: [&[u8]; 2], mark: usize| {
        let mut store = FontStore::new();
        let ids = faces.map(|face| store.register_slice(face).unwrap().to_u32());
        let measure = |family: &str, text: &str, chains: &Value| {
            let input = json!({
                "block": {
                    "kind": "paragraph",
                    "attrs": {"defaultFontFamily": "Paragraph Mark"},
                    "runs": [
                        {"kind": "text", "text": "0", "fontFamily": "Liberation Sans"},
                        {"kind": "text", "text": text, "fontFamily": family, "fontSize": 24}
                    ]
                },
                "maxWidth": 200,
                "fontChains": chains,
                "defaults": {"fontSize": 12, "fontFamily": "Noto Naskh Arabic"}
            });
            let input = serde_json::from_value(input).unwrap();
            let extent = measure_paragraph(&store, &input).unwrap();
            line_box(&extent.lines[0])
        };
        let mut chains = json!({
            "liberation sans|0|0": [ids[mark]],
            "noto naskh arabic|0|0": [ids[1 - mark]]
        });
        let default = measure("Noto Naskh Arabic", "ا", &chains);
        assert_eq!(measure("Missing", "", &chains), default);

        chains["@betteroffice/fonts/paragraph-mark"] = json!([2]);
        assert_eq!(measure("Missing", "", &chains), default);
        chains["@betteroffice/fonts/paragraph-mark"] = json!([ids[mark], ids[1 - mark]]);
        assert_eq!(measure("Missing", "", &chains), default);

        chains["@betteroffice/fonts/paragraph-mark"] = json!([ids[mark]]);
        let missing = measure("Missing", "", &chains);
        let own = measure("Noto Naskh Arabic", "", &chains);
        assert_eq!(missing, measure("Liberation Sans", "0", &chains));
        assert_eq!(own, default);
        assert_ne!(missing, own);

        chains["paragraph mark|0|0"] = json!([2]);
        assert_eq!(measure("Missing", "", &chains), missing);
        chains["paragraph mark|0|0"] = json!([ids[1 - mark], 2]);
        assert_eq!(measure("Missing", "", &chains), own);
        assert_eq!(measure("Liberation Sans", "", &chains), missing);
        (missing, own)
    };
    assert_eq!(
        metrics([FIXTURE, NOTO_NASKH_ARABIC], 0),
        metrics([NOTO_NASKH_ARABIC, FIXTURE], 1)
    );
}

#[test]
fn tall_plain_spaces_at_line_start_keep_visible_metrics() {
    let runs = json!([
        { "kind": "text", "text": "  ", "fontSize": 20.0 },
        { "kind": "text", "text": "00" }
    ]);
    let result = measure(runs, 200.0).unwrap();
    assert_eq!(spans(&result), vec![(0, 0, 1, 2)]);
    assert_visible_line_metrics(&result["lines"][0]);
}

fn measure_in_table_cell(block: Value) -> ParagraphExtentOut {
    use ooxml_text::measure::{FontChains, MeasureInput, MeasureRequest, measure_paragraph_typed};

    let input: MeasureInput = serde_json::from_value(json!({
        "block": block,
        "maxWidth": 200.0,
        "fontChains": { "liberation sans|0|0": [0] },
        "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" }
    }))
    .unwrap();
    let request = MeasureRequest {
        block: &input.block,
        max_width: input.max_width,
        font_chains: FontChains::Hash(&input.font_chains),
        defaults: &input.defaults,
        compat: input.compat,
        floating_zones: None,
        paragraph_y_offset: None,
        authoritative_shaping: false,
        in_table_cell: true,
    };
    measure_paragraph_typed(&store(), &request).unwrap()
}

#[test]
fn tall_plain_spaces_at_line_start_in_table_cells_keep_the_tall_line_box() {
    let result = measure_in_table_cell(json!({
        "kind": "paragraph", "runs": [
            { "kind": "text", "text": "  ", "fontSize": 20.0 },
            { "kind": "text", "text": "00" }
        ]
    }));
    assert_eq!(result.lines.len(), 1);
    let (ascent, descent, height) = line_box(&result.lines[0]);
    approx(f64::from(ascent), ASC * 20.0 / 12.0, "20pt ascent");
    approx(f64::from(descent), DESC * 20.0 / 12.0, "20pt descent");
    approx(f64::from(height), LH * 20.0 / 12.0, "20pt height");
}

#[test]
fn list_marker_first_line_keeps_tall_plain_space_metrics() {
    let runs = json!([
        { "kind": "text", "text": "  ", "fontSize": 20.0 },
        { "kind": "text", "text": "00" }
    ]);
    for (spacing, multiplier) in [
        (Value::Null, 1.0),
        (
            json!({ "lineRule": "auto", "lineUnit": "multiplier", "line": 0.5 }),
            0.5,
        ),
    ] {
        let (_, marked) = measure_marker_pair_with_runs(
            ("Arial", 12.0),
            json!({ "listMarker": "1.", "spacing": spacing }),
            runs.clone(),
        );
        let (ascent, descent, height) = line_box(&marked.lines[0]);
        let scale = 20.0 / 12.0 * multiplier;
        approx(f64::from(ascent), ASC * scale, "20pt ascent");
        approx(f64::from(descent), DESC * scale, "20pt descent");
        approx(f64::from(height), LH * scale, "20pt height");
    }
}

#[test]
fn wrapped_list_marker_paragraph_filters_tall_plain_spaces_on_second_line() {
    let (_, marked) = measure_marker_pair_with_runs(
        ("Arial", 12.0),
        json!({ "listMarker": "1." }),
        json!([
            { "kind": "text", "text": format!("{} ", "0".repeat(26)) },
            { "kind": "text", "text": "0000000000" },
            { "kind": "text", "text": " ", "fontSize": 20.0 },
            { "kind": "text", "text": "0" }
        ]),
    );
    assert_eq!(marked.lines.len(), 2);
    let second = &marked.lines[1];
    assert_eq!((second.head_run, second.tail_run), (1, 3));
    assert_eq!(line_box(second), line_box(&marked.lines[0]));
}

#[test]
fn tall_plain_spaces_between_text_keep_visible_metrics() {
    let runs = json!([
        { "kind": "text", "text": "0" },
        { "kind": "text", "text": " ", "fontSize": 20.0 },
        { "kind": "text", "text": "0" }
    ]);
    let result = measure(runs, 200.0).unwrap();
    assert_eq!(spans(&result), vec![(0, 0, 2, 1)]);
    assert_visible_line_metrics(&result["lines"][0]);
}

#[test]
fn tall_plain_spaces_at_line_end_keep_visible_metrics_and_hang() {
    let runs = json!([
        { "kind": "text", "text": "00" },
        { "kind": "text", "text": "  ", "fontSize": 20.0 }
    ]);
    let result = measure(runs, 2.0 * W0).unwrap();
    assert_eq!(spans(&result), vec![(0, 0, 1, 2)]);
    let line = &result["lines"][0];
    assert_visible_line_metrics(line);
    assert!(line["width"].as_f64().unwrap() > 2.0 * W0 + 2.0 * SP);
}

#[test]
fn wrapped_text_run_only_grows_lines_containing_its_visible_text() {
    let runs = json!([
        { "kind": "text", "text": "00" },
        { "kind": "text", "text": "  0000 ", "fontSize": 20.0 }
    ]);
    let result = measure(runs, 2.0 * W0 + 1.0).unwrap();
    let spans = spans(&result);
    assert_eq!(spans[0], (0, 0, 1, 2));
    assert_eq!(spans.last().unwrap().3, 7);
    assert_visible_line_metrics(&result["lines"][0]);
    for line in &result["lines"].as_array().unwrap()[1..] {
        assert_tall_line_metrics(line);
    }
}

#[test]
fn page_field_with_space_result_keeps_its_tall_metrics() {
    let runs = json!([
        { "kind": "text", "text": "0" },
        { "kind": "field", "fieldType": "PAGE", "fallback": " ", "fontSize": 20.0 }
    ]);
    assert_tall_line_metrics(&measure(runs, 200.0).unwrap()["lines"][0]);
}

#[test]
fn field_on_line_keeps_tall_plain_space_metrics() {
    for fallback in ["1", ""] {
        let runs = json!([
            { "kind": "text", "text": "0" },
            { "kind": "field", "fieldType": "PAGE", "fallback": fallback },
            { "kind": "text", "text": " ", "fontSize": 20.0 }
        ]);
        assert_tall_line_metrics(&measure(runs, 200.0).unwrap()["lines"][0]);
    }
}

#[test]
fn soft_break_keeps_tall_plain_space_metrics_on_the_line_it_ends() {
    let runs = json!([
        { "kind": "text", "text": "0" },
        { "kind": "text", "text": " ", "fontSize": 20.0 },
        { "kind": "lineBreak" },
        { "kind": "text", "text": "0" }
    ]);
    let result = measure(runs, 200.0).unwrap();
    assert_eq!(spans(&result), vec![(0, 0, 2, 0), (3, 0, 3, 1)]);
    assert_tall_line_metrics(&result["lines"][0]);
    assert_visible_line_metrics(&result["lines"][1]);
}

#[test]
fn whitespace_only_line_keeps_its_tall_plain_space_metrics() {
    let runs = json!([
        { "kind": "text", "text": " " },
        { "kind": "text", "text": "  ", "fontSize": 20.0 },
        { "kind": "lineBreak" },
        { "kind": "text", "text": "0" }
    ]);
    let result = measure(runs, 200.0).unwrap();
    assert_eq!(spans(&result), vec![(0, 0, 2, 0), (3, 0, 3, 1)]);
    assert_tall_line_metrics(&result["lines"][0]);
    assert_visible_line_metrics(&result["lines"][1]);
}

#[test]
fn exact_spacing_keeps_its_fixed_box_with_tall_plain_spaces() {
    let result = measure_with(
        json!({
            "kind": "paragraph",
            "attrs": { "spacing": { "line": 24.0, "lineRule": "exact" } },
            "runs": [
                { "kind": "text", "text": "0" },
                { "kind": "text", "text": " ", "fontSize": 20.0 }
            ]
        }),
        200.0,
    )
    .unwrap();
    let line = &result["lines"][0];
    approx(line["lineHeight"].as_f64().unwrap(), 24.0, "height");
    approx(line["ascent"].as_f64().unwrap(), 19.2, "ascent");
}

#[test]
fn at_least_spacing_keeps_tall_plain_space_metrics() {
    let result = measure_with(
        json!({
            "kind": "paragraph",
            "attrs": { "spacing": { "line": 20.0, "lineRule": "atLeast" } },
            "runs": [
                { "kind": "text", "text": "0" },
                { "kind": "text", "text": " ", "fontSize": 20.0 }
            ]
        }),
        200.0,
    )
    .unwrap();
    assert_tall_line_metrics(&result["lines"][0]);
}

#[test]
fn tab_on_line_keeps_tall_plain_space_metrics() {
    for font_size in [12.0, 16.0] {
        let runs = json!([
            { "kind": "tab", "fontSize": font_size },
            { "kind": "text", "text": "0" },
            { "kind": "text", "text": " ", "fontSize": 20.0 }
        ]);
        assert_tall_line_metrics(&measure(runs, 200.0).unwrap()["lines"][0]);
    }
}

#[test]
fn nbsp_on_line_keeps_tall_plain_space_metrics() {
    for space in ["\u{a0}", "\u{2007}", "\u{202f}"] {
        for font_size in [12.0, 16.0] {
            let runs = json!([
                { "kind": "text", "text": "0" },
                { "kind": "text", "text": space, "fontSize": font_size },
                { "kind": "text", "text": " ", "fontSize": 20.0 }
            ]);
            assert_tall_line_metrics(&measure(runs, 200.0).unwrap()["lines"][0]);
        }
    }
}

#[test]
fn only_tall_other_whitespace_keeps_tall_plain_space_metrics() {
    for (font_size, expected) in [(12, LH), (16, LH * 20.0 / 12.0)] {
        let runs = json!([
            { "kind": "text", "text": "0" },
            { "kind": "text", "text": "\u{3000}", "fontSize": font_size },
            { "kind": "text", "text": " ", "fontSize": 20.0 }
        ]);
        let result = measure(runs, 200.0).unwrap();
        approx(
            result["lines"][0]["lineHeight"].as_f64().unwrap(),
            expected,
            "height",
        );
    }
}

#[test]
fn inline_object_on_line_keeps_tall_plain_space_metrics() {
    let runs = json!([
        { "kind": "text", "text": "0" },
        { "kind": "image", "width": 10.0, "height": 10.0 },
        { "kind": "text", "text": " ", "fontSize": 20.0 }
    ]);
    assert_tall_line_metrics(&measure(runs, 200.0).unwrap()["lines"][0]);
}

#[test]
fn justified_tall_plain_space_keeps_its_width_and_compression() {
    let block = json!({
        "kind": "paragraph",
        "attrs": { "alignment": "justify" },
        "runs": [
            { "kind": "text", "text": "00" },
            { "kind": "text", "text": " ", "fontSize": 20.0 },
            { "kind": "text", "text": "0" }
        ]
    });
    let natural = measure_with_shaping(block.clone(), 200.0, true).unwrap();
    let space_advance = |line: &Value| line["clusterAdvances"][2]["advance"].as_f64().unwrap();
    let width = natural["lines"][0]["width"].as_f64().unwrap() - 0.5;
    let result = measure_with_shaping(block, width, true).unwrap();
    assert_eq!(spans(&result), vec![(0, 0, 2, 1)]);
    let line = &result["lines"][0];
    approx(line["width"].as_f64().unwrap(), width, "line width");
    approx(
        space_advance(line),
        space_advance(&natural["lines"][0]) - 0.5,
        "compressed advance",
    );
    assert_visible_line_metrics(line);
}

fn assert_visible_line_metrics(line: &Value) {
    let text_only = measure(json!([{ "kind": "text", "text": "0" }]), 200.0).unwrap();
    for metric in ["lineHeight", "ascent", "descent"] {
        assert_eq!(line[metric], text_only["lines"][0][metric], "{metric}");
    }
}

fn assert_tall_line_metrics(line: &Value) {
    approx(
        line["lineHeight"].as_f64().unwrap(),
        LH * 20.0 / 12.0,
        "20pt height",
    );
    approx(
        line["ascent"].as_f64().unwrap(),
        ASC * 20.0 / 12.0,
        "20pt ascent",
    );
}

#[test]
fn a_shorter_font_does_not_add_leading_below_a_taller_font() {
    let mut store = store();
    store.register(NOTO_NASKH_ARABIC.to_vec()).unwrap();
    let latin = json!({"kind": "text", "text": "x", "fontFamily": "Liberation Sans"});
    let arabic = json!({"kind": "text", "text": "ا", "fontFamily": "Noto Naskh Arabic"});
    for runs in [
        json!([arabic, latin]),
        json!([latin, arabic]),
        json!([arabic, latin, arabic]),
    ] {
        let input = json!({
            "block": {"kind": "paragraph", "runs": runs},
            "maxWidth": 500,
            "fontChains": {"liberation sans|0|0": [0], "noto naskh arabic|0|0": [1]},
            "defaults": {"fontSize": 12, "fontFamily": "Liberation Sans"}
        });
        let out = measure_paragraph_json(&store, &input.to_string()).unwrap();
        let result: Value = serde_json::from_str(&out).unwrap();
        let line = &result["lines"][0];
        approx(line["ascent"].as_f64().unwrap(), 16.0 * 1.069, "ascent");
        approx(line["descent"].as_f64().unwrap(), 16.0 * 0.634, "descent");
        approx(
            line["lineHeight"].as_f64().unwrap(),
            16.0 * 1.703,
            "line height",
        );
    }
}

// 6. line rules preserve typography metrics
#[test]
fn line_rules_match_typography_semantics() {
    let with_spacing = |spacing: Value| {
        measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "0" }],
                "attrs": { "spacing": spacing }
            }),
            200.0,
        )
        .unwrap()["lines"][0]["lineHeight"]
            .as_f64()
            .unwrap()
    };

    approx(
        with_spacing(json!({ "line": 20.0, "lineRule": "exact" })),
        20.0,
        "exact",
    );
    approx(
        with_spacing(json!({ "line": 10.0, "lineRule": "atLeast" })),
        LH,
        "atLeast below natural height keeps the natural height",
    );
    approx(
        with_spacing(json!({ "line": 50.0, "lineRule": "atLeast" })),
        50.0,
        "atLeast above natural height wins",
    );
    approx(
        with_spacing(json!({ "line": 2.0, "lineUnit": "multiplier" })),
        2.0 * LH,
        "multiplier scales the single-line basis",
    );
    approx(
        with_spacing(json!({ "line": 30.0, "lineUnit": "px" })),
        30.0,
        "px",
    );

    // no spacing at all: single spacing off the OS/2 win metrics
    let v = measure(json!([{ "kind": "text", "text": "0" }]), 200.0).unwrap();
    approx(v["lines"][0]["lineHeight"].as_f64().unwrap(), LH, "default");

    // Before and after spacing contribute to total height.
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": { "spacing": { "before": 10.0, "after": 5.0 } }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["totalHeight"].as_f64().unwrap(),
        LH + 15.0,
        "before/after",
    );
}

// 6a. the row invariant: every emitted line satisfies
// ascent + descent <= lineHeight, so a baseline derived from those three
// numbers can never land below its own line box.
#[test]
fn every_row_keeps_ascent_plus_descent_within_the_line_height() {
    let rules = [
        Value::Null,
        json!({ "line": 20.0, "lineRule": "exact" }),
        json!({ "line": 10.0, "lineRule": "exact" }),
        json!({ "line": 2.0, "lineRule": "exact" }),
        json!({ "line": 0.5, "lineUnit": "multiplier" }),
        json!({ "line": 2.0, "lineUnit": "multiplier" }),
        json!({ "line": 10.0, "lineRule": "atLeast" }),
        json!({ "line": 50.0, "lineRule": "atLeast" }),
    ];
    let bodies = [
        json!([]),
        json!([{ "kind": "text", "text": "   " }]),
        json!([{ "kind": "text", "text": "0" }]),
        json!([{ "kind": "text", "text": "0 0 0 0 0 0 0 0" }]),
        json!([{ "kind": "image", "width": 50.0, "height": 100.0 }]),
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image", "width": 50.0, "height": 100.0 }
        ]),
    ];

    for runs in &bodies {
        for spacing in &rules {
            let attrs = match spacing {
                Value::Null => json!({}),
                sp => json!({ "spacing": sp }),
            };
            let v = measure_with(
                json!({ "kind": "paragraph", "runs": runs, "attrs": attrs }),
                40.0,
            )
            .unwrap();
            for (i, line) in v["lines"].as_array().unwrap().iter().enumerate() {
                let ascent = line["ascent"].as_f64().unwrap();
                let descent = line["descent"].as_f64().unwrap();
                let height = line["lineHeight"].as_f64().unwrap();
                assert!(
                    ascent + descent <= height + 1e-3,
                    "{runs} / {spacing} line {i}: ascent {ascent} + descent {descent} \
                     exceeds lineHeight {height}"
                );
            }
        }
    }
}

// 6b. rows carry the *ruled* box: exact splits it 80/20 about the baseline
// whatever the font, a floored atLeast puts its slack above the ascent, and
// sub-single auto shrinks both. Rules that only add leading below the descent
// leave ascent/descent untouched.
#[test]
fn exact_and_sub_single_rules_emit_the_ruled_box() {
    let row = |spacing: Value, runs: Value| {
        measure_with(
            json!({ "kind": "paragraph", "runs": runs, "attrs": { "spacing": spacing } }),
            200.0,
        )
        .unwrap()["lines"][0]
            .clone()
    };
    let text = json!([{ "kind": "text", "text": "0" }]);
    let ascent_of = |line: &Value| line["ascent"].as_f64().unwrap();
    let descent_of = |line: &Value| line["descent"].as_f64().unwrap();

    // exact splits the fixed box 80/20 whatever the content is
    for h in [20.0, 10.0, 2.0] {
        let line = row(json!({ "line": h, "lineRule": "exact" }), text.clone());
        approx(ascent_of(&line), 0.8 * h, &format!("exact {h} ascent"));
        approx(descent_of(&line), 0.2 * h, &format!("exact {h} descent"));
        approx(
            line["lineHeight"].as_f64().unwrap(),
            h,
            &format!("exact {h} height"),
        );
    }

    // a floored atLeast puts its slack above the ascent, keeping the descent
    let line = row(json!({ "line": 50.0, "lineRule": "atLeast" }), text.clone());
    approx(ascent_of(&line), 50.0 - DESC, "atLeast 50 ascent");
    approx(descent_of(&line), DESC, "atLeast 50 descent");

    // below the natural height the content box passes through untouched
    let line = row(json!({ "line": 10.0, "lineRule": "atLeast" }), text.clone());
    approx(ascent_of(&line), ASC, "atLeast 10 ascent");
    approx(descent_of(&line), DESC, "atLeast 10 descent");

    // sub-single auto shrinks both proportionally and leaves no leading
    let line = row(
        json!({ "line": 0.5, "lineUnit": "multiplier" }),
        text.clone(),
    );
    let scale = (LH / 2.0) / (ASC + DESC);
    approx(ascent_of(&line), ASC * scale, "auto 0.5 ascent");
    approx(descent_of(&line), DESC * scale, "auto 0.5 descent");
    approx(
        line["lineHeight"].as_f64().unwrap(),
        LH / 2.0,
        "auto 0.5 height",
    );

    // auto at or above single is untouched: the delta lands below the descent
    for spacing in [
        json!({ "line": 1.0, "lineUnit": "multiplier" }),
        json!({ "line": 2.0, "lineUnit": "multiplier" }),
    ] {
        let what = spacing.to_string();
        let line = row(spacing, text.clone());
        approx(ascent_of(&line), ASC, &format!("{what} ascent"));
        approx(descent_of(&line), DESC, &format!("{what} descent"));
    }

    // the empty-paragraph path rules identically
    let line = row(json!({ "line": 10.0, "lineRule": "exact" }), json!([]));
    approx(ascent_of(&line), 8.0, "empty exact ascent");
    approx(descent_of(&line), 2.0, "empty exact descent");
}

// 6c. `exact` and a floor-active `atLeast` leave no leading, so the row's
// ascent + descent is the whole box and a consumer centering half-leading
// lands on the same baseline as one hanging it off the box top. Asserted
// unconditionally — a skip here would hide exactly the rows that disagree.
#[test]
fn fixed_rules_agree_under_either_baseline_model() {
    for spacing in [
        json!({ "line": 20.0, "lineRule": "exact" }),
        json!({ "line": 10.0, "lineRule": "exact" }),
        json!({ "line": 2.0, "lineRule": "exact" }),
        json!({ "line": 10.0, "lineUnit": "px" }),
        json!({ "line": 50.0, "lineRule": "atLeast" }),
    ] {
        for runs in [json!([{ "kind": "text", "text": "0" }]), json!([])] {
            let v = measure_with(
                json!({
                    "kind": "paragraph",
                    "runs": runs,
                    "attrs": { "spacing": spacing }
                }),
                200.0,
            )
            .unwrap();
            let line = &v["lines"][0];
            let (a, d, h) = (
                line["ascent"].as_f64().unwrap(),
                line["descent"].as_f64().unwrap(),
                line["lineHeight"].as_f64().unwrap(),
            );
            let what = format!("{spacing} / {runs}");
            approx(a + d, h, &format!("{what}: box is fully split"));
            approx(
                ((h - a - d) / 2.0).max(0.0) + a,
                a,
                &format!("{what}: baseline"),
            );
        }
    }
}

// 7. empty paragraph: one line with the Word single-line floor
#[test]
fn empty_paragraph_floor_behavior() {
    // Liberation's leading-inclusive single line is 18.3984375 < 16 × 1.15 = 18.4,
    // so the floor must (barely) win:
    let v = measure(json!([]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 0)]);
    let line = &v["lines"][0];
    assert_eq!(line["width"].as_f64().unwrap(), 0.0);
    approx(line["ascent"].as_f64().unwrap(), ASC, "ascent");
    approx(line["descent"].as_f64().unwrap(), DESC, "descent");
    approx(line["lineHeight"].as_f64().unwrap(), 16.0 * 1.15, "floored");
    approx(
        v["totalHeight"].as_f64().unwrap(),
        16.0 * 1.15,
        "totalHeight",
    );

    // no floor under an exact box, however the caller spelled it — the floor
    // rides the resolved rule, so `lineUnit: "px"` is exact too
    for spacing in [
        json!({ "line": 10.0, "lineRule": "exact" }),
        json!({ "line": 10.0, "lineUnit": "px" }),
    ] {
        let v = measure_with(
            json!({ "kind": "paragraph", "runs": [], "attrs": { "spacing": spacing } }),
            200.0,
        )
        .unwrap();
        let line = &v["lines"][0];
        let what = spacing.to_string();
        approx(line["lineHeight"].as_f64().unwrap(), 10.0, &what);
        approx(
            line["ascent"].as_f64().unwrap(),
            8.0,
            &format!("{what} ascent"),
        );
        approx(
            line["descent"].as_f64().unwrap(),
            2.0,
            &format!("{what} descent"),
        );
    }

    // KNOWN GAP: a floored sub-single `auto` keeps its shrunken ascent/descent
    // inside a taller floored box, so the floor slack behaves as leading and
    // the two baseline models disagree there. Empty paragraphs paint no text,
    // only a caret. Asserted so the gap is visible rather than skipped.
    for spacing in [
        json!({ "line": 0.5, "lineUnit": "multiplier" }),
        json!({ "line": 0.5, "lineUnit": "multiplier", "lineRule": "auto" }),
    ] {
        let v = measure_with(
            json!({ "kind": "paragraph", "runs": [], "attrs": { "spacing": spacing } }),
            200.0,
        )
        .unwrap();
        let line = &v["lines"][0];
        let (a, d, h) = (
            line["ascent"].as_f64().unwrap(),
            line["descent"].as_f64().unwrap(),
            line["lineHeight"].as_f64().unwrap(),
        );
        approx(h, 16.0 * 1.15, &format!("{spacing} floored"));
        approx(a + d, LH / 2.0, &format!("{spacing} ruled box"));
        assert!(
            a + d < h,
            "{spacing}: floor slack is leading, {a}+{d} vs {h}"
        );
    }

    // a single whitespace-only run measures like an empty paragraph
    let v = measure(json!([{ "kind": "text", "text": "   " }]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 0)]);
    assert_eq!(v["lines"][0]["width"].as_f64().unwrap(), 0.0);
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        16.0 * 1.15,
        "ws",
    );

    // spacing before/after still applies to empty paragraphs
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [],
            "attrs": { "spacing": { "before": 10.0, "after": 5.0 } }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["totalHeight"].as_f64().unwrap(),
        16.0 * 1.15 + 15.0,
        "empty +sp",
    );

    // the zero-height anchor variant
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [],
            "attrs": { "suppressEmptyParagraphHeight": true }
        }),
        200.0,
    )
    .unwrap();
    assert_eq!(v["totalHeight"].as_f64().unwrap(), 0.0);
    assert_eq!(v["lines"][0]["lineHeight"].as_f64().unwrap(), 0.0);
}

// 8. output char indices are UTF-16 code units, not UTF-8 bytes: 'é' is two
// UTF-8 bytes but one UTF-16 unit. (Non-BMP/surrogate safety is proven on
// the line filler directly — the fixture font is BMP-only, so a covered
// emoji cannot flow end-to-end; see measure::line_filler tests and test 9.)
#[test]
fn char_indices_are_utf16_not_bytes() {
    // width of "éé" from the pipeline itself (wide measurement)
    let wide = measure(json!([{ "kind": "text", "text": "éé" }]), 1000.0).unwrap();
    let w2 = wide["lines"][0]["width"].as_f64().unwrap();
    assert!(w2 > 10.0, "sanity: éé has real width, got {w2}");

    // fits "éé " but not both words → wrap at the space opportunity.
    // "éé éé" is 5 UTF-16 units (8 UTF-8 bytes); the first line's tail must
    // be 3 — a byte-counting implementation would emit 5.
    let max_width = w2 + SP + w2 / 2.0;
    let v = measure(json!([{ "kind": "text", "text": "éé éé" }]), max_width).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 3), (0, 3, 0, 5)]);
}

// 9. UNSUPPORTED escape hatches
#[test]
fn unsupported_inputs_bail_with_reason() {
    let cases: Vec<(Value, &str)> = vec![
        (
            json!([{ "kind": "tab", "bold": true }]),
            "tab run with no chain for its bold face",
        ),
        (
            json!([{ "kind": "field", "italic": true }]),
            "field run with no chain for its italic face",
        ),
        (
            json!([{ "kind": "text", "text": "a\tb" }]),
            "mandatory-break control char in text run",
        ),
        (json!([{ "kind": "somethingNew" }]), "unknown run kind"),
    ];
    for (runs, what) in cases {
        let err = measure(runs, 200.0).unwrap_err();
        assert!(
            err.starts_with("UNSUPPORTED"),
            "{what}: expected UNSUPPORTED, got {err:?}"
        );
    }

    // uncovered chars (emoji, CJK with a BMP-only chain) no longer bail — they
    // shape as the chain's terminal font's .notdef, so measurement succeeds.
    for runs in [
        json!([{ "kind": "text", "text": "a😀b" }]),
        json!([{ "kind": "text", "text": "中文" }]),
    ] {
        assert!(
            measure(runs, 200.0).is_ok(),
            "uncovered char should fall back to .notdef, not bail"
        );
    }

    // a visible marker resolves its font like the body: an unresolvable
    // marker family refuses instead of guessing a width
    let err = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "abc" }],
            "attrs": { "listMarker": "1.", "listMarkerFontFamily": "Nope" }
        }),
        200.0,
    )
    .unwrap_err();
    assert!(err.starts_with("UNSUPPORTED"), "marker chain: {err:?}");

    // no chain registered for the run's family
    let err = measure(
        json!([{ "kind": "text", "text": "abc", "fontFamily": "Nope" }]),
        200.0,
    )
    .unwrap_err();
    assert!(err.starts_with("UNSUPPORTED"), "missing chain: {err:?}");
}

// 10. serialized field names use the camelCase contract
#[test]
fn json_round_trip_uses_camel_case_contract_fields() {
    let v = measure(json!([{ "kind": "text", "text": "0 0" }]), 200.0).unwrap();

    let mut top: Vec<&str> = v.as_object().unwrap().keys().map(String::as_str).collect();
    top.sort_unstable();
    assert_eq!(top, vec!["kind", "lines", "totalHeight"]);
    assert_eq!(v["kind"], "paragraph");

    let line = v["lines"][0].as_object().unwrap();
    let mut keys: Vec<&str> = line.keys().map(String::as_str).collect();
    keys.sort_unstable();
    assert_eq!(
        keys,
        vec![
            "ascent",
            "descent",
            "headChar",
            "headRun",
            "lineHeight",
            "tailChar",
            "tailRun",
            "width"
        ]
    );
}

#[test]
fn formatting_effects_on_widths() {
    // allCaps: 'a' measures as 'A'
    let v = measure(
        json!([{ "kind": "text", "text": "a", "allCaps": true }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA,
        "allCaps width",
    );

    // horizontalScale 200% doubles the advance
    let v = measure(
        json!([{ "kind": "text", "text": "0", "horizontalScale": 200.0 }]),
        200.0,
    )
    .unwrap();
    approx(v["lines"][0]["width"].as_f64().unwrap(), 2.0 * W0, "scaled");

    let v = measure(
        json!([{ "kind": "text", "text": "00", "letterSpacing": 2.0 }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        2.0 * W0 + 4.0,
        "letterSpacing",
    );
}

// ---- tab runs -----------------------------------------------------------
//
// Tab expectations use a 720-twip (48px) stride, custom stops in twips
// (1500tw = 100px), and positions
// content-area-relative. Glyph widths from the fixture table above.

// 11. default 48px grid with no custom stops; a mid-line tab spans to the
// next grid line (96px), not a full stride
#[test]
fn tab_advances_to_default_grid_stops() {
    let v = measure(
        json!([{ "kind": "tab" }, { "kind": "text", "text": "0" }]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), 48.0 + W0, "tab+0");

    let v = measure(
        json!([
            { "kind": "tab" },
            { "kind": "text", "text": "0" },
            { "kind": "tab" },
            { "kind": "text", "text": "0" }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 3, 1)]);
    // second tab starts at 48 + W0 = 56.898 and lands on the 96px grid line
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        96.0 + W0,
        "2 tabs",
    );
}

#[test]
fn automatic_tabs_resume_on_grid_multiples_after_custom_stops() {
    for (stops, expected) in [
        (json!([{ "val": "start", "pos": 1500.0 }]), 144.0),
        (json!([{ "val": "start", "pos": 1440.0 }]), 144.0),
        (
            json!([
                { "val": "start", "pos": 1500.0 },
                { "val": "clear", "pos": 2160.0 }
            ]),
            192.0,
        ),
    ] {
        let v = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [
                    { "kind": "tab" },
                    { "kind": "text", "text": "0" },
                    { "kind": "tab" },
                    { "kind": "text", "text": "0" }
                ],
                "attrs": { "tabs": stops }
            }),
            300.0,
        )
        .unwrap();
        assert_eq!(spans(&v), vec![(0, 0, 3, 1)]);
        approx(
            v["lines"][0]["width"].as_f64().unwrap(),
            expected + W0,
            "automatic tab after custom stop",
        );
    }
}

// An `end` stop parks the pen exactly on itself; the hanging indent's implicit
// stop is the next one past it, not the default grid an inch further right.
#[test]
fn a_tab_after_an_end_stop_lands_on_the_hanging_indent() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "tab" },
                { "kind": "text", "text": "0" },
                { "kind": "tab" },
                { "kind": "text", "text": "0" }
            ],
            "attrs": {
                "tabs": [{ "val": "end", "pos": 1531.0 }],
                "indent": { "left": 109.6, "hanging": 109.6 }
            }
        }),
        400.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        109.6 + W0,
        "second tab lands on the hanging indent, not the default grid",
    );
}

#[test]
fn paragraph_indent_does_not_shift_the_automatic_tab_grid() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0" }],
            "attrs": { "indent": { "left": 10.0 } }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        48.0 - 10.0 + W0,
        "automatic tab position is relative to the content area",
    );
}

// 12. end and center anchor following text; decimal uses start; bar is zero
#[test]
fn tab_stop_alignment_semantics() {
    let with_tabs = |val: &str, text: &str| {
        measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "tab" }, { "kind": "text", "text": text }],
                "attrs": { "tabs": [{ "val": val, "pos": 1500.0 }] }
            }),
            300.0,
        )
        .unwrap()["lines"][0]["width"]
            .as_f64()
            .unwrap()
    };

    approx(with_tabs("start", "00"), 100.0 + 2.0 * W0, "start");
    approx(
        with_tabs("end", "00"),
        100.0,
        "end: text right edge on stop",
    );
    approx(
        with_tabs("center", "00"),
        100.0 + W0,
        "center: text centered",
    );
    approx(
        with_tabs("decimal", "00"),
        100.0 + 2.0 * W0,
        "decimal≡start",
    );

    let bar = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0" }],
            "attrs": { "tabs": [{ "val": "bar", "pos": 720.0 }] }
        }),
        300.0,
    )
    .unwrap();
    approx(
        bar["lines"][0]["width"].as_f64().unwrap(),
        W0,
        "bar: width 0",
    );
}

// 13. degenerate stops fall back to the default grid: following text wider
// than an end stop's span, and a cleared grid position is skipped
#[test]
fn tab_falls_back_to_default_grid() {
    // end stop at 48px but following text is ~89px wide → span < 1 → grid
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0000000000" }],
            "attrs": { "tabs": [{ "val": "end", "pos": 720.0 }] }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        48.0 + 10.0 * W0,
        "give up on stop",
    );

    // val=clear knocks the 720tw grid line out; the tab lands on 1440tw
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }],
            "attrs": { "tabs": [{ "val": "clear", "pos": 720.0 }] }
        }),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        96.0,
        "cleared 720",
    );
}

#[test]
fn right_aligned_tab_clamps_to_line_edge() {
    // end stop at 200px on a 100px line: clamp to 100 − W0
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0" }],
            "attrs": { "tabs": [{ "val": "end", "pos": 3000.0 }] }
        }),
        100.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), 100.0, "clamped");
}

/// Measured against Word's `bo-corpus-4` reference PDF: a `start` stop at
/// 362.3pt under a 396.4pt line limit leaves 34.1pt, and Word takes the tab and
/// the 36.68pt word after it to the next line together rather than stranding
/// that word at the paragraph indent. Scaled here onto the 48px grid.
#[test]
fn a_start_tab_wraps_with_the_word_it_cannot_fit() {
    let v = measure(
        json!([
            { "kind": "text", "text": "0".repeat(7) },
            { "kind": "tab" },
            { "kind": "text", "text": "0".repeat(5) }
        ]),
        110.0,
    )
    .unwrap();
    // 7 zeros end at 62.29; the 96px stop leaves 14px and the word needs 44.49
    assert_eq!(spans(&v), vec![(0, 0, 0, 7), (1, 0, 2, 5)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        7.0 * W0,
        "the tab leaves the line it could not serve",
    );
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        48.0 + 5.0 * W0,
        "the wrapped tab takes its word to the 48px stop",
    );
}

/// The same rule costs a line when no stop can hold the word: it follows the
/// tab onto a third line instead of riding the first.
#[test]
fn a_stranding_start_tab_costs_a_line() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "0".repeat(5) },
                { "kind": "tab" },
                { "kind": "text", "text": "0".repeat(2) }
            ],
            "attrs": { "tabs": [{ "val": "start", "pos": 1500.0 }] }
        }),
        110.0,
    )
    .unwrap();
    assert_eq!(
        spans(&v),
        vec![(0, 0, 0, 5), (1, 0, 1, 1), (2, 0, 2, 2)],
        "the 100px stop plus a 17.8px word overruns the 110px line"
    );
}

/// The wrap serves the word that would otherwise be stranded, so a tab holds
/// its line for anything it cannot strand: an own-line image opens a line of
/// its own, a floating image carries no line width, and content wider than the
/// whole line gains nothing from the break. Each case keeps the tab on the
/// 96px stop, as it did before the wrap rule existed.
#[test]
fn a_start_tab_holds_its_line_for_content_it_cannot_strand() {
    for width in [400.0, 20.0] {
        for image in [
            json!({ "kind": "image", "width": width, "height": 20.0, "wrapType": "topAndBottom" }),
            json!({ "kind": "image", "width": width, "height": 20.0, "displayMode": "block" }),
            json!({ "kind": "image", "width": width, "height": 20.0,
                    "displayMode": "float", "position": { "x": 0.0, "y": 0.0 } }),
            json!({ "kind": "image", "width": width, "height": 20.0,
                    "wrapType": "square", "position": { "x": 0.0, "y": 0.0 } }),
        ] {
            let v = measure(
                json!([
                    { "kind": "text", "text": "0".repeat(7) },
                    { "kind": "tab" },
                    image.clone()
                ]),
                110.0,
            )
            .unwrap();
            approx(
                v["lines"][0]["width"].as_f64().unwrap(),
                96.0,
                &format!("{width}px {image}"),
            );
        }
    }
    // An image too wide for any line is not worth a break either.
    let v = measure(
        json!([
            { "kind": "text", "text": "0".repeat(7) },
            { "kind": "tab" },
            { "kind": "image", "width": 400.0, "height": 20.0 }
        ]),
        110.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        96.0,
        "inline image wider than the line",
    );
}

/// An inline image does share the tab's line, so it strands like a word.
#[test]
fn a_start_tab_wraps_with_an_inline_image_it_cannot_fit() {
    let v = measure(
        json!([
            { "kind": "text", "text": "0".repeat(7) },
            { "kind": "tab" },
            { "kind": "image", "width": 20.0, "height": 20.0 }
        ]),
        110.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 7), (1, 0, 2, 1)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), 7.0 * W0, "text");
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        48.0 + 20.0,
        "the tab takes the image to the 48px stop",
    );
}

#[test]
fn wrapped_tabs_resolve_against_the_new_line_grid() {
    for tab_count in 1..=3 {
        let mut runs = vec![json!({ "kind": "text", "text": "0".repeat(22) })];
        runs.extend((0..tab_count).map(|_| json!({ "kind": "tab" })));
        runs.push(json!({ "kind": "text", "text": "0" }));
        let v = measure(json!(runs), 200.0).unwrap();
        assert_eq!(spans(&v), vec![(0, 0, 0, 22), (1, 0, tab_count + 1, 1)]);
        approx(
            v["lines"][1]["width"].as_f64().unwrap(),
            tab_count as f64 * 48.0 + W0,
            "wrapped tab advances from the new line origin",
        );
    }
}

#[test]
fn wrapped_tab_uses_the_body_indent_instead_of_the_first_line_offset() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "0".repeat(17) },
                { "kind": "tab" },
                { "kind": "text", "text": "0" }
            ],
            "attrs": { "indent": { "left": 24.0, "firstLine": 24.0 } }
        }),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 17), (1, 0, 2, 1)]);
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        24.0 + W0,
        "new line tab advances from the body indent to the 48px stop",
    );
}

// 15. content-area coordinates: a hanging-indent first line starts left of
// the indent, and the implicit stop at the indent catches the tab
#[test]
fn tab_in_hanging_indent_lands_on_the_body_edge() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0" }],
            "attrs": { "indent": { "left": 48.0, "hanging": 24.0 } }
        }),
        200.0,
    )
    .unwrap();
    // first line starts at 24px content-x; the implicit 48px indent stop is
    // 24px away
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        24.0 + W0,
        "tab to indent stop",
    );
}

#[test]
fn declared_tabs_before_the_indent_preserve_their_alignment() {
    for (alignment, expected) in [
        ("start", 40.0 + 2.0 * W0),
        ("end", 40.0),
        ("center", 40.0 + W0),
    ] {
        let v = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "tab" }, { "kind": "text", "text": "00" }],
                "attrs": {
                    "indent": { "left": 64.0, "hanging": 64.0 },
                    "tabs": [{ "val": alignment, "pos": 600.0 }]
                }
            }),
            300.0,
        )
        .unwrap();
        approx(
            v["lines"][0]["width"].as_f64().unwrap(),
            expected,
            alignment,
        );
    }
}

#[test]
fn hanging_indent_preserves_declared_tabs_before_the_body_edge() {
    for label in ["", "(1)"] {
        for explicit_body_stop in [false, true] {
            let mut stops = vec![json!({ "val": "end", "pos": 595.0 })];
            if explicit_body_stop {
                stops.push(json!({ "val": "start", "pos": 879.0 }));
            }
            let v = measure_with(
                json!({
                    "kind": "paragraph",
                    "runs": [
                        { "kind": "tab" },
                        { "kind": "text", "text": label },
                        { "kind": "tab" },
                        { "kind": "text", "text": "00000000" }
                    ],
                    "attrs": {
                        "indent": { "left": 58.6, "hanging": 58.6 },
                        "tabs": stops
                    }
                }),
                139.0,
            )
            .unwrap();
            assert_eq!(spans(&v), vec![(0, 0, 3, 8)]);
            approx(
                v["lines"][0]["width"].as_f64().unwrap(),
                58.6 + 8.0 * W0,
                "body text starts at the left indent after the label tab",
            );
        }
    }
}

// 16. a tab's font contributes to line metrics
#[test]
fn tab_font_size_drives_line_metrics() {
    let v = measure(
        json!([{ "kind": "tab", "fontSize": 24.0 }, { "kind": "text", "text": "0" }]),
        200.0,
    )
    .unwrap();
    let line = &v["lines"][0];
    approx(line["ascent"].as_f64().unwrap(), 2.0 * ASC, "24pt ascent");
    approx(line["lineHeight"].as_f64().unwrap(), 2.0 * LH, "24pt line");
}

// ---- field runs ---------------------------------------------------------

// 17. fields use fallback text, run formatting, and a `"1"` default
#[test]
fn field_measures_at_fallback_text() {
    // '1' and '0' share the 1139-unit digit advance
    let v = measure(json!([{ "kind": "field", "fallback": "00" }]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        2.0 * W0,
        "fallback",
    );

    // absent and empty fallback both measure as "1"
    for runs in [
        json!([{ "kind": "field" }]),
        json!([{ "kind": "field", "fallback": "" }]),
    ] {
        let v = measure(runs, 200.0).unwrap();
        approx(v["lines"][0]["width"].as_f64().unwrap(), W0, "default '1'");
    }

    // Field font size drives line metrics like any run.
    let v = measure(
        json!([{ "kind": "field", "fontSize": 24.0 }, { "kind": "text", "text": "0" }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        2.0 * LH,
        "24pt field line",
    );
}

#[test]
fn grid_keeps_exact_heights_and_snaps_before_applying_the_minimum() {
    let exact = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": {
                "docGridPitchPx": 24.0,
                "spacing": { "line": 10.0, "lineUnit": "px", "lineRule": "exact" }
            }
        }),
        200.0,
    )
    .unwrap();
    approx(
        exact["lines"][0]["lineHeight"].as_f64().unwrap(),
        10.0,
        "exact lineHeight",
    );
    let at_least = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": {
                "docGridPitchPx": 24.0,
                "spacing": { "line": 30.0, "lineUnit": "px", "lineRule": "atLeast" }
            }
        }),
        200.0,
    )
    .unwrap();
    approx(
        at_least["lines"][0]["lineHeight"].as_f64().unwrap(),
        30.0,
        "atLeast keeps its resolved height",
    );
    let at_least_content_wins = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": {
                "docGridPitchPx": 24.0,
                "spacing": { "line": 10.0, "lineUnit": "px", "lineRule": "atLeast" }
            }
        }),
        200.0,
    )
    .unwrap();
    approx(
        at_least_content_wins["lines"][0]["lineHeight"]
            .as_f64()
            .unwrap(),
        24.0,
        "content-winning atLeast uses the snapped height",
    );
}

#[test]
fn horizontal_rule_reserves_atomic_width_and_run_font_metrics() {
    let v = measure(
        json!([
            {"kind":"text","text":"000000000000000"},
            {"kind":"horizontalRule","width":100,"fallback":"\u{200b}","fontSize":24},
            {"kind":"text","text":"0"}
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 15), (1, 0, 2, 1)]);
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        100.0 + W0,
        "rule advance",
    );
    approx(
        v["lines"][1]["lineHeight"].as_f64().unwrap(),
        2.0 * LH,
        "rule font metrics",
    );
    assert!(measure(json!([{"kind":"horizontalRule","width":-1}]), 200.0).is_err());
}

// 18. a field that doesn't fit a non-empty line wraps whole (one unbreakable
// glyph), and a field after a tab anchors on end stops via followingWidth
#[test]
fn field_wraps_whole_and_anchors_after_tabs() {
    // 22 zeros fill 195.77px of a 200px line; the 2-digit field wraps
    let v = measure(
        json!([
            { "kind": "text", "text": "0000000000000000000000" },
            { "kind": "field", "fallback": "00" }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 22), (1, 0, 1, 1)]);
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        2.0 * W0,
        "wrapped field",
    );

    // TOC pattern: tab to an end stop at 100px, page-number field after —
    // the field's width anchors the tab, closing the line at exactly 100px
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "tab" }, { "kind": "field", "fallback": "00" }],
            "attrs": { "tabs": [{ "val": "end", "pos": 1500.0 }] }
        }),
        300.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        100.0,
        "field anchored on end stop",
    );
}

const TOC_LINE_WIDTH_TWIPS: u32 = 8788;
const TOC_LINE_WIDTH_PX: f64 = TOC_LINE_WIDTH_TWIPS as f64 / 15.0;

fn measure_tabbed_field(alignment: &str, line_width_twips: u32, overshoot_twips: u32) -> Value {
    measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "field", "fallback": "0" }
            ],
            "attrs": { "tabs": [{ "val": alignment, "pos": line_width_twips + overshoot_twips, "leader": "dot" }] }
        }),
        line_width_twips as f64 / 15.0,
    )
    .unwrap()
}

#[test]
fn a_left_tab_at_the_line_edge_still_wraps_the_field() {
    let v = measure_tabbed_field("left", TOC_LINE_WIDTH_TWIPS, 0);
    assert_eq!(spans(&v), vec![(0, 0, 0, 2), (1, 0, 1, 1), (2, 0, 2, 1)]);
}

/// Word ends the text at the edge for each of these distances and alignments.
#[test]
fn tabs_at_or_past_the_line_edge_keep_the_field_on_the_line() {
    for alignment in ["right", "end", "center", "decimal"] {
        for overshoot_twips in [
            0, 1, 10, 20, 21, 30, 46, 60, 100, 144, 200, 288, 360, 500, 720,
        ] {
            let v = measure_tabbed_field(alignment, TOC_LINE_WIDTH_TWIPS, overshoot_twips);
            assert_eq!(
                spans(&v),
                vec![(0, 0, 2, 1)],
                "{alignment} tab, {overshoot_twips} twips past the edge"
            );
            approx(
                v["lines"][0]["width"].as_f64().unwrap(),
                TOC_LINE_WIDTH_PX,
                "tab and field reach the line edge",
            );
        }
    }
}

#[test]
fn a_tab_past_the_line_edge_keeps_a_picture_and_text_on_the_line() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "image", "width": 53.0, "height": 13.0 },
                { "kind": "text", "text": "0" }
            ],
            "attrs": { "tabs": [
                { "val": "right", "pos": TOC_LINE_WIDTH_TWIPS + 288 },
                { "val": "left", "pos": TOC_LINE_WIDTH_TWIPS + 588 }
            ] }
        }),
        TOC_LINE_WIDTH_PX,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 3, 1)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        TOC_LINE_WIDTH_PX,
        "picture and text end at the line edge",
    );
}

/// A picture beside the line would cover text that ends at the edge.
#[test]
fn a_tab_at_or_past_the_line_edge_keeps_the_text_clear_of_a_floating_picture() {
    for overshoot_twips in [0, 300, 720] {
        let v = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [
                    { "kind": "text", "text": "00" },
                    { "kind": "tab" },
                    { "kind": "text", "text": "0" },
                    { "kind": "image", "width": 48.0, "height": 20.0,
                      "wrapType": "square", "displayMode": "float",
                      "position": { "horizontal": { "posOffset": 0 } } }
                ],
                "attrs": { "tabs": [{ "val": "right", "pos": TOC_LINE_WIDTH_TWIPS + overshoot_twips }] }
            }),
            TOC_LINE_WIDTH_PX,
        )
        .unwrap();
        assert_eq!(v["lines"].as_array().unwrap().len(), 1);
        approx(
            v["lines"][0]["width"].as_f64().unwrap(),
            TOC_LINE_WIDTH_PX + f64::from(overshoot_twips) / 15.0 - 48.0,
            "the picture's width is kept free before the stop",
        );
    }
}

#[test]
fn a_floating_picture_before_a_tab_past_the_line_edge_changes_nothing() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "image", "width": 48.0, "height": 20.0,
                  "wrapType": "square", "displayMode": "float",
                  "position": { "horizontal": { "align": "right" } } },
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "text", "text": "0" }
            ],
            "attrs": { "tabs": [{ "val": "right", "pos": TOC_LINE_WIDTH_TWIPS + 30 }] }
        }),
        TOC_LINE_WIDTH_PX,
    )
    .unwrap();
    assert_eq!(v["lines"].as_array().unwrap().len(), 2);
}

#[test]
fn a_condensed_space_after_a_tab_at_the_line_edge_stays_on_the_line() {
    for alignment in ["right", "center", "decimal"] {
        let v = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [
                    { "kind": "text", "text": "0" },
                    { "kind": "tab" },
                    { "kind": "text", "text": " ", "letterSpacing": -16.0 / 3.0 }
                ],
                "attrs": { "tabs": [{ "val": alignment, "pos": 1500 }] }
            }),
            100.0,
        )
        .unwrap();
        assert_eq!(v["lines"].as_array().unwrap().len(), 1, "{alignment}");
    }
}

#[test]
fn near_edge_tab_keeps_grid_advance_when_following_text_is_too_wide() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "text", "text": "000000000000" }
            ],
            "attrs": { "tabs": [{ "val": "right", "pos": 1501 }] }
        }),
        100.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        48.0 + 5.0 * W0,
        "tab advances to the default grid before the text",
    );
}

#[test]
fn near_edge_tab_uses_grid_when_clamped_advance_is_under_one_pixel() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "0000000000" },
                { "kind": "tab" },
                { "kind": "text", "text": "A" }
            ],
            "attrs": { "tabs": [{ "val": "right", "pos": 1501 }] }
        }),
        100.0,
    )
    .unwrap();
    assert_eq!(spans(&v)[0], (0, 0, 0, 10));
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        10.0 * W0,
        "only the text before the tab fits on the first line",
    );
}

#[test]
fn second_tab_wraps_when_the_pen_is_on_the_line_edge() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "text", "text": "0" },
                { "kind": "tab" }
            ],
            "attrs": { "tabs": [{ "val": "right", "pos": 1501 }] }
        }),
        100.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 2, 1), (3, 0, 3, 1)]);
}

#[test]
fn tabs_at_the_line_edge_allow_for_rounding() {
    for alignment in ["center", "decimal", "right"] {
        let v = measure_tabbed_field(alignment, 7723, 0);
        assert_eq!(spans(&v), vec![(0, 0, 2, 1)], "{alignment}");
    }
}

// ---- list markers -------------------------------------------------------
//
// Marker footprints are hand-computed from the marker-width
// rules: "0" = W0, "1." = W0 + 4.4453125 (period = space advance) = 13.34375,
// default 720tw grid line at 48px. The footprint is pinned by wrap thresholds:
// text that fits exactly at (maxWidth − footprint) stays on one line, and one
// px less forces the wrap.

/// First-line availability probe: lines produced for `"00 00"` (40.0390625px)
/// against `max_width` with the given attrs.
fn marker_lines(attrs: Value, max_width: f64) -> usize {
    measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "00 00" }],
            "attrs": attrs
        }),
        max_width,
    )
    .unwrap()["lines"]
        .as_array()
        .unwrap()
        .len()
}

const TEXT_00_00: f64 = 4.0 * W0 + SP; // 40.0390625

const SYMBOL_12_ASCENT: f64 = 2059.0 / 2048.0 * 16.0;

fn measure_marker_pair(
    body: (&str, f64),
    attrs: Value,
) -> (ParagraphExtentOut, ParagraphExtentOut) {
    let (family, size) = body;
    let runs = json!([
        {"kind": "text", "text": "First", "fontFamily": family, "fontSize": size},
        {"kind": "lineBreak"},
        {"kind": "text", "text": "Second", "fontFamily": family, "fontSize": size}
    ]);
    measure_marker_pair_with_runs(body, attrs, runs)
}

fn measure_marker_pair_with_runs(
    (family, size): (&str, f64),
    attrs: Value,
    runs: Value,
) -> (ParagraphExtentOut, ParagraphExtentOut) {
    let mut fonts = store();
    let arial = FontId::from_u32(0);
    let symbol = fonts.register_named_substitute(arial, "Symbol").unwrap();
    let consolas = fonts.register_named_substitute(arial, "Consolas").unwrap();
    let times = fonts
        .register(
            include_bytes!("../../../packages/fonts/assets/LiberationSerif-Regular.ttf").to_vec(),
        )
        .unwrap();
    let courier = fonts
        .register(
            include_bytes!("../../../packages/fonts/assets/LiberationMono-Regular.ttf").to_vec(),
        )
        .unwrap();
    let mut input = json!({
        "block": {
            "kind": "paragraph",
            "runs": runs,
            "attrs": attrs
        },
        "maxWidth": 300.0,
        "fontChains": {
            "arial|0|0": [arial.to_u32()], "symbol|0|0": [symbol.to_u32()],
            "consolas|0|0": [consolas.to_u32()],
            "times new roman|0|0": [times.to_u32()], "courier new|0|0": [courier.to_u32()]
        },
        "defaults": {"fontFamily": family, "fontSize": size}
    });
    let measure =
        |input| measure_paragraph(&fonts, &serde_json::from_value(input).unwrap()).unwrap();
    let marked = measure(input.clone());
    input["block"]["attrs"]
        .as_object_mut()
        .unwrap()
        .remove("listMarker");
    let body = measure(input);
    (body, marked)
}

fn line_box(line: &TypesetRowOut) -> (f32, f32, f32) {
    (line.ascent, line.descent, line.line_height)
}

fn check_symbol_raise(multiplier: f64) {
    for hanging in [0, 24] {
        let (body, marked) = measure_marker_pair(
            ("Arial", 10.0),
            json!({
                "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
                "indent": {"left": 24, "hanging": hanging}, "listMarkerSuffix": "nothing",
                "spacing": {"lineRule": "auto", "lineUnit": "multiplier", "line": multiplier}
            }),
        );
        let content_ascent = ASC * 10.0 / 12.0;
        let body_ascent = content_ascent * multiplier.min(1.0);
        let raise = SYMBOL_12_ASCENT - content_ascent;
        assert_eq!(body.lines.len(), 2);
        approx(f64::from(body.lines[0].ascent), body_ascent, "body ascent");
        approx(
            f64::from(marked.lines[0].ascent),
            body_ascent + raise,
            "first-line ascent",
        );
        approx(
            f64::from(marked.lines[0].line_height),
            f64::from(body.lines[0].line_height) + raise,
            "first-line height",
        );
        assert_eq!(marked.lines[0].descent, body.lines[0].descent);
        assert_eq!(marked.lines[1..], body.lines[1..]);
        approx(
            f64::from(marked.total_height - body.total_height),
            raise,
            "paragraph height",
        );
    }
}

#[test]
fn symbol_bullet_raises_only_the_first_line() {
    check_symbol_raise(1.0);
}

#[test]
fn symbol_bullet_raise_is_unscaled_at_auto_multiples() {
    check_symbol_raise(0.5);
    check_symbol_raise(1.15);
    check_symbol_raise(1.5);
}

#[test]
fn snapped_grid_line_keeps_the_unraised_line_box() {
    for runs in [json!([{"kind": "text", "text": "First"}]), json!([])] {
        let (body, marked) = measure_marker_pair_with_runs(
            ("Arial", 10.0),
            json!({
                "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
                "docGridPitchPx": 24
            }),
            runs,
        );
        assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
    }
}

#[test]
fn taller_inline_image_keeps_the_unraised_line_box() {
    for spacing in [
        Value::Null,
        json!({"lineRule": "atLeast", "lineUnit": "px", "line": 12}),
    ] {
        let (body, marked) = measure_marker_pair_with_runs(
            ("Arial", 10.0),
            json!({
                "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
                "spacing": spacing
            }),
            json!([
                {"kind": "text", "text": "First"},
                {"kind": "image", "width": 8, "height": 40}
            ]),
        );
        assert_eq!(body.lines[0].ascent, 40.0);
        assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
    }
}

#[test]
fn whitespace_marker_keeps_the_unraised_line_box() {
    let (body, marked) = measure_marker_pair(
        ("Arial", 10.0),
        json!({"listMarker": " ", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12}),
    );
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn marker_ascent_uses_the_first_visible_text_run_as_body_fallback() {
    let (body, marked) = measure_marker_pair_with_runs(
        ("Arial", 10.0),
        json!({"listMarker": "•"}),
        json!([
            {
                "kind": "text", "text": "Hidden", "hidden": true,
                "fontFamily": "Symbol", "fontSize": 12
            },
            {"kind": "text", "text": "First"}
        ]),
    );
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn empty_line_floor_absorbs_part_of_the_marker_raise() {
    let ascent = ASC * 10.0 / 12.0;
    let descent = DESC * 10.0 / 12.0;
    for runs in [json!([]), json!([{"kind": "text", "text": " "}])] {
        for spacing in [
            Value::Null,
            json!({"lineRule": "atLeast", "lineUnit": "px", "line": 12}),
        ] {
            let (body, marked) = measure_marker_pair_with_runs(
                ("Arial", 10.0),
                json!({
                    "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
                    "spacing": spacing
                }),
                runs.clone(),
            );
            let body_line = &body.lines[0];
            let marked_line = &marked.lines[0];
            assert!(f64::from(body_line.line_height) > ascent + descent);
            approx(
                f64::from(marked_line.ascent),
                SYMBOL_12_ASCENT,
                "marker ascent",
            );
            approx(
                f64::from(marked_line.line_height),
                SYMBOL_12_ASCENT + descent,
                "marker line height",
            );
            assert_eq!(marked_line.descent, body_line.descent);
        }
    }
}

#[test]
fn shorter_symbol_bullet_keeps_the_body_line_box() {
    let (body, marked) = measure_marker_pair(
        ("Times New Roman", 12.0),
        json!({"listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 10}),
    );
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn courier_bullet_descent_does_not_grow_the_line() {
    let (body, marked) = measure_marker_pair(
        ("Arial", 10.0),
        json!({
            "listMarker": "•", "listMarkerFontFamily": "Courier New", "listMarkerFontSize": 10
        }),
    );
    let scale = (10.0 * 96.0 / 72.0) / 2048.0;
    let courier_descent = 615.0 * scale;
    assert!(1705.0 * scale < f64::from(body.lines[0].ascent));
    assert!(courier_descent > f64::from(body.lines[0].descent));
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn marker_line_gap_does_not_grow_the_line() {
    let (body, marked) = measure_marker_pair(
        ("Arial", 10.0),
        json!({"listMarker": "•", "listMarkerFontFamily": "Consolas", "listMarkerFontSize": 11}),
    );
    let scale = (11.0 * 96.0 / 72.0) / 2048.0;
    let body_ascent = f64::from(body.lines[0].ascent);
    assert!(1521.0 * scale < body_ascent && (1521.0 + 350.0) * scale > body_ascent);
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn taller_symbol_bullet_keeps_the_exact_line_box() {
    let (body, marked) = measure_marker_pair(
        ("Arial", 10.0),
        json!({
            "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
            "spacing": {"lineRule": "exact", "lineUnit": "px", "line": 12}
        }),
    );
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn same_font_decimal_marker_keeps_the_body_line_box() {
    let (body, marked) = measure_marker_pair(("Arial", 10.0), json!({"listMarker": "1."}));
    assert_eq!(line_box(&marked.lines[0]), line_box(&body.lines[0]));
}

#[test]
fn symbol_bullet_grows_at_least_only_beyond_the_floor() {
    for floor in [12.0_f64, 17.0, 20.0] {
        let (body, marked) = measure_marker_pair(
            ("Arial", 10.0),
            json!({
                "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
                "spacing": {"lineRule": "atLeast", "lineUnit": "px", "line": floor}
            }),
        );
        let descent = f64::from(body.lines[0].descent);
        let height = (SYMBOL_12_ASCENT + descent).max(floor);
        approx(
            f64::from(marked.lines[0].line_height),
            height,
            "at-least height",
        );
        approx(
            f64::from(marked.lines[0].ascent),
            height - descent,
            "at-least ascent",
        );
        assert_eq!(marked.lines[0].descent, body.lines[0].descent);
        assert_eq!(marked.lines[1..], body.lines[1..]);
    }
}

#[test]
fn marker_ascent_prefers_level_then_paragraph_mark_over_body() {
    let (body, marked) = measure_marker_pair(
        ("Arial", 10.0),
        json!({"listMarker": "•", "defaultFontFamily": "Symbol", "defaultFontSize": 12}),
    );
    approx(
        f64::from(marked.lines[0].ascent),
        SYMBOL_12_ASCENT,
        "paragraph mark ascent",
    );
    let (_, explicit) = measure_marker_pair(
        ("Arial", 10.0),
        json!({
            "listMarker": "•", "defaultFontFamily": "Symbol", "defaultFontSize": 12,
            "listMarkerFontFamily": "Arial", "listMarkerFontSize": 10
        }),
    );
    assert_eq!(line_box(&explicit.lines[0]), line_box(&body.lines[0]));
}

// 19. suffix semantics: nothing = natural width, space = + one space glyph,
// tab (default) = grow to the next default-grid stop
#[test]
fn list_marker_suffix_footprints() {
    // nothing: marker "0" costs exactly W0
    let attrs = |suffix: &str| json!({ "listMarker": "0", "listMarkerSuffix": suffix });
    assert_eq!(marker_lines(attrs("nothing"), W0 + TEXT_00_00), 1);
    assert_eq!(marker_lines(attrs("nothing"), W0 + TEXT_00_00 - 1.0), 2);

    // space: + one space advance
    assert_eq!(marker_lines(attrs("space"), W0 + SP + TEXT_00_00), 1);
    assert_eq!(marker_lines(attrs("space"), W0 + SP + TEXT_00_00 - 1.0), 2);

    // default tab suffix: "1." (13.34px) grows to the 48px grid line
    let tab_attrs = json!({ "listMarker": "1." });
    assert_eq!(marker_lines(tab_attrs.clone(), 48.0 + TEXT_00_00), 1);
    assert_eq!(marker_lines(tab_attrs, 48.0 + TEXT_00_00 - 1.0), 2);
}

// 20. tab-suffix stop resolution: a closer custom stop beats the grid, the
// document defaultTabStopTwips drives the grid, and no grid at all falls
// back to natural + half an em
#[test]
fn list_marker_tab_stop_resolution() {
    // custom start stop at 300tw = 20px beats the 48px grid line
    let custom = json!({
        "listMarker": "1.",
        "tabs": [{ "val": "start", "pos": 300.0 }]
    });
    assert_eq!(marker_lines(custom.clone(), 20.0 + TEXT_00_00), 1);
    assert_eq!(marker_lines(custom, 20.0 + TEXT_00_00 - 1.0), 2);

    // w:defaultTabStop 300tw → grid stops every 20px
    let grid = json!({ "listMarker": "1.", "defaultTabStopTwips": 300.0 });
    assert_eq!(marker_lines(grid.clone(), 20.0 + TEXT_00_00), 1);
    assert_eq!(marker_lines(grid, 20.0 + TEXT_00_00 - 1.0), 2);

    // defaultTabStop 0 and no custom stops: natural + 0.5em = 13.34375 + 8
    let bare = json!({ "listMarker": "1.", "defaultTabStopTwips": 0.0 });
    let footprint = 13.34375 + 8.0;
    assert_eq!(marker_lines(bare.clone(), footprint + TEXT_00_00), 1);
    assert_eq!(marker_lines(bare, footprint + TEXT_00_00 - 1.0), 2);
}

// 21. marker font size from the numbering level rPr scales the footprint;
// hidden markers and hanging-indent markers cost nothing
#[test]
fn list_marker_font_and_zero_width_paths() {
    // listMarkerFontSize 24pt doubles the marker "0" to 2×W0
    let big = json!({
        "listMarker": "0",
        "listMarkerSuffix": "nothing",
        "listMarkerFontSize": 24.0
    });
    assert_eq!(marker_lines(big.clone(), 2.0 * W0 + TEXT_00_00), 1);
    assert_eq!(marker_lines(big, 2.0 * W0 + TEXT_00_00 - 1.0), 2);

    // w:vanish on the marker: no footprint
    let hidden = json!({ "listMarker": "00000000", "listMarkerHidden": true });
    assert_eq!(marker_lines(hidden, TEXT_00_00), 1);

    // Nonzero hanging removes the marker footprint and font lookup.
    let hanging = json!({
        "listMarker": "1.",
        "listMarkerFontFamily": "Nope",
        "indent": { "hanging": 12.0 }
    });
    measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "abc" }],
            "attrs": hanging
        }),
        200.0,
    )
    .expect("hanging-indent marker skips marker-font resolution");

    // the empty-paragraph path returns before marker resolution too
    measure_with(
        json!({
            "kind": "paragraph",
            "runs": [],
            "attrs": { "listMarker": "1.", "listMarkerFontFamily": "Nope" }
        }),
        200.0,
    )
    .expect("empty paragraph never measures its marker");
}

#[test]
fn visible_list_marker_reserves_the_hanging_slot_on_the_first_line() {
    for hidden in [false, true] {
        let block = json!({
            "kind":"paragraph", "runs":[{"kind":"text","text":"000 000"}],
            "attrs":{"listMarker":"1.","listMarkerHidden":hidden,"indent":{"left":24,"hanging":24}}
        });
        let measured = measure_with(block, 64.0).unwrap();
        let expected = if hidden {
            vec![(0, 0, 0, 7)]
        } else {
            vec![(0, 0, 0, 4), (0, 4, 0, 7)]
        };
        assert_eq!(spans(&measured), expected);
    }
}

/// Attributes for a 12pt marker wider than its 113.4px hanging indent.
fn overrun_marker_attrs() -> Value {
    json!({
        "listMarker": "1.2.3.4.5.6.7.8.9",
        "listMarkerFontFamily": "Liberation Sans",
        "listMarkerFontSize": 12.0,
        "defaultTabStopTwips": 709.0,
        "indent": { "left": 113.4, "hanging": 113.4 }
    })
}

/// Measures a marker's natural width with the standard 12pt font.
fn marker_natural_width(marker: &Value) -> f64 {
    measure(json!([{ "kind": "text", "text": marker }]), 1000.0).unwrap()["lines"][0]["width"]
        .as_f64()
        .unwrap()
}

/// An overrun narrows the first full line and leaves following lines unchanged.
#[test]
fn list_marker_tab_overrun_narrows_only_the_first_line() {
    let attrs = overrun_marker_attrs();
    let left = 113.4;
    let natural_width = marker_natural_width(&attrs["listMarker"]);
    assert!(natural_width > left);
    let grid_interval = 709.0 / 1440.0 * 96.0;
    let grid_stop = ((natural_width / grid_interval).floor() + 1.0) * grid_interval;
    let overrun = grid_stop - left;
    let glyph_advance = overrun / 4.0;
    let body_width = 20.0 * glyph_advance;
    let runs = json!([{
        "kind": "text",
        "text": "0".repeat(80),
        "horizontalScale": glyph_advance / W0 * 100.0
    }]);
    for suffix in [None, Some("tab")] {
        let mut attrs = attrs.clone();
        if let Some(suffix) = suffix {
            attrs["listMarkerSuffix"] = json!(suffix);
        }
        let measured = measure_with(
            json!({ "kind": "paragraph", "runs": runs, "attrs": attrs }),
            left + body_width,
        )
        .unwrap();
        let lines = measured["lines"].as_array().unwrap();
        let mut expected_keys = BASE_LINE_KEYS.to_vec();
        expected_keys.push("markerTabOffset");
        expected_keys.sort_unstable();
        assert_eq!(line_keys(&measured, 0), expected_keys);
        approx(
            lines[0]["markerTabOffset"].as_f64().unwrap(),
            overrun,
            "marker advances to the next column grid line",
        );
        let first_width = lines[0]["width"].as_f64().unwrap();
        let second_width = lines[1]["width"].as_f64().unwrap();
        approx(first_width, body_width - overrun, "first full line width");
        approx(second_width, body_width, "second full line width");
        approx(second_width - first_width, overrun, "first-line narrowing");
        assert!(
            lines[1..]
                .iter()
                .all(|line| line.get("markerTabOffset").is_none())
        );

        attrs["listMarker"] = json!("1.");
        let short = measure_with(
            json!({ "kind": "paragraph", "runs": runs, "attrs": attrs }),
            left + body_width,
        )
        .unwrap();
        assert!(short["lines"][0].get("markerTabOffset").is_none());
        approx(
            short["lines"][0]["width"].as_f64().unwrap(),
            body_width,
            "short marker keeps the existing first-line width",
        );
    }
}

/// Custom stops beat farther grid lines, while clear and bar stops are ignored.
#[test]
fn list_marker_tab_overrun_chooses_the_closest_stop() {
    for (left, hanging) in [(113.4, 113.4), (150.0, 113.4)] {
        let mut attrs = overrun_marker_attrs();
        attrs["indent"] = json!({ "left": left, "hanging": hanging });
        let natural_width = marker_natural_width(&attrs["listMarker"]);
        let marker_end = left - hanging + natural_width;
        assert!(marker_end > left);
        let grid_interval = 709.0 / 1440.0 * 96.0;
        let grid_stop = ((marker_end / grid_interval).floor() + 1.0) * grid_interval;
        let custom_stop = (marker_end + grid_stop) / 2.0;
        for (stop, expected) in [(custom_stop, custom_stop), (grid_stop + 10.0, grid_stop)] {
            attrs["tabs"] = json!([
                { "val": "clear", "pos": (marker_end + 1.0) * 15.0 },
                { "val": "bar", "pos": (marker_end + 2.0) * 15.0 },
                { "val": "start", "pos": stop * 15.0 }
            ]);
            let measured = measure_with(
                json!({
                    "kind": "paragraph",
                    "runs": [{ "kind": "text", "text": "item" }],
                    "attrs": attrs
                }),
                400.0,
            )
            .unwrap();
            approx(
                measured["lines"][0]["markerTabOffset"].as_f64().unwrap(),
                expected - left,
                "closest stop from the column left edge wins",
            );
        }
    }
}

/// An overrun that leaves less than an em for the text keeps today's text start.
#[test]
fn list_marker_tab_overrun_without_room_keeps_the_text_at_the_indent() {
    let mut attrs = overrun_marker_attrs();
    let natural_width = marker_natural_width(&attrs["listMarker"]);
    let grid_interval = 709.0 / 1440.0 * 96.0;
    let overrun = ((natural_width / grid_interval).floor() + 1.0) * grid_interval - 113.4;
    attrs["indent"]["right"] = json!(0.0);
    for room in [-1.0, 5.0, 15.0] {
        let measured = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "00" }],
                "attrs": attrs
            }),
            113.4 + overrun + room,
        )
        .unwrap();
        assert!(measured["lines"][0].get("markerTabOffset").is_none());
        approx(
            measured["lines"][0]["width"].as_f64().unwrap(),
            2.0 * W0,
            "text stays on the first line at the indent",
        );
    }
    let measured = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "00" }],
            "attrs": attrs
        }),
        113.4 + overrun + 17.0,
    )
    .unwrap();
    approx(
        measured["lines"][0]["markerTabOffset"].as_f64().unwrap(),
        overrun,
        "an em of room keeps the overrun",
    );
}

/// Without grid or custom stops, an overrunning marker receives a half-em gap.
#[test]
fn list_marker_tab_overrun_without_stops_uses_half_an_em() {
    let mut attrs = overrun_marker_attrs();
    attrs["defaultTabStopTwips"] = json!(0.0);
    let natural_width = marker_natural_width(&attrs["listMarker"]);
    let measured = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "item" }],
            "attrs": attrs
        }),
        400.0,
    )
    .unwrap();
    approx(
        measured["lines"][0]["markerTabOffset"].as_f64().unwrap(),
        natural_width + 8.0 - 113.4,
        "half-em gap after the marker",
    );
}

/// First-line tabs resolve from the overrun, while subsequent tabs keep the body origin.
#[test]
fn list_marker_tab_overrun_shifts_only_first_line_tab_positions() {
    let attrs = overrun_marker_attrs();
    let natural_width = marker_natural_width(&attrs["listMarker"]);
    let grid_interval = 709.0 / 1440.0 * 96.0;
    let body_start = ((natural_width / grid_interval).floor() + 1.0) * grid_interval;
    let measured = measure_with_shaping(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "tab" },
                { "kind": "text", "text": "0" },
                { "kind": "lineBreak" },
                { "kind": "tab" },
                { "kind": "text", "text": "0" }
            ],
            "attrs": attrs
        }),
        400.0,
        true,
    )
    .unwrap();
    assert_eq!(measured["lines"].as_array().unwrap().len(), 2);
    let next_stop = |x: f64| ((x / grid_interval).floor() + 1.0) * grid_interval;
    approx(
        measured["lines"][0]["width"].as_f64().unwrap(),
        next_stop(body_start) - body_start + W0,
        "first-line tab advances from the marker stop",
    );
    approx(
        measured["lines"][1]["width"].as_f64().unwrap(),
        next_stop(113.4) - 113.4 + W0,
        "second-line tab advances from the left indent",
    );
    assert!(measured["lines"][1].get("markerTabOffset").is_none());
}

/// Excluded marker and indent cases preserve their measurement and font lookup behavior.
#[test]
fn list_marker_tab_overrun_leaves_other_cases_unchanged() {
    for excluded in [
        json!({ "bidi": true }),
        json!({ "listMarkerSuffix": "space" }),
        json!({ "listMarkerSuffix": "nothing" }),
        json!({ "listMarkerSuffix": "unknown" }),
        json!({ "listMarkerHidden": true }),
        json!({ "listMarker": "" }),
        json!({ "listMarker": null }),
        json!({ "indent": { "left": 0.0, "hanging": 113.4 } }),
        json!({ "indent": { "left": -24.0, "hanging": 113.4 } }),
        json!({ "indent": { "left": 113.4, "hanging": 150.0 } }),
    ] {
        let mut attrs = overrun_marker_attrs();
        attrs
            .as_object_mut()
            .unwrap()
            .extend(excluded.as_object().unwrap().clone());
        attrs["listMarkerFontFamily"] = json!("Nope");
        let measured = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "00 00" }],
                "attrs": attrs
            }),
            500.0,
        )
        .expect("excluded cases skip marker font resolution");
        assert!(measured["lines"][0].get("markerTabOffset").is_none());
        approx(
            measured["lines"][0]["width"].as_f64().unwrap(),
            TEXT_00_00,
            "excluded case keeps its text width",
        );
    }
    for hanging in [0.0, -12.0] {
        let mut attrs = overrun_marker_attrs();
        attrs["indent"]["hanging"] = json!(hanging);
        let measured = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "00 00" }],
                "attrs": attrs
            }),
            500.0,
        )
        .unwrap();
        assert!(measured["lines"][0].get("markerTabOffset").is_none());
    }
}

// ---- inline images ------------------------------------------------------
//
// Lines without a font-bearing run use the fallback at the 12pt default: ascent
// 0.8 × 16 = 12.8, descent 0.2 × 16 = 3.2, ruled height 16 × 1.15 = 18.4.

#[test]
fn inline_image_grows_the_line_box() {
    let v = measure(
        json!([{ "kind": "image", "width": 50.0, "height": 100.0 }]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1)]);
    let line = &v["lines"][0];
    approx(line["width"].as_f64().unwrap(), 50.0, "image width");
    approx(
        line["lineHeight"].as_f64().unwrap(),
        100.0,
        "alone: exactly the image",
    );
    approx(line["ascent"].as_f64().unwrap(), 100.0, "alone ascent");
    approx(line["descent"].as_f64().unwrap(), 0.0, "alone descent");

    // image flowing with text: baseline-seated, text descent below only
    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image", "width": 50.0, "height": 100.0 }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    let line = &v["lines"][0];
    approx(
        line["width"].as_f64().unwrap(),
        W0 + 50.0,
        "text+image width",
    );
    approx(
        line["lineHeight"].as_f64().unwrap(),
        100.0 + DESC,
        "with text: h + text descent",
    );
    approx(line["ascent"].as_f64().unwrap(), 100.0, "with text ascent");
    approx(line["descent"].as_f64().unwrap(), DESC, "text descent kept");

    // an image shorter than the text line changes nothing
    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image", "width": 10.0, "height": 10.0 }
        ]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "no growth",
    );

    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image", "width": 20.0, "height": 100.0,
              "distTop": 5.0, "distBottom": 7.0 }
        ]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        100.0 + DESC,
        "inline wrap distances do not affect line height",
    );
}

#[test]
fn a_multiple_rule_adds_its_room_below_an_image_alone_on_its_line() {
    for multiple in [1.0, 1.5, 2.0] {
        let measured = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "image", "width": 50.0, "height": 100.0 }],
                "attrs": { "spacing": { "line": multiple, "lineUnit": "multiplier", "lineRule": "auto" } }
            }),
            200.0,
        )
        .unwrap();
        let line = &measured["lines"][0];
        approx(line["ascent"].as_f64().unwrap(), 100.0, "image at the top");
        approx(
            line["lineHeight"].as_f64().unwrap(),
            100.0 + (multiple - 1.0) * LH,
            &format!("{multiple}x: image plus the rule's added room"),
        );
    }
}

#[test]
fn inline_images_keep_the_same_top_with_or_without_text() {
    let image = json!({ "kind": "image", "width": 50.0, "height": 100.0 });
    for runs in [
        json!([image]),
        json!([image, { "kind": "text", "text": "0" }]),
        json!([{ "kind": "text", "text": "0" }, image]),
        json!([image, image]),
    ] {
        let measured = measure(runs, 200.0).unwrap();
        let line = &measured["lines"][0];
        approx(line["ascent"].as_f64().unwrap(), 100.0, "image baseline");
        approx(
            line["lineHeight"].as_f64().unwrap(),
            100.0 + line["descent"].as_f64().unwrap(),
            "only descent follows the image",
        );
    }
}

#[test]
fn inline_wrap_distances_do_not_move_text_or_resize_image_only_lines() {
    for mut runs in [
        json!([{ "kind": "image", "width": 50.0, "height": 100.0 }]),
        json!([{ "kind": "image", "width": 50.0, "height": 100.0 }, { "kind": "text", "text": "0" }]),
    ] {
        let expected = measure(runs.clone(), 200.0).unwrap();
        runs[0]["distTop"] = json!(24.0);
        runs[0]["distBottom"] = json!(36.0);
        runs[0]["distLeft"] = json!(48.0);
        runs[0]["distRight"] = json!(60.0);
        assert_eq!(measure(runs, 200.0).unwrap(), expected);
    }
}

#[test]
fn inline_image_wrapping_keeps_the_declared_box() {
    // 22 zeros fill 195.77px; the 50px image wraps to its own line
    let v = measure(
        json!([
            { "kind": "text", "text": "0000000000000000000000" },
            { "kind": "image", "width": 50.0, "height": 30.0 }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 22), (1, 0, 1, 1)]);
    approx(
        v["lines"][1]["lineHeight"].as_f64().unwrap(),
        30.0,
        "wrapped image line",
    );

    // A 400px image stays on the empty 200px line at its declared height.
    let v = measure(
        json!([{ "kind": "image", "width": 400.0, "height": 100.0 }]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1)]);
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        100.0,
        "declared height reserved",
    );
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        400.0,
        "declared width kept",
    );
}

// 24. floating images skip line boxes but count after tabs
#[test]
fn floating_images_skip_but_count_after_tabs() {
    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image", "width": 50.0, "height": 500.0,
              "wrapType": "square", "displayMode": "float",
              "position": { "horizontal": { "align": "right" } } }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), W0, "no advance");
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "no growth",
    );

    // end stop at 100px: the floating image's 20px width joins the
    // following-runs width, pulling the tab back with it
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "tab" },
                { "kind": "image", "width": 20.0, "height": 20.0,
                  "wrapType": "square", "displayMode": "float",
                  "position": { "horizontal": { "posOffset": 0 } } },
                { "kind": "text", "text": "0" }
            ],
            "attrs": { "tabs": [{ "val": "end", "pos": 1500.0 }] }
        }),
        300.0,
    )
    .unwrap();
    // tab = 100 − (20 + W0); line advance adds only the text W0
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        100.0 - 20.0,
        "floating width anchored the stop",
    );
}

// ---- block / topAndBottom (own-line) images -----------------------------
//
// A block image
// (`displayMode == "block"` or `wrapType == "topAndBottom"`) takes its own
// line, its DECLARED height plus wrap distances (default 6px, NOT column-
// fitted) is the line box, it adds no width to the advance, and a fresh line
// opens after it. A lone own-line image has no font-bearing run, so it
// finalizes through the metrics-less fallback (12pt default: descent 3.2,
// empty-line height 16 × 1.15 = 18.4) and its image-alone branch grows the
// box by that descent on BOTH sides.

// 24a. a block/topAndBottom image alone gets its own line at declared
// height + distances + descent buffer both sides, then a trailing empty line
#[test]
fn own_line_image_takes_its_own_line() {
    // `displayMode: block` and `wrapType: topAndBottom` share the path
    let variants = [
        json!([{ "kind": "image", "width": 50.0, "height": 100.0, "displayMode": "block" }]),
        json!([{ "kind": "image", "width": 50.0, "height": 100.0, "wrapType": "topAndBottom" }]),
    ];
    for runs in variants {
        let v = measure(runs, 200.0).unwrap();
        // the image's own line, then the empty line opened after it
        assert_eq!(spans(&v), vec![(0, 0, 0, 1), (1, 0, 1, 0)]);
        let img = &v["lines"][0];
        approx(
            img["width"].as_f64().unwrap(),
            0.0,
            "own-line image adds no width",
        );
        // maxImageHeightPx = 100 + 6 + 6 = 112; alone → + 2 × mark descent
        approx(
            img["lineHeight"].as_f64().unwrap(),
            112.0 + 2.0 * DESC,
            "own-line height",
        );
        approx(
            img["ascent"].as_f64().unwrap(),
            112.0 + DESC,
            "own-line ascent",
        );
        approx(img["descent"].as_f64().unwrap(), DESC, "mark descent");
        // trailing empty line at the paragraph mark's height
        approx(
            v["lines"][1]["lineHeight"].as_f64().unwrap(),
            LH,
            "trailing empty line",
        );
        approx(
            v["totalHeight"].as_f64().unwrap(),
            112.0 + 2.0 * DESC + LH,
            "total height",
        );
    }
}

// 24b. an own-line image finishes the current (text) line first, then takes
// its line, then opens a trailing empty one. Explicit zero wrap distances
// isolate the box to the declared image height.
#[test]
fn own_line_image_finishes_the_current_line_first() {
    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image", "width": 40.0, "height": 80.0,
              "displayMode": "block", "distTop": 0.0, "distBottom": 0.0 }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1), (1, 0, 1, 1), (2, 0, 2, 0)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), W0, "text width");
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "text line kept",
    );
    // image alone: 80 + 2 × mark descent (no distances), no width advance
    approx(
        v["lines"][1]["lineHeight"].as_f64().unwrap(),
        80.0 + 2.0 * DESC,
        "image line height",
    );
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        0.0,
        "no width advance",
    );
    approx(
        v["lines"][2]["lineHeight"].as_f64().unwrap(),
        LH,
        "trailing empty line",
    );
}

// 24c. own-line image width counts toward following-run width after a tab
#[test]
fn own_line_image_width_counts_after_a_tab() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "tab" },
                { "kind": "image", "width": 20.0, "height": 20.0, "displayMode": "block" }
            ],
            "attrs": { "tabs": [{ "val": "end", "pos": 1500.0 }] }
        }),
        300.0,
    )
    .unwrap();
    // end stop at 100px, following width = the block image's 20px, so the
    // tab on the first line measures 100 − 20 = 80px (the image then takes
    // its own line, adding no width there).
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        100.0 - 20.0,
        "block image width anchored the end stop",
    );
}

// 24d′. a paragraph carrying only an anchored float keeps the paragraph
// mark's line height, the way an empty paragraph does.
#[test]
fn float_only_paragraph_keeps_the_mark_line_height() {
    let v = measure(
        json!([{
            "kind": "image",
            "width": 50.0,
            "height": 400.0,
            "wrapType": "square",
            "displayMode": "float",
            "position": {}
        }]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), 0.0, "no width");
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "mark height",
    );
    approx(
        v["lines"][0]["ascent"].as_f64().unwrap(),
        ASC,
        "mark ascent",
    );
    approx(
        v["lines"][0]["descent"].as_f64().unwrap(),
        DESC,
        "mark descent",
    );
}

// 24d. a dimensionless image measures as zero size
#[test]
fn dimensionless_image_is_zero_size() {
    // lone image with no dims: one line, zero width, no growth
    let v = measure(json!([{ "kind": "image" }]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 1)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), 0.0, "zero width");
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "no growth (mark height)",
    );

    // inline after text: contributes nothing to the line width or height
    let v = measure(
        json!([
            { "kind": "text", "text": "0" },
            { "kind": "image" }
        ]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        W0,
        "text width only",
    );
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "text height only",
    );
}

#[test]
fn all_caps_lays_out_like_the_same_text_typed_in_capitals() {
    for alignment in ["left", "justify"] {
        let paragraph = |text: &str, all_caps: bool| {
            json!({
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": text, "allCaps": all_caps }],
                "attrs": { "alignment": alignment },
            })
        };
        let lower = measure_with(paragraph("aa a aaa aa a aaa aa", true), 40.0).unwrap();
        let upper = measure_with(paragraph("AA A AAA AA A AAA AA", false), 40.0).unwrap();
        let lines = |v: &Value| v["lines"].as_array().unwrap().clone();
        assert!(lines(&upper).len() > 1, "{alignment}: the text must wrap");
        assert_eq!(lines(&lower).len(), lines(&upper).len(), "{alignment}");
        for (lower, upper) in lines(&lower).iter().zip(lines(&upper).iter()) {
            assert_eq!(lower["width"], upper["width"], "{alignment}");
            assert_eq!(
                lower["clusterAdvances"], upper["clusterAdvances"],
                "{alignment}"
            );
        }
    }
}

// ---- smallCaps ----------------------------------------------------------

// 25. small caps use uppercase glyphs at a 0.7 synthesized scale
#[test]
fn small_caps_scales_uppercased_lowercase() {
    // 'a' → 'A' at 0.7: WA × 0.7
    let v = measure(
        json!([{ "kind": "text", "text": "a", "smallCaps": true }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA * 0.7,
        "lowercase scaled",
    );

    // uppercase and uncased chars are untouched
    let v = measure(
        json!([{ "kind": "text", "text": "A0", "smallCaps": true }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA + W0,
        "uppercase/digits full size",
    );

    // mixed: 'aA' = scaled cap + full cap (segments split at the scale
    // boundary — no cross-boundary kerning, like the browser's separate
    // synthesized font run)
    let v = measure(
        json!([{ "kind": "text", "text": "aA", "smallCaps": true }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA * 0.7 + WA,
        "mixed case",
    );

    // allCaps wins over smallCaps: full-size uppercase (CSS text-transform
    // runs before font-variant finds any lowercase)
    let v = measure(
        json!([{ "kind": "text", "text": "a", "smallCaps": true, "allCaps": true }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA,
        "allCaps beats smallCaps",
    );

    // smallCaps composes with horizontalScale (w:w): both multiply
    let v = measure(
        json!([{ "kind": "text", "text": "a", "smallCaps": true, "horizontalScale": 200.0 }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA * 0.7 * 2.0,
        "smallCaps × horizontalScale",
    );
}

// ---- pair kerning (w:kern) ----------------------------------------------

// 25b. Word kerns only above a nonzero w:kern threshold, so a run that
// carries none measures at the plain hmtx sum — "AV" is a kerned pair in the
// fixture, so a missing gate would show up as a narrower line
#[test]
fn absent_kerning_threshold_measures_unkerned() {
    let v = measure(json!([{ "kind": "text", "text": "AV" }]), 200.0).unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA * 2.0,
        "no w:kern",
    );

    let v = measure(
        json!([{ "kind": "text", "text": "AV", "kerningMinPt": 1.0 }]),
        200.0,
    )
    .unwrap();
    let kerned = v["lines"][0]["width"].as_f64().unwrap();
    assert!(
        kerned < WA * 2.0 - 1e-3,
        "w:kern at or below the font size tightens AV: got {kerned}"
    );

    let v = measure(
        json!([{ "kind": "text", "text": "AV", "kerningMinPt": 14.0 }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        WA * 2.0,
        "w:kern above the font size",
    );
}

// ---- RTL / bidi ---------------------------------------------------------
//
// Liberation Sans covers Hebrew. Hand-computed hmtx advances (fontTools on
// the raw tables; the fixture has NO GPOS pair kerning among these glyphs):
//   א=1286  ב=1225  ג=866  ש=1495  ל=1085  ו=532  ם=1389
// At 12pt/16px (scale 1/128):
//   "שלום" = (1495+1085+532+1389)/128 = 35.1640625
//   "אבג"  = (1286+1225+866)/128     = 26.3828125
// Arabic uses the packaged Noto Naskh Arabic face so the test covers the same
// rustybuzz joining path the canvas GlyphRun renderer uses.

const W_SHALOM: f64 = 4501.0 / 128.0;
const W_ABG: f64 = 3377.0 / 128.0;

// 26. a Hebrew word: shaped RTL, width is the logical advance sum, spans
// count UTF-16 units; the rtl run flag and the bidi paragraph attr only
// pick the UBA base direction and change nothing about the sums
#[test]
fn hebrew_word_width_and_utf16_spans() {
    let v = measure(json!([{ "kind": "text", "text": "שלום" }]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 4)]);
    approx(v["lines"][0]["width"].as_f64().unwrap(), W_SHALOM, "shalom");

    let v = measure(
        json!([{ "kind": "text", "text": "שלום", "rtl": true }]),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        W_SHALOM,
        "rtl flag",
    );

    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "שלום" }],
            "attrs": { "bidi": true }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        W_SHALOM,
        "bidi attr",
    );

    // fields measure bidi text too (measure_plain_text path)
    let v = measure(json!([{ "kind": "field", "fallback": "שלום" }]), 200.0).unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        W_SHALOM,
        "rtl field",
    );
}

// 27. mixed LTR/RTL on one line: per-level segments shaped separately,
// width = sum of segment advances, span stays logical
#[test]
fn mixed_ltr_rtl_line_sums_segment_advances() {
    let v = measure(json!([{ "kind": "text", "text": "0 אבג" }]), 200.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 5)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        W0 + SP + W_ABG,
        "mixed line",
    );
}

// 28. wrapping across direction boundaries keeps logical UTF-16 spans
#[test]
fn wrap_between_ltr_and_rtl_keeps_logical_spans() {
    // "00 " = 22.24px fits 40px; "שלום" (35.16) wraps whole to line 2
    let v = measure(json!([{ "kind": "text", "text": "00 שלום" }]), 40.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 3), (0, 3, 0, 7)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        2.0 * W0 + SP,
        "ltr line keeps trailing space",
    );
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        W_SHALOM,
        "rtl line",
    );
}

#[test]
fn arabic_word_measures_without_browser_fallback_and_keeps_logical_spans() {
    let v = measure_arabic(
        json!([{ "kind": "text", "text": "سلام", "rtl": true }]),
        200.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 4)]);
    let width = v["lines"][0]["width"].as_f64().unwrap();
    assert!(
        width > 10.0 && width < 200.0,
        "Arabic word should measure to a plausible positive width, got {width}"
    );
}

// indents narrow the affected lines (first-line offset vs body width)
#[test]
fn first_line_indent_narrows_only_the_first_line() {
    // "0 0" is 22.24px; fits 25px unindented on one line
    let runs = json!([{ "kind": "text", "text": "0 0" }]);
    let v = measure(runs.clone(), 25.0).unwrap();
    assert_eq!(spans(&v).len(), 1, "no indent: single line");

    // firstLine indent 8 → first line available = 17 → wrap after "0 "
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": runs,
            "attrs": { "indent": { "firstLine": 8.0 } }
        }),
        25.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 2), (0, 2, 0, 3)]);
}

// ---- float exclusion zones ----------------------------------------------
//
// The float context exercises per-line zone geometry. Zone
// probes use the default-font-size single-line estimate as the line height:
// defaults.fontSize is 12pt here, so the probe box is 16px tall, while the
// paragraph Y advances by the ruled line height of 18.3984375.
//
// Word widths at 12pt: "000 " = 3·W0 + SP = 31.140625, "000" = 26.6953125.

/// Measures a full block with floating zones.
fn measure_block_floats(
    block: Value,
    max_width: f64,
    zones: Value,
    paragraph_y_offset: f64,
) -> Result<Value, String> {
    let input = json!({
        "block": block,
        "maxWidth": max_width,
        "fontChains": { "liberation sans|0|0": [0] },
        "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" },
        "floatingZones": zones,
        "paragraphYOffset": paragraph_y_offset
    });
    let out = measure_paragraph_json(&store(), &input.to_string())?;
    Ok(serde_json::from_str(&out).expect("output is valid JSON"))
}

fn measure_floats(runs: Value, max_width: f64, zones: Value) -> Result<Value, String> {
    measure_block_floats(
        json!({ "kind": "paragraph", "runs": runs }),
        max_width,
        zones,
        0.0,
    )
}

/// Returns sorted line keys, including only present float fields.
fn line_keys(v: &Value, line: usize) -> Vec<String> {
    let mut keys: Vec<String> = v["lines"][line]
        .as_object()
        .unwrap()
        .keys()
        .cloned()
        .collect();
    keys.sort_unstable();
    keys
}

const BASE_LINE_KEYS: [&str; 8] = [
    "ascent",
    "descent",
    "headChar",
    "headRun",
    "lineHeight",
    "tailChar",
    "tailRun",
    "width",
];

// 29. a left zone covering lines 1–2 of a 4-line wrap: the covered lines
// narrow (breaks shift vs the zone-free baseline) and emit leftOffset; once
// the zone ends mid-paragraph the later lines regain full width and carry
// no float keys at all
#[test]
fn left_zone_narrows_covered_lines_then_releases() {
    let runs = json!([{ "kind": "text", "text": "000 000 000 000 000 000" }]);

    // baseline: no zone → two 100px lines
    let v = measure(runs.clone(), 100.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 12), (0, 12, 0, 23)]);

    // zone bottom 35 sits between line 2's probe top (LH = 18.3984) and
    // line 3's (2·LH = 36.7969): lines 1–2 intersect, line 3 doesn't
    let v = measure_floats(
        runs,
        100.0,
        json!([{ "leftMargin": 44.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 35.0 }]),
    )
    .unwrap();
    assert_eq!(
        spans(&v),
        vec![(0, 0, 0, 4), (0, 4, 0, 8), (0, 8, 0, 20), (0, 20, 0, 23)]
    );
    for i in [0, 1] {
        approx(
            v["lines"][i]["leftOffset"].as_f64().unwrap(),
            44.0,
            "covered line leftOffset",
        );
        approx(
            v["lines"][i]["width"].as_f64().unwrap(),
            3.0 * W0 + SP,
            "narrowed line width",
        );
        let mut expected: Vec<String> = BASE_LINE_KEYS.iter().map(|s| s.to_string()).collect();
        expected.push("leftOffset".to_string());
        expected.sort_unstable();
        assert_eq!(line_keys(&v, i), expected, "only leftOffset added");
    }
    for i in [2, 3] {
        assert_eq!(line_keys(&v, i), BASE_LINE_KEYS.to_vec(), "full-width line");
    }
    approx(
        v["lines"][2]["width"].as_f64().unwrap(),
        3.0 * (3.0 * W0 + SP),
        "line 3 regains full width",
    );
    approx(v["totalHeight"].as_f64().unwrap(), 4.0 * LH, "no skips");
}

// 30. right zone → rightOffset; zones on both sides → both offsets, width
// shrunk by their sum
#[test]
fn right_and_both_side_zones_emit_offsets() {
    let runs = json!([{ "kind": "text", "text": "000 000 000" }]);

    // zone bottom 17 < line 2's probe top 18.3984 → first line only
    let v = measure_floats(
        runs.clone(),
        100.0,
        json!([{ "leftMargin": 0.0, "rightMargin": 44.0, "topY": 0.0, "bottomY": 17.0 }]),
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 4), (0, 4, 0, 11)]);
    approx(
        v["lines"][0]["rightOffset"].as_f64().unwrap(),
        44.0,
        "rightOffset",
    );
    assert!(
        v["lines"][0].get("leftOffset").is_none(),
        "no leftOffset for a right-side zone"
    );

    // one zone per side: margins max independently, both fields emitted
    let v = measure_floats(
        runs,
        100.0,
        json!([
            { "leftMargin": 30.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 17.0 },
            { "leftMargin": 0.0, "rightMargin": 20.0, "topY": 0.0, "bottomY": 17.0 }
        ]),
    )
    .unwrap();
    assert_eq!(spans(&v)[0], (0, 0, 0, 4), "50px strip fits one word");
    approx(v["lines"][0]["leftOffset"].as_f64().unwrap(), 30.0, "left");
    approx(
        v["lines"][0]["rightOffset"].as_f64().unwrap(),
        20.0,
        "right",
    );
}

// 31. obstructed lines hop below the float: under MIN_WRAP_SEGMENT_WIDTH
// (24px) of room — a near-full-width margin, a margin wider than the whole
// line, or a fullWidthBlock band — the skip lands on the next line as
// floatSkipBefore, the line measures at full width below the zone, and
// totalHeight includes the gap
#[test]
fn obstructed_lines_skip_below_floats() {
    let runs = json!([{ "kind": "text", "text": "000" }]);

    // 100 − 80 = 20px < 24px → skip = zone bottom − 0 = 50
    for left_margin in [80.0, 150.0] {
        let v = measure_floats(
            runs.clone(),
            100.0,
            json!([{ "leftMargin": left_margin, "rightMargin": 0.0, "topY": 0.0, "bottomY": 50.0 }]),
        )
        .unwrap();
        approx(
            v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
            50.0,
            "skip to the zone bottom",
        );
        assert!(
            v["lines"][0].get("leftOffset").is_none(),
            "below the zone: full width (y = bottomY is exclusive)"
        );
        approx(
            v["lines"][0]["width"].as_f64().unwrap(),
            3.0 * W0,
            "full-width line below the zone",
        );
        approx(
            v["totalHeight"].as_f64().unwrap(),
            LH + 50.0,
            "totalHeight includes the skip",
        );
    }

    // topAndBottom band: full-width block → zero usable width → same hop
    let v = measure_floats(
        runs,
        100.0,
        json!([{ "leftMargin": 0.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 40.0,
                 "fullWidthBlock": true }]),
    )
    .unwrap();
    approx(
        v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
        40.0,
        "band skip",
    );
    assert!(
        v["lines"][0].get("segments").is_none(),
        "below the band no synthetic segment leaks out"
    );
}

// 32. a float's left margin shifts tab x with indent and hanging offset:
// grid coordinates move right by the offset, so the tab advance shrinks
#[test]
fn tab_content_x_includes_float_left_offset() {
    // indent.left 48px (720tw → implicit stop at the indent), hanging 24px
    // → first-line grid x starts at 48 − 24 = 24
    let block = json!({
        "kind": "paragraph",
        "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0" }],
        "attrs": { "indent": { "left": 48.0, "hanging": 24.0 } }
    });

    // baseline: contentX = 24 → tab spans to the 48px indent stop = 24px
    let v = measure_with(block.clone(), 200.0).unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        24.0 + W0,
        "no float: tab lands on the body edge",
    );

    // zone leftMargin 10 → contentX = 24 + 10 = 34 → tab shrinks to 14px
    let v = measure_block_floats(
        block,
        200.0,
        json!([{ "leftMargin": 10.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 17.0 }]),
        0.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        14.0 + W0,
        "leftOffset participates in the tab grid x",
    );
    approx(
        v["lines"][0]["leftOffset"].as_f64().unwrap(),
        10.0,
        "offset",
    );
}

// 33. first-line indent + list-marker inline width + zone compose: all
// three subtract from the first line's width (marker footprint = tab stop
// at 48px − markerStart 12px = 36px; see list-marker tests)
#[test]
fn zone_composes_with_marker_and_first_line_indent() {
    let block = json!({
        "kind": "paragraph",
        "runs": [{ "kind": "text", "text": "000 000 000" }],
        "attrs": {
            "listMarker": "1.",
            "indent": { "firstLine": 12.0 }
        }
    });

    // baseline: first line = 150 − 12 (firstLine) − 36 (marker) = 102 →
    // all three words fit (88.98px)
    let v = measure_with(block.clone(), 150.0).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 11)]);

    // zone leftMargin 40 → 62px: exactly two words fit (57.84px visible),
    // the third wraps to a full-width second line
    let v = measure_block_floats(
        block,
        150.0,
        json!([{ "leftMargin": 40.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 17.0 }]),
        0.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 8), (0, 8, 0, 11)]);
    approx(
        v["lines"][0]["leftOffset"].as_f64().unwrap(),
        40.0,
        "marker line still reports the float offset",
    );
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        2.0 * (3.0 * W0 + SP),
        "narrowed marker first line",
    );
}

// 34. a centered (segment-splitting) zone: the line fills against the strip
// sum and splits into TypesetRowSegments at the widest prefix fitting the
// first strip; a multi-run line needing two strips emits no segments
#[test]
fn centered_zone_splits_line_into_segments() {
    let zones = json!([{
        "leftMargin": 0.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 17.0,
        "segments": [
            { "leftOffset": 0.0, "availableWidth": 30.0 },
            { "leftOffset": 70.0, "availableWidth": 130.0 }
        ]
    }]);

    // "00000 00000" = 93.43px ≤ strip sum 160 → one line, split at the
    // 3-char prefix (26.70 ≤ 30 < 35.59)
    let v = measure_floats(
        json!([{ "kind": "text", "text": "00000 00000" }]),
        200.0,
        zones.clone(),
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 11)]);
    let segments = v["lines"][0]["segments"].as_array().unwrap();
    assert_eq!(segments.len(), 2);
    let seg_spans: Vec<(u64, u64, u64, u64)> = segments
        .iter()
        .map(|s| {
            (
                s["headRun"].as_u64().unwrap(),
                s["headChar"].as_u64().unwrap(),
                s["tailRun"].as_u64().unwrap(),
                s["tailChar"].as_u64().unwrap(),
            )
        })
        .collect();
    assert_eq!(seg_spans, vec![(0, 0, 0, 3), (0, 3, 0, 11)]);
    approx(
        segments[0]["leftOffset"].as_f64().unwrap(),
        0.0,
        "strip 1 x",
    );
    approx(
        segments[0]["availableWidth"].as_f64().unwrap(),
        30.0,
        "strip 1 room",
    );
    approx(
        segments[0]["width"].as_f64().unwrap(),
        3.0 * W0,
        "strip 1 text",
    );
    approx(
        segments[1]["leftOffset"].as_f64().unwrap(),
        70.0,
        "strip 2 x",
    );
    approx(
        segments[1]["width"].as_f64().unwrap(),
        7.0 * W0 + SP,
        "strip 2 text",
    );
    // Segment fields use the camelCase contract.
    let mut keys: Vec<&str> = segments[0]
        .as_object()
        .unwrap()
        .keys()
        .map(String::as_str)
        .collect();
    keys.sort_unstable();
    assert_eq!(
        keys,
        vec![
            "availableWidth",
            "headChar",
            "headRun",
            "leftOffset",
            "tailChar",
            "tailRun",
            "width"
        ]
    );

    // a line fitting the first strip: one segment covering the whole line
    let v = measure_floats(
        json!([{ "kind": "text", "text": "00" }]),
        200.0,
        zones.clone(),
    )
    .unwrap();
    let segments = v["lines"][0]["segments"].as_array().unwrap();
    assert_eq!(segments.len(), 1);
    approx(
        segments[0]["width"].as_f64().unwrap(),
        2.0 * W0,
        "whole line in strip 1",
    );
    approx(
        segments[0]["availableWidth"].as_f64().unwrap(),
        30.0,
        "strip 1 room",
    );

    // A multi-run line needing a split omits segments.
    let v = measure_floats(
        json!([
            { "kind": "text", "text": "00000" },
            { "kind": "text", "text": "0" }
        ]),
        200.0,
        zones,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 1, 1)]);
    assert_eq!(
        line_keys(&v, 0),
        BASE_LINE_KEYS.to_vec(),
        "bail emits nothing"
    );
}

#[test]
fn near_edge_tab_keeps_interior_stop_alignment_in_float_segments() {
    let v = measure_block_floats(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "text", "text": "00" },
                { "kind": "tab" },
                { "kind": "field", "fallback": "9" }
            ],
            "attrs": { "tabs": [{ "val": "decimal", "pos": 7510 }, { "val": "right", "pos": 9000 }] }
        }),
        600.0,
        json!([{
            "leftMargin": 0.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 16.0,
            "segments": [
                { "leftOffset": 0.0, "availableWidth": 200.0 },
                { "leftOffset": 300.0, "availableWidth": 300.0 }
            ]
        }]),
        0.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 2), (1, 0, 4, 1)]);
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        2.0 * W0,
        "text before the decimal tab",
    );
    approx(
        v["lines"][1]["width"].as_f64().unwrap(),
        600.0,
        "field reaches the right stop",
    );
}

#[test]
fn near_edge_decimal_tab_wraps_past_float_exclusions() {
    let block = json!({
        "kind": "paragraph",
        "runs": [
            { "kind": "text", "text": "00" },
            { "kind": "tab" },
            { "kind": "text", "text": "00" }
        ],
        "attrs": { "tabs": [{ "val": "decimal", "pos": 7510 }] }
    });
    for zone in [
        json!({
            "leftMargin": 0.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 16.0,
            "segments": [
                { "leftOffset": 0.0, "availableWidth": 200.0 },
                { "leftOffset": 300.0, "availableWidth": 300.0 }
            ]
        }),
        json!({ "leftMargin": 0.0, "rightMargin": 100.0, "topY": 0.0, "bottomY": 16.0 }),
    ] {
        let v = measure_block_floats(block.clone(), 600.0, json!([zone]), 0.0).unwrap();
        assert_eq!(spans(&v), vec![(0, 0, 0, 2), (1, 0, 2, 2)]);
        approx(
            v["lines"][0]["width"].as_f64().unwrap(),
            2.0 * W0,
            "only the text before the decimal tab fits on the first line",
        );
    }
}

// 35. paragraphYOffset shifts the paragraph within the zones' space: the
// same zone misses the paragraph at offset 0 and covers its first line at
// offset 30
#[test]
fn paragraph_y_offset_shifts_zone_intersection() {
    let runs = json!([{ "kind": "text", "text": "000 000" }]);
    let zones = json!([{ "leftMargin": 50.0, "rightMargin": 0.0, "topY": 30.0, "bottomY": 47.0 }]);

    // offset 0: line probe [0, 16) misses [30, 47) → single full line
    let v = measure_floats(runs.clone(), 100.0, zones.clone()).unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 7)]);
    assert!(v["lines"][0].get("leftOffset").is_none());

    // offset 30: probe [30, 46) intersects → 50px strip fits only the first
    // word (57.84 > 50.5); line 2's probe top 30 + LH = 48.4 clears the zone
    let v = measure_block_floats(
        json!({ "kind": "paragraph", "runs": runs }),
        100.0,
        zones,
        30.0,
    )
    .unwrap();
    assert_eq!(spans(&v), vec![(0, 0, 0, 4), (0, 4, 0, 7)]);
    approx(
        v["lines"][0]["leftOffset"].as_f64().unwrap(),
        50.0,
        "offset hit",
    );
    assert!(v["lines"][1].get("leftOffset").is_none(), "line 2 clears");
}

// 36. security clamps on the float context: bounded zone/segment counts and
// sane finite ranges, refused as UNSUPPORTED (host falls back per block)
#[test]
fn float_zone_input_validation() {
    let runs = json!([{ "kind": "text", "text": "0" }]);
    let zone = |left: f64, top: f64, bottom: f64| json!({ "leftMargin": left, "rightMargin": 0.0, "topY": top, "bottomY": bottom });

    // > 200 zones
    let many: Vec<Value> = (0..201).map(|_| zone(10.0, 0.0, 10.0)).collect();
    let err = measure_floats(runs.clone(), 100.0, json!(many)).unwrap_err();
    assert!(err.starts_with("UNSUPPORTED"), "zone count: {err:?}");

    // absurd margin / Y magnitude
    for bad in [
        json!([zone(200_000.0, 0.0, 10.0)]),
        json!([zone(10.0, 0.0, 1.0e10)]),
    ] {
        let err = measure_floats(runs.clone(), 100.0, bad).unwrap_err();
        assert!(err.starts_with("UNSUPPORTED"), "range: {err:?}");
    }

    // absurd paragraphYOffset
    let err = measure_block_floats(
        json!({ "kind": "paragraph", "runs": runs.clone() }),
        100.0,
        json!([zone(10.0, 0.0, 10.0)]),
        1.0e10,
    )
    .unwrap_err();
    assert!(err.starts_with("UNSUPPORTED"), "offset: {err:?}");

    // > 100 segments in one zone
    let segments: Vec<Value> = (0..101)
        .map(|i| json!({ "leftOffset": i as f64, "availableWidth": 1.0 }))
        .collect();
    let err = measure_floats(
        runs,
        100.0,
        json!([{ "leftMargin": 0.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 10.0,
                 "segments": segments }]),
    )
    .unwrap_err();
    assert!(err.starts_with("UNSUPPORTED"), "segment count: {err:?}");
}

// ---- 15. font slot routing --------------------------------------------------

const CALADEA: &[u8] = include_bytes!("../../../packages/fonts/assets/Caladea-Regular.ttf");

/// Each `w:rFonts` slot must resolve through its own family: ASCII, high-ANSI,
/// East Asian and complex-script characters each pick the slot they belong to
/// and no other. Swapping one slot's family to a face with different metrics
/// must change the measurement of exactly the characters that slot owns —
/// texts that mix slots pin that a run never reuses one slot's face for
/// another's characters.
#[test]
fn each_font_slot_resolves_through_its_own_family() {
    const SLOTS: [&str; 4] = ["ascii", "hAnsi", "eastAsia", "cs"];
    // Text, and which slots its characters belong to, in SLOTS order.
    const CASES: [(&str, [bool; 4]); 10] = [
        ("A", [true, false, false, false]),
        ("é", [false, true, false, false]),
        ("日", [false, false, true, false]),
        ("א", [false, false, false, true]),
        ("Aé", [true, true, false, false]),
        ("A日", [true, false, true, false]),
        ("Aא", [true, false, false, true]),
        ("é日", [false, true, true, false]),
        ("éא", [false, true, false, true]),
        ("Aé日א", [true, true, true, true]),
    ];

    let mut store = FontStore::new();
    store.register(FIXTURE.to_vec()).expect("base registers");
    store.register(CALADEA.to_vec()).expect("alt registers");

    // `pad` runs the same matrix with chains too long for a run to keep, so a
    // rebuilt-per-character chain must route exactly like a kept one.
    let measure_slots = |text: &str, alt: Option<usize>, pad: (usize, usize)| -> String {
        let slots: serde_json::Map<String, Value> = SLOTS
            .iter()
            .enumerate()
            .map(|(i, name)| {
                let family = if Some(i) == alt { "alt" } else { "base" };
                ((*name).to_string(), json!(family))
            })
            .collect();
        let chain = |head: usize, pad: usize| {
            let mut ids = vec![head];
            ids.resize(1 + pad, head);
            ids
        };
        let input = json!({
            "block": { "kind": "paragraph", "runs": [
                { "kind": "text", "text": text, "fontSlots": Value::Object(slots) }
            ] },
            "maxWidth": 500.0,
            "fontChains": { "base|0|0": chain(0, pad.0), "alt|0|0": chain(1, pad.1) },
            "defaults": { "fontSize": 12.0, "fontFamily": "base" }
        });
        measure_paragraph_json(&store, &input.to_string()).expect("measures")
    };

    // Both short, both oversized, and each mixed with the other, so a run can
    // hold a kept chain for one slot and a rebuilt one for another.
    for pad in [(0usize, 0usize), (200, 200), (0, 200), (200, 0)] {
        for (text, used) in CASES {
            let baseline = measure_slots(text, None, pad);
            assert_eq!(
                baseline,
                measure_slots(text, None, (0, 0)),
                "{text:?} must measure the same with a padded chain"
            );
            for (probe, is_used) in used.iter().enumerate() {
                let swapped = measure_slots(text, Some(probe), pad);
                if *is_used {
                    assert_ne!(
                        baseline, swapped,
                        "{text:?} must measure through the {} slot (pad {pad:?})",
                        SLOTS[probe]
                    );
                } else {
                    assert_eq!(
                        baseline, swapped,
                        "{text:?} must ignore the {} slot (pad {pad:?})",
                        SLOTS[probe]
                    );
                }
            }
        }
    }
}

/// `w:hint="eastAsia"` moves ambiguous high-ANSI characters to the East Asian
/// slot; ASCII and complex-script characters stay where they are.
#[test]
fn east_asia_hint_moves_only_ambiguous_characters() {
    let mut store = FontStore::new();
    store.register(FIXTURE.to_vec()).expect("base registers");
    store.register(CALADEA.to_vec()).expect("alt registers");

    let measure_hinted = |text: &str, hint: &str| -> String {
        let input = json!({
            "block": { "kind": "paragraph", "runs": [{
                "kind": "text", "text": text,
                "fontSlots": { "ascii": "base", "hAnsi": "base", "eastAsia": "alt",
                               "cs": "base", "hint": hint }
            }] },
            "maxWidth": 500.0,
            "fontChains": { "base|0|0": [0], "alt|0|0": [1] },
            "defaults": { "fontSize": 12.0, "fontFamily": "base" }
        });
        measure_paragraph_json(&store, &input.to_string()).expect("measures")
    };

    assert_ne!(
        measure_hinted("é", "default"),
        measure_hinted("é", "eastAsia"),
        "an ambiguous high-ANSI character follows the hint"
    );
    assert_eq!(
        measure_hinted("A", "default"),
        measure_hinted("A", "eastAsia"),
        "ASCII stays in the ASCII slot"
    );
    assert_eq!(
        measure_hinted("א", "default"),
        measure_hinted("א", "eastAsia"),
        "complex script stays in the CS slot"
    );
}

/// A script slot whose family has no chain, because its text arrived after
/// the fonts were collected, measures with the run's own family.
#[test]
fn script_slot_without_a_chain_measures_with_the_run_family() {
    let mut store = FontStore::new();
    store.register(FIXTURE.to_vec()).expect("base registers");
    let measure = |text: &str, slots: Value, complex_script: bool, chains: Value| {
        let input = json!({
            "block": { "kind": "paragraph", "runs": [{
                "kind": "text", "text": text, "fontSlots": slots,
                "complexScript": complex_script, "bold": true, "boldCs": false, "italicCs": true
            }] },
            "maxWidth": 500.0,
            "fontChains": chains,
            "defaults": { "fontSize": 12.0, "fontFamily": "base" }
        });
        measure_paragraph_json(&store, &input.to_string()).expect("measures")
    };
    let named = json!({ "hAnsi": "base", "eastAsia": "SimSun", "cs": "Traditional Arabic" });
    let plain = json!({ "hAnsi": "base" });
    // Only the run's own style was collected, as for a tab-formatted run.
    let collected = json!({ "base|1|0": [0] });
    let all = json!({ "base|0|0": [0], "base|1|0": [0], "base|0|1": [0], "base|1|1": [0] });
    for (text, complex_script) in [("日", false), ("א", false), ("A", true)] {
        assert_eq!(
            measure(text, named.clone(), complex_script, collected.clone()),
            measure(text, plain.clone(), complex_script, all.clone()),
            "{text:?}"
        );
    }
}

/// A chain longer than a run keeps resolved is rebuilt per character; it must
/// still measure exactly as the short chain it resolves to.
#[test]
fn an_oversized_fallback_chain_measures_like_its_head() {
    let mut store = FontStore::new();
    store.register(FIXTURE.to_vec()).expect("base registers");
    store.register(CALADEA.to_vec()).expect("alt registers");

    let measure_chain = |ids: Vec<usize>| -> String {
        let input = json!({
            "block": { "kind": "paragraph", "runs": [
                { "kind": "text", "text": "Aé日א mixed slots twice Aé日א", "fontFamily": "fam",
                  "fontSlots": { "ascii": "fam", "hAnsi": "fam", "eastAsia": "fam", "cs": "fam" } }
            ] },
            "maxWidth": 500.0,
            "fontChains": { "fam|0|0": ids },
            "defaults": { "fontSize": 12.0, "fontFamily": "fam" }
        });
        measure_paragraph_json(&store, &input.to_string()).expect("measures")
    };

    let short = measure_chain(vec![0, 1]);
    for len in [65usize, 200, 1000] {
        let mut ids = vec![0, 1];
        ids.resize(len, 1);
        assert_eq!(short, measure_chain(ids), "chain of {len} ids");
    }
}

// 37. document-grid snap-to-grid (w:docGrid §17.6.5, w:snapToGrid §17.3.1/2)
//
// At 12pt the single-spacing line is LH = 18.3984375px; a 360-twips grid
// pitch is 24px, so an active grid snaps the content box to 24. Only an
// activating grid type reaches measurement (the host withholds the pitch
// for `default` or a bare linePitch), and either opt-out disables the snap.

/// A grid-active section snaps the content box up to the next pitch
/// multiple.
#[test]
fn grid_active_section_snaps_line_height_up() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": { "docGridPitchPx": 24.0 }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        24.0,
        "snapped lineHeight",
    );
    approx(
        v["totalHeight"].as_f64().unwrap(),
        24.0,
        "snapped totalHeight",
    );
    approx(v["lines"][0]["descent"].as_f64().unwrap(), DESC, "descent");
}

#[test]
fn sub_single_grid_spacing_centers_the_baseline_without_compressing_descent() {
    let pitch = 24.0;
    let multiplier = 192.0 / 240.0;
    let height = pitch * multiplier;
    let shift = ((pitch - LH) / 2.0).min(height - LH);
    for runs in [json!([{ "kind": "text", "text": "gy" }]), json!([])] {
        let v = measure_with(
            json!({
                "kind": "paragraph",
                "runs": runs,
                "attrs": {
                    "docGridPitchPx": pitch,
                    "spacing": { "line": multiplier, "lineUnit": "multiplier", "lineRule": "auto" }
                }
            }),
            200.0,
        )
        .unwrap();
        let line = &v["lines"][0];
        approx(line["lineHeight"].as_f64().unwrap(), height, "line height");
        approx(line["descent"].as_f64().unwrap(), DESC, "descent");
        approx(line["ascent"].as_f64().unwrap(), ASC + shift, "baseline");
    }
}

#[test]
fn grid_centers_inline_math_after_growing_the_line_box() {
    let pitch = 24.0;
    let math_height = 32.0;
    let math_depth = 10.0;
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [
                { "kind": "text", "text": "0" },
                { "kind": "image", "width": 30.0, "height": math_height, "baselineDepth": math_depth }
            ],
            "attrs": {
                "docGridPitchPx": pitch,
                "spacing": { "line": 1.0, "lineUnit": "multiplier", "lineRule": "auto" }
            }
        }),
        200.0,
    )
    .unwrap();
    let lines = v["lines"].as_array().unwrap();
    assert_eq!(lines.len(), 1);
    let line = &lines[0];
    let snapped_height = 2.0 * pitch;
    let math_ascent = math_height - math_depth;
    let shift = (snapped_height - math_height) / 2.0;
    approx(
        line["lineHeight"].as_f64().unwrap(),
        snapped_height,
        "two grid rows",
    );
    approx(
        line["ascent"].as_f64().unwrap(),
        math_ascent + shift,
        "centered baseline",
    );
    approx(line["descent"].as_f64().unwrap(), math_depth, "math depth");
}

/// A content box past one row takes the next whole row: at 24pt the content
/// line is 2×LH = 36.796875px, which a 24px pitch rounds up to two rows.
#[test]
fn grid_rounds_a_tall_content_box_up_to_two_rows() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0", "fontSize": 24.0 }],
            "attrs": { "docGridPitchPx": 24.0 }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        48.0,
        "two grid rows",
    );
}

/// The `auto` multiple scales the snapped row, not the natural height: a
/// 1.5-spaced line on a one-row grid is 1.5 rows tall, not two. This is the
/// rule Word's own rasters of a `linesAndChars` thesis grid show.
#[test]
fn grid_multiple_spacing_scales_the_snapped_row() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": {
                "docGridPitchPx": 24.0,
                "spacing": { "line": 1.5, "lineUnit": "multiplier" }
            }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        36.0,
        "1.5 grid rows",
    );
}

/// An `exact` rule pins the box, so the grid never touches it.
#[test]
fn grid_does_not_snap_an_exact_rule() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": {
                "docGridPitchPx": 24.0,
                "spacing": { "line": 20.0, "lineRule": "exact" }
            }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        20.0,
        "exact lineHeight",
    );
}

#[test]
fn line_grid_snaps_before_applying_minima_and_bounds_auto_multiples() {
    let mut store = store();
    let gothic = store
        .register_named_substitute(FontId::from_u32(0), "Yu Gothic")
        .unwrap();
    let font = store
        .register_substitute(
            FontId::from_u32(0),
            ooxml_text::RequestedLineMetrics {
                units_per_em: 2048,
                hhea_ascender: 2048,
                hhea_descender: -588,
                hhea_line_gap: 0,
                east_asian: true,
                advance_scale: 1.0,
            },
        )
        .unwrap();
    for runs in [
        json!([{"kind": "text", "text": "A"}]),
        json!([{"kind": "text", "text": " "}, {"kind": "text", "text": "A"}]),
    ] {
        let height = |face: FontId, size: f64, rule: &str, line: f64, pitch, snap: bool| {
            let unit = if rule == "auto" { "multiplier" } else { "px" };
            let input = serde_json::from_value(json!({
                "block": {"kind": "paragraph", "runs": runs, "attrs": {
                    "docGridPitchPx": pitch, "snapToGrid": snap,
                    "spacing": {"lineRule": rule, "lineUnit": unit, "line": line}
                }},
                "maxWidth": 200.0,
                "fontChains": {"fixture|0|0": [face.to_u32()]},
                "defaults": {"fontFamily": "Fixture", "fontSize": size}
            }))
            .unwrap();
            let extent = measure_paragraph(&store, &input).unwrap();
            assert_eq!(extent.total_height, extent.lines[0].line_height);
            f64::from(extent.total_height) * 0.75
        };
        let grid = |size, rule, line| height(font, size, rule, line, Some(24.0), true);
        let minimum = 280.0 / 15.0;
        for size in [10.5, 12.0] {
            approx(
                height(gothic, size, "atLeast", minimum, Some(24.0), true),
                18.0,
                "Yu Gothic",
            );
        }
        approx(grid(12.0, "atLeast", minimum), 36.0, "two pitches");
        approx(grid(10.5, "atLeast", minimum), 18.0, "one pitch");
        approx(grid(12.0, "atLeast", 24.0), 36.0, "minimum equals pitch");
        assert_eq!(grid(10.5, "atLeast", 30.0), 22.5);
        for (natural, minimum, expected) in [
            (13.5, 12.0, 14.3),
            (13.5, 15.0, 15.0),
            (13.5, 16.75, 16.75),
            (13.5, 28.0, 28.0),
            (13.5, 30.0, 30.0),
            (15.5, 12.0, 28.6),
            (15.5, 20.0, 28.6),
            (15.5, 28.0, 28.6),
            (15.5, 30.0, 30.0),
            (17.5, 28.0, 28.6),
        ] {
            let size = natural * 2048.0 / (1.3 * 2636.0);
            let pitch = Some(14.3 / 0.75);
            let unsnapped = height(font, size, "atLeast", 0.0, pitch, true);
            approx(unsnapped, natural, "natural");
            let actual = height(font, size, "atLeast", minimum / 0.75, pitch, true);
            approx(actual, expected, "14.3 pt grid");
        }
        for (multiple, short) in [(1.15, 20.7), (1.5, 27.0), (2.0, 36.0)] {
            approx(grid(10.5, "auto", multiple), short, "short auto");
            approx(grid(12.0, "auto", multiple), 36.0, "tall auto");
        }
        approx(grid(12.0, "auto", 2.5), 90.0, "multiple exceeds two rows");
        let natural = 12.0 * 1.3 * 2636.0 / 2048.0;
        approx(grid(12.0, "atLeast", 0.0), natural, "zero minimum");
        approx(grid(12.0, "exact", 20.0), 15.0, "exact");
        approx(grid(12.0, "auto", 1.0), 36.0, "single");
        approx(grid(12.0, "auto", 0.75), 27.0, "sub-single");
        let controls = [("atLeast", minimum, natural), ("auto", 1.5, natural * 1.5)];
        for (rule, line, expected) in controls {
            let ungridded = height(font, 12.0, rule, line, None, true);
            approx(ungridded, expected, "no grid");
            assert_eq!(height(font, 12.0, rule, line, Some(24.0), false), ungridded);
        }
    }
}

#[test]
fn line_grid_respects_run_opt_outs() {
    for (rule, line, unit, expected) in [
        ("atLeast", 10.0, "px", 2.0 * LH),
        ("auto", 1.5, "multiplier", 3.0 * LH),
    ] {
        let value = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [{"kind": "text", "text": "A", "fontSize": 24, "snapToGrid": false}],
                "attrs": {"docGridPitchPx": 24, "snapToGrid": true,
                    "spacing": {"lineRule": rule, "lineUnit": unit, "line": line}}
            }),
            200.0,
        )
        .unwrap();
        approx(value["totalHeight"].as_f64().unwrap(), expected, rule);
    }
}

#[test]
fn grid_at_least_keeps_inline_image_growth_unsnapped() {
    for height in [21, 50] {
        let measure = |snap| {
            measure_with(
                json!({
                    "kind": "paragraph",
                    "runs": [
                        {"kind": "text", "text": "A"},
                        {"kind": "image", "width": 10, "height": height}
                    ],
                    "attrs": {"docGridPitchPx": 24, "snapToGrid": snap,
                        "spacing": {"lineRule": "atLeast", "line": 10}}
                }),
                200.0,
            )
            .unwrap()
        };
        assert_eq!(measure(true), measure(false));
    }
}

#[test]
fn grid_image_only_line_keeps_auto_spacing_added_to_the_mark() {
    let value = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{"kind": "image", "width": 10, "height": 50}],
            "attrs": {"docGridPitchPx": 12,
                "spacing": {"lineRule": "auto", "lineUnit": "multiplier", "line": 1.5}}
        }),
        200.0,
    )
    .unwrap();
    let line = &value["lines"][0];
    assert_eq!(line["ascent"], 50.0);
    assert_eq!(line["descent"], 0.0);
    assert_eq!(line["lineHeight"], 72.0);
}

#[test]
fn grid_math_growth_keeps_the_original_spacing_and_baseline() {
    for (spacing, height, ascent) in [
        (json!({"lineRule": "atLeast", "line": 10}), 32.0, 22.0),
        (json!({"lineUnit": "multiplier", "line": 1.5}), 72.0, 30.0),
    ] {
        let value = measure_with(
            json!({
                "kind": "paragraph",
                "runs": [
                    {"kind": "text", "text": "A"},
                    {"kind": "image", "width": 10, "height": 32, "baselineDepth": 10}
                ],
                "attrs": {"docGridPitchPx": 24, "spacing": spacing}
            }),
            200.0,
        )
        .unwrap();
        let line = &value["lines"][0];
        assert_eq!(line["lineHeight"], height);
        assert_eq!(line["ascent"], ascent);
        assert_eq!(line["descent"], 10.0);
    }
}

#[test]
fn grid_at_least_keeps_the_marker_raise_and_following_lines() {
    let measure = |snap| {
        let attrs = json!({
            "listMarker": "•", "listMarkerFontFamily": "Symbol", "listMarkerFontSize": 12,
            "docGridPitchPx": 24, "snapToGrid": snap,
            "spacing": {"lineRule": "atLeast", "line": 12}
        });
        let body = ("Arial", 10.0);
        let (_, marked) = measure_marker_pair(body, attrs.clone());
        let (_, empty) = measure_marker_pair_with_runs(body, attrs, json!([]));
        (marked, empty)
    };
    assert_eq!(measure(true), measure(false));
}

#[test]
fn grid_run_opt_out_restores_spacing_for_the_whole_paragraph() {
    for (runs, auto_heights) in [
        (
            json!([
                {"kind": "text", "text": "A"},
                {"kind": "lineBreak"},
                {"kind": "text", "text": "B", "snapToGrid": false}
            ]),
            vec![36.0, LH * 1.5],
        ),
        (
            json!([
                {"kind": "text", "text": "", "snapToGrid": false},
                {"kind": "text", "text": "A"}
            ]),
            vec![36.0],
        ),
        (
            json!([{"kind": "text", "text": " ", "snapToGrid": false}]),
            vec![36.0],
        ),
    ] {
        let measure = |snap, spacing: Value| {
            measure_with(
                json!({
                    "kind": "paragraph", "runs": runs,
                    "attrs": {"docGridPitchPx": 12, "snapToGrid": snap, "spacing": spacing}
                }),
                200.0,
            )
            .unwrap()
        };
        let minimum = json!({"lineRule": "atLeast", "line": 10});
        assert_eq!(measure(true, minimum.clone()), measure(false, minimum));
        let auto = measure(true, json!({"lineUnit": "multiplier", "line": 1.5}));
        let lines = auto["lines"].as_array().unwrap();
        assert_eq!(lines.len(), auto_heights.len());
        for (line, height) in lines.iter().zip(auto_heights) {
            approx(line["lineHeight"].as_f64().unwrap(), height, "auto height");
        }
    }
}

#[test]
fn grid_adjust_line_height_in_table_keeps_cell_spacing() {
    for runs in [json!([{"kind": "text", "text": "A"}]), json!([])] {
        let measure = |snap, spacing: Value| {
            measure_in_table_cell(json!({
                "kind": "paragraph", "runs": runs, "attrs": {
                    "docGridPitchPx": 12, "snapToGrid": snap, "spacing": spacing
                }
            }))
        };
        let minimum = json!({"lineRule": "atLeast", "line": 10});
        assert_eq!(measure(true, minimum.clone()), measure(false, minimum));
        let auto = measure(true, json!({"lineUnit": "multiplier", "line": 1.5}));
        assert_eq!(auto.total_height, 36.0);
        assert_eq!(auto.lines[0].ascent, (ASC + (24.0 - LH) / 2.0) as f32);
    }
}

#[test]
fn grid_soft_break_after_an_image_probes_the_float_at_text_height() {
    let measure = |snap, pitch, size| {
        measure_block_floats(
            json!({
                "kind": "paragraph",
                "runs": [
                    {"kind": "image", "width": 10, "height": 50},
                    {"kind": "lineBreak"},
                    {"kind": "text", "text": "A", "fontSize": size}
                ],
                "attrs": {"docGridPitchPx": pitch, "snapToGrid": snap,
                    "spacing": {"lineRule": "atLeast", "line": 10}}
            }),
            200.0,
            json!([{"leftMargin": 44, "rightMargin": 0, "topY": 0, "bottomY": 21}]),
            0.0,
        )
        .unwrap()
    };
    let grid = measure(true, 2.0 * LH, 24.0);
    assert_eq!(grid, measure(false, 2.0 * LH, 24.0));
    assert_eq!(grid["lines"][1]["leftOffset"], 44.0);
    let short = measure(true, 24.0, 12.0);
    assert_eq!(short["lines"][1]["leftOffset"], 44.0);
    assert_eq!(short, measure(false, 24.0, 12.0));
}

#[test]
fn grid_float_zones_keep_original_spacing_even_beyond_the_zone() {
    let measure = |snap, spacing: Value| {
        measure_block_floats(
            json!({
                "kind": "paragraph",
                "runs": [
                    {"kind": "text", "text": "A"},
                    {"kind": "lineBreak"},
                    {"kind": "text", "text": "B"}
                ],
                "attrs": {"docGridPitchPx": 12, "snapToGrid": snap, "spacing": spacing}
            }),
            200.0,
            json!([{"leftMargin": 44, "rightMargin": 0, "topY": 0, "bottomY": 12}]),
            0.0,
        )
        .unwrap()
    };
    let minimum = json!({"lineRule": "atLeast", "line": 10});
    assert_eq!(measure(true, minimum.clone()), measure(false, minimum));
    let auto = measure(true, json!({"lineUnit": "multiplier", "line": 1.5}));
    assert_eq!(auto["lines"][0]["lineHeight"], 36.0);
    assert_eq!(auto["lines"][1]["lineHeight"], 36.0);
}

#[test]
fn grid_lines_without_visible_text_keep_original_spacing() {
    for runs in [
        json!([]),
        json!([{"kind": "text", "text": " "}]),
        json!([{"kind": "text", "text": " "}, {"kind": "text", "text": " "}]),
        json!([{"kind": "field", "fallback": "A"}]),
        json!([{"kind": "horizontalRule", "width": 100, "fallback": "\u{200b}"}]),
    ] {
        let measure = |snap, spacing: Value| {
            measure_with(
                json!({
                    "kind": "paragraph", "runs": runs,
                    "attrs": {"docGridPitchPx": 12, "snapToGrid": snap, "spacing": spacing}
                }),
                200.0,
            )
            .unwrap()
        };
        let minimum = json!({"lineRule": "atLeast", "line": 10});
        assert_eq!(measure(true, minimum.clone()), measure(false, minimum));
        let auto = measure(true, json!({"lineUnit": "multiplier", "line": 1.5}));
        assert_eq!(auto["totalHeight"], 36.0);
    }
}

#[test]
fn grid_at_least_uses_the_single_spaced_box_with_tall_trailing_spaces() {
    let measure = |spacing: Value| {
        measure_with(
            json!({
                "kind": "paragraph",
                "runs": [
                    {"kind": "text", "text": "A"},
                    {"kind": "text", "text": " ", "fontSize": 20}
                ],
                "attrs": {"docGridPitchPx": 24, "spacing": spacing}
            }),
            200.0,
        )
        .unwrap()
    };
    let single = measure(json!({"lineUnit": "multiplier", "line": 1.0}));
    assert_eq!(single["totalHeight"], 24.0);
    assert_eq!(measure(json!({"lineRule": "atLeast", "line": 10})), single);
}

#[test]
fn grid_does_not_round_up_the_at_least_minimum() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": {
                "docGridPitchPx": 24.0,
                "spacing": { "line": 30.0, "lineRule": "atLeast" }
            }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        30.0,
        "atLeast lineHeight",
    );
}

/// A `default`-type grid never reaches measurement (the host passes no
/// pitch), so the line keeps its ruled height.
#[test]
fn default_type_grid_does_not_snap() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }]
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "unsnapped lineHeight",
    );
}

/// A paragraph-level opt-out (`w:snapToGrid` on pPr) disables the snap.
#[test]
fn paragraph_opt_out_does_not_snap() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0" }],
            "attrs": { "docGridPitchPx": 24.0, "snapToGrid": false }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "opt-out lineHeight",
    );
}

/// A run-level opt-out (`w:snapToGrid` on rPr) disables the snap for lines
/// containing that run.
#[test]
fn run_opt_out_does_not_snap() {
    let v = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0", "snapToGrid": false }],
            "attrs": { "docGridPitchPx": 24.0 }
        }),
        200.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["lineHeight"].as_f64().unwrap(),
        LH,
        "opt-out lineHeight",
    );
}

// 38. a `fullWidthBlock` band the per-line probe misses: it estimates with the
// default font size (16px at 12pt), short of the real box (LH = 18.398px), so
// the line is re-tested against bands once it closes.

/// A band the estimate clears but the real box reaches still moves the line.
#[test]
fn a_band_below_the_probe_estimate_still_moves_the_closed_line() {
    let v = measure_floats(
        json!([{ "kind": "text", "text": "000" }]),
        100.0,
        json!([{ "leftMargin": 0.0, "rightMargin": 0.0, "topY": 17.0, "bottomY": 18.0,
                 "fullWidthBlock": true }]),
    )
    .unwrap();
    approx(
        v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
        18.0,
        "late hop to the band bottom",
    );
    approx(
        v["lines"][0]["width"].as_f64().unwrap(),
        3.0 * W0,
        "full-width line below the band",
    );
    approx(
        v["totalHeight"].as_f64().unwrap(),
        LH + 18.0,
        "totalHeight includes the late skip",
    );
}

/// An empty paragraph has no width to narrow, so a band moves it outright.
#[test]
fn an_empty_paragraph_drops_below_a_band() {
    let v = measure_block_floats(
        json!({ "kind": "paragraph", "runs": [] }),
        100.0,
        json!([{ "leftMargin": 0.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 12.0,
                 "fullWidthBlock": true }]),
        0.0,
    )
    .unwrap();
    approx(
        v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
        12.0,
        "empty paragraph hop",
    );
    approx(
        v["totalHeight"].as_f64().unwrap(),
        v["lines"][0]["lineHeight"].as_f64().unwrap() + 12.0,
        "totalHeight includes the hop",
    );
}

/// A narrowed line moves too, taking the room it lands in.
#[test]
fn a_narrowed_line_moves_below_a_band_and_takes_the_new_room() {
    let v = measure_floats(
        json!([{ "kind": "text", "text": "000" }]),
        100.0,
        json!([
            { "leftMargin": 40.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 5.0 },
            { "leftMargin": 0.0, "rightMargin": 0.0, "topY": 17.0, "bottomY": 18.0,
              "fullWidthBlock": true }
        ]),
    )
    .unwrap();
    approx(
        v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
        18.0,
        "narrowed line still hops",
    );
    assert!(
        v["lines"][0].get("leftOffset").is_none(),
        "below the float it takes the full width"
    );
}

/// A float outliving the band keeps narrowing the line it pushed down.
#[test]
fn a_line_pushed_below_a_band_keeps_a_float_that_outlives_it() {
    let v = measure_floats(
        json!([{ "kind": "text", "text": "000" }]),
        100.0,
        json!([
            { "leftMargin": 40.0, "rightMargin": 0.0, "topY": 0.0, "bottomY": 60.0 },
            { "leftMargin": 0.0, "rightMargin": 0.0, "topY": 17.0, "bottomY": 18.0,
              "fullWidthBlock": true }
        ]),
    )
    .unwrap();
    approx(
        v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
        18.0,
        "hops",
    );
    approx(
        v["lines"][0]["leftOffset"].as_f64().unwrap(),
        40.0,
        "still narrowed below the band",
    );
}

/// Narrower room below leaves the line where it is: its fill would overflow.
#[test]
fn a_band_is_left_alone_when_the_room_below_is_narrower() {
    let v = measure_floats(
        json!([{ "kind": "text", "text": "000" }]),
        100.0,
        json!([
            { "leftMargin": 0.0, "rightMargin": 0.0, "topY": 17.0, "bottomY": 18.0,
              "fullWidthBlock": true },
            { "leftMargin": 90.0, "rightMargin": 0.0, "topY": 18.0, "bottomY": 60.0 }
        ]),
    )
    .unwrap();
    assert!(
        v["lines"][0].get("floatSkipBefore").is_none(),
        "declines the hop"
    );
}

/// An image grows the line past its text height; the band test uses that box.
#[test]
fn an_image_grown_line_clears_a_band_inside_its_growth() {
    let v = measure_floats(
        json!([{ "kind": "image", "width": 20.0, "height": 40.0 }]),
        100.0,
        json!([{ "leftMargin": 0.0, "rightMargin": 0.0, "topY": 25.0, "bottomY": 30.0,
                 "fullWidthBlock": true }]),
    )
    .unwrap();
    approx(
        v["lines"][0]["floatSkipBefore"].as_f64().unwrap(),
        30.0,
        "the image box reaches the band",
    );
}

// ---------------------------------------------------------------------------
// East Asian auto-spacing (w:autoSpaceDE / w:autoSpaceDN)
// ---------------------------------------------------------------------------

/// Word widens each East Asian / Latin boundary by a quarter em, measured off
/// its own PDF exports. Two boundaries in `国a国` cost half an em at 12pt.
#[test]
fn east_asian_latin_boundaries_take_a_quarter_em_each() {
    let boundary = measure_with(
        json!({ "kind": "paragraph", "runs": [{ "kind": "text", "text": "国a国" }] }),
        400.0,
    )
    .unwrap()["lines"][0]["width"]
        .as_f64()
        .unwrap();
    let off = measure_with(
        json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "国a国" }],
            "attrs": { "autoSpaceDE": false }
        }),
        400.0,
    )
    .unwrap()["lines"][0]["width"]
        .as_f64()
        .unwrap();
    approx(boundary - off, 8.0, "two boundaries at 0.25em of 12pt");
}

/// A boundary that straddles two runs is spaced once, and `w:autoSpaceDN`
/// gates the digit side on its own.
#[test]
fn auto_spacing_crosses_runs_and_gates_digits_separately() {
    let width = |runs: Value, attrs: Value| {
        measure_with(
            json!({ "kind": "paragraph", "runs": runs, "attrs": attrs }),
            400.0,
        )
        .unwrap()["lines"][0]["width"]
            .as_f64()
            .unwrap()
    };
    let split = width(
        json!([
            { "kind": "text", "text": "国" },
            { "kind": "text", "text": "a" }
        ]),
        json!({}),
    );
    let joined = width(json!([{ "kind": "text", "text": "国a" }]), json!({}));
    approx(split, joined, "a boundary between runs");
    let digits = width(json!([{ "kind": "text", "text": "国1" }]), json!({}));
    let digits_off = width(
        json!([{ "kind": "text", "text": "国1" }]),
        json!({ "autoSpaceDN": false }),
    );
    approx(digits - digits_off, 4.0, "one digit boundary");
    approx(
        width(
            json!([{ "kind": "text", "text": "国a" }]),
            json!({ "autoSpaceDN": false }),
        ) - width(
            json!([{ "kind": "text", "text": "国a" }]),
            json!({ "autoSpaceDE": false }),
        ),
        4.0,
        "the digit opt-out leaves the letter boundary alone",
    );
}

#[test]
fn default_tab_stops_follow_the_document_interval() {
    for (interval, expected_stop) in [(Some(368.0), 368.0 / 15.0), (None, 48.0)] {
        let mut attrs = json!({});
        if let Some(twips) = interval {
            attrs["defaultTabStopTwips"] = json!(twips);
        }
        let measured = measure_with_shaping(
            json!({
                "kind": "paragraph",
                "runs": [
                    { "kind": "text", "text": "0" },
                    { "kind": "tab" },
                    { "kind": "text", "text": "0" }
                ],
                "attrs": attrs
            }),
            400.0,
            true,
        )
        .unwrap();
        approx(
            measured["lines"][0]["width"].as_f64().unwrap(),
            expected_stop + W0,
            &format!("tab with interval {interval:?}"),
        );
    }
}

#[test]
fn leading_default_tab_uses_document_interval_only_with_authoritative_shaping() {
    let block = json!({
        "kind": "paragraph",
        "runs": [{ "kind": "tab" }, { "kind": "text", "text": "0" }],
        "attrs": { "defaultTabStopTwips": 360.0 }
    });
    for (authoritative_shaping, stride) in [(false, 48.0), (true, 24.0)] {
        let measured = measure_with_shaping(block.clone(), 400.0, authoritative_shaping).unwrap();
        approx(
            measured["lines"][0]["width"].as_f64().unwrap(),
            stride + W0,
            &format!("line width with authoritativeShaping={authoritative_shaping}"),
        );
    }
}

#[test]
fn an_empty_vijaya_paragraph_is_as_tall_as_its_text_line() {
    let mut store = FontStore::new();
    let base = store
        .register(include_bytes!("fonts/LiberationSans-Regular.ttf").to_vec())
        .unwrap();
    let mut height =
        |family: &str, size_pt: f64, runs: Value, spacing: Value, grid: Value, snap: bool| {
            let font = match ooxml_text::word_fonts::requested_line_metrics(family) {
                Some(requested) => store.register_substitute(base, requested).unwrap(),
                None => base,
            };
            let input = serde_json::from_value(json!({
                "block": {"kind": "paragraph", "runs": runs, "attrs": {
                    "defaultFontFamily": family, "defaultFontSize": size_pt,
                    "spacing": spacing, "docGridPitchPx": grid, "snapToGrid": snap
                }},
                "maxWidth": 1000.0,
                "fontChains": {format!("{}|0|0", family.to_lowercase()): [font.to_u32()]},
                "defaults": {"fontSize": size_pt, "fontFamily": family}
            }))
            .unwrap();
            f64::from(measure_paragraph(&store, &input).unwrap().lines[0].line_height)
        };
    let single = json!({"line": 1.0, "lineUnit": "multiplier", "lineRule": "auto"});
    for size_pt in [11.0, 16.0, 18.0, 24.0] {
        let px = size_pt * 96.0 / 72.0;
        let floor = 1.15 * px;
        for spacing in [Value::Null, single.clone()] {
            let text = json!([{"kind": "text", "text": "A"}]);
            let line = height("Vijaya", size_pt, text, spacing.clone(), Value::Null, true);
            let empty = height("Vijaya", size_pt, json!([]), spacing, Value::Null, true);
            assert!(
                (line - 2062.0 / 2048.0 * px).abs() < 1e-3,
                "{size_pt}: {line}"
            );
            assert!(
                (empty - line).abs() < 1e-3,
                "{size_pt}: {empty} against {line}"
            );
        }
        let blank = json!([{"kind": "text", "text": " "}]);
        let wide = json!({"line": 1.1, "lineUnit": "multiplier", "lineRule": "auto"});
        let least = json!({"line": px * 1.05, "lineUnit": "px", "lineRule": "atLeast"});
        for (family, runs, spacing, grid, snap) in [
            ("Vijaya", blank, single.clone(), Value::Null, true),
            ("Vijaya", json!([]), wide, Value::Null, true),
            ("Vijaya", json!([]), least, Value::Null, true),
            ("Vijaya", json!([]), single.clone(), json!(px * 1.05), true),
            ("Vijaya", json!([]), single.clone(), json!(px * 1.05), false),
            ("Arial Narrow", json!([]), single.clone(), Value::Null, true),
            ("Garamond", json!([]), single.clone(), Value::Null, true),
        ] {
            let got = height(family, size_pt, runs, spacing.clone(), grid.clone(), snap);
            assert!(
                (got - floor).abs() < 1e-3,
                "{family} {size_pt} {spacing} {grid}: {got}"
            );
        }
    }
}

#[test]
fn substitute_units_do_not_round_the_requested_line_box() {
    let mut store = FontStore::new();
    let bases = [
        include_bytes!("fonts/LiberationSans-Regular.ttf").to_vec(),
        include_bytes!("fonts/NotoSansKR-Subset.otf").to_vec(),
    ]
    .map(|bytes| store.register(bytes).unwrap());
    assert_eq!(store.metrics(bases[1]).unwrap().units_per_em, 1000);
    // (family, size in pt, hhea ascent, hhea descent, units per em, East Asian pitch)
    for (family, size_pt, ascent, descent, upem, pitch) in [
        ("Arial Black", 64.0, 2254.0, 634.0, 2048.0, 1.0),
        ("Cambria", 11.0, 1946.0, 455.0, 2048.0, 1.0),
        ("MS Mincho", 10.5, 220.0, 36.0, 256.0, 1.3),
        ("Verdana", 23.0, 2059.0, 430.0, 2048.0, 1.0),
        ("Calibri Light", 29.0, 1536.0 + 452.0, 512.0, 2048.0, 1.0),
    ] {
        let requested = ooxml_text::word_fonts::requested_line_metrics(family).unwrap();
        let height = (ascent + descent) / upem * pitch * size_pt * 96.0 / 72.0;
        let ascent_px =
            (ascent + (ascent + descent) * (pitch - 1.0) / 2.0) / upem * size_pt * 96.0 / 72.0;
        for base in bases {
            let view = store.register_substitute(base, requested).unwrap();
            for (runs, grid, expected) in [
                (json!([{"kind": "text", "text": "A"}]), Value::Null, height),
                (json!([]), Value::Null, height),
                // a pitch of exactly one line box keeps one row
                (
                    json!([{"kind": "text", "text": "A"}]),
                    json!(height),
                    height,
                ),
                (json!([]), json!(height), height),
                // Word adds a row for a box 0.002% over one
                (
                    json!([{"kind": "text", "text": "A"}]),
                    json!(height * (1.0 - 2e-5)),
                    2.0 * height * (1.0 - 2e-5),
                ),
                (
                    json!([]),
                    json!(height * (1.0 - 2e-5)),
                    2.0 * height * (1.0 - 2e-5),
                ),
            ] {
                let input = json!({
                    "block": {"kind": "paragraph", "runs": runs, "attrs": {
                        "defaultFontFamily": family, "defaultFontSize": size_pt,
                        "docGridPitchPx": grid
                    }},
                    "maxWidth": 1000.0,
                    "fontChains": {format!("{}|0|0", family.to_lowercase()): [view.to_u32()]},
                    "defaults": {"fontSize": size_pt, "fontFamily": family}
                });
                let input = serde_json::from_value(input).unwrap();
                let line = &measure_paragraph(&store, &input).unwrap().lines[0];
                assert!(
                    (f64::from(line.line_height) - expected).abs() < 1e-3,
                    "{family} on {base:?}: expected {expected}, got {}",
                    line.line_height
                );
                // a snapped line centres its added rows around the text
                let ascent = ascent_px + (expected - height) / 2.0;
                assert!(
                    (f64::from(line.ascent) - ascent).abs() < 1e-3,
                    "{family} on {base:?}: expected ascent {ascent}, got {}",
                    line.ascent
                );
            }
        }
    }
}
