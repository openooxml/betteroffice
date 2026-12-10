#![cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]

mod common;

use std::collections::{BTreeSet, HashMap};

use betteroffice_docx::fonts::{FontLoading, FontManager, FontSource, LastResortOffice};
use betteroffice_docx::{Document, LayoutInput, LayoutResult, Primitive};
use docx_layout::display_list::{DecoKind, StructuralRevisionScope};
use docx_layout::types::{Fragment, Layout};
use ooxml_text::auto_space::AUTO_SPACE_EM;
use ooxml_text::family_metrics::family_metrics;
use ooxml_text::word_fonts::requested_line_metrics;
use serde_json::{Value, json};

const LATIN: &str = "Hamburgevons0123456789";
const KANA: &str = "ひらがなとカタカナ";
const FONT_SIZE_PT: f64 = 11.0;
const FONT_SIZE_PX: f64 = FONT_SIZE_PT * 96.0 / 72.0;
const JAPANESE: &str = "日本語の文章です。";
/// Word's `ＭＳ 明朝` line box at 14px: 14.126px ascent over 4.074px descent.
const MINCHO_PITCH_AT_14PX: f64 = 14.126 + 4.074;

fn quoted(source: &'static str) -> impl Iterator<Item = &'static str> {
    source
        .split("#[cfg(test)]")
        .next()
        .unwrap_or_default()
        .lines()
        .map(|line| line.split("//").next().unwrap_or_default())
        .filter(|code| code.matches('"').count().is_multiple_of(2))
        .flat_map(|code| code.split('"').skip(1).step_by(2))
}

fn table_families() -> BTreeSet<String> {
    let widths = quoted(include_str!("../../ooxml-text/src/family_metrics.rs"))
        .filter(|name| family_metrics(name, false, false).is_some());
    let lines = quoted(include_str!("../../ooxml-text/src/word_fonts.rs"))
        .filter(|name| requested_line_metrics(name).is_some());
    widths.chain(lines).map(str::to_owned).collect()
}

fn input(run: Value) -> LayoutInput {
    paragraphs(vec![run])
}

/// One paragraph per run, all in one body, so every run shares one font store.
fn paragraphs(runs: Vec<Value>) -> LayoutInput {
    let mut start = 0;
    let mut measured = Vec::new();
    for (index, mut run) in runs.into_iter().enumerate() {
        let length = run["text"].as_str().unwrap_or_default().chars().count();
        run["kind"] = json!("text");
        run["pmStart"] = json!(start + 1);
        run["pmEnd"] = json!(start + length + 1);
        let end = start + length + 2;
        measured.push(json!({
            "block": {"kind": "paragraph", "id": index + 1, "pmStart": start, "pmEnd": end, "runs": [run]},
            "measure": {"kind": "paragraph", "lines": [], "totalHeight": 0}
        }));
        start = end;
    }
    serde_json::from_value(json!({
        "measured": measured,
        "options": {"pageSize": {"w": 816, "h": 1056},
                    "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}}
    }))
    .unwrap()
}

fn pitch(layout: &Layout) -> Option<f64> {
    let (height, lines) = layout
        .pages
        .iter()
        .flat_map(|page| &page.fragments)
        .filter_map(|fragment| match fragment {
            Fragment::Paragraph(paragraph) => {
                Some((paragraph.height, paragraph.to_line - paragraph.from_line))
            }
            _ => None,
        })
        .fold((0.0, 0), |(height, lines), (h, l)| (height + h, lines + l));
    (lines > 0).then(|| height / lines as f64)
}

/// Every laid-out glyph as (character, font id, glyph id, advance).
fn glyphs(result: &LayoutResult) -> Vec<(char, u32, u32, f64)> {
    result
        .display_list
        .pages
        .iter()
        .flat_map(|page| &page.primitives)
        .filter_map(|primitive| match primitive {
            Primitive::GlyphRun(run) => Some(run),
            _ => None,
        })
        .flat_map(|run| {
            run.glyphs.iter().filter_map(move |glyph| {
                let character = run.text.get(glyph.cluster as usize..)?.chars().next()?;
                Some((character, run.font_id, glyph.id, glyph.advance))
            })
        })
        .collect()
}

#[test]
fn arabic_in_arial_layout_uses_naskh_glyphs() {
    let document = Document::open(&common::sample_docx()).unwrap();
    let draw = |family: &str| {
        let result = document
            .layout(input(
                json!({"text": "مرحبا", "fontFamily": family, "fontSize": FONT_SIZE_PT}),
            ))
            .unwrap();
        glyphs(&result)
            .into_iter()
            .map(|(_, _, glyph, _)| glyph)
            .collect::<Vec<_>>()
    };
    let naskh = draw("Noto Naskh Arabic");
    assert!(!naskh.is_empty());
    assert_eq!(draw("Arial"), naskh);
}

#[test]
fn a_family_without_a_bundled_face_keeps_its_own_line_box_and_latin_face_next_to_cjk_text() {
    let manager = FontManager::new(&FontSource::default(), FontLoading::default()).unwrap();
    let package = common::sample_docx();
    let japanese = ["cjk-jp".to_owned()];
    let mut checked = Vec::new();
    let mut mismatches = Vec::new();
    for family in table_families() {
        let own = manager.resolve(&family, false, false, &[], LastResortOffice::Word);
        let scripted = manager.resolve(&family, false, false, &japanese, LastResortOffice::Word);
        let script_face_first = scripted.first().is_some_and(|face| {
            !own.iter().any(|known| {
                known.family == face.family
                    && known.bold == face.bold
                    && known.italic == face.italic
            })
        });
        if !script_face_first {
            continue;
        }
        checked.push(family.clone());

        let latin = Document::open(&package)
            .unwrap()
            .layout(input(
                json!({"text": LATIN, "fontFamily": family.as_str(), "fontSize": FONT_SIZE_PT}),
            ))
            .unwrap();
        let mixed = Document::open(&package)
            .unwrap()
            .layout(input(json!({"text": format!("{LATIN}{KANA}"),
                                 "fontFamily": family.as_str(), "fontSize": FONT_SIZE_PT})))
            .unwrap();

        match (pitch(&latin.layout), pitch(&mixed.layout)) {
            (Some(expected), Some(actual)) if (actual - expected).abs() > 0.01 => {
                mismatches.push(format!(
                    "{family}: line pitch {actual:.3}px with Japanese text, \
                     {expected:.3}px with its Latin text alone"
                ));
            }
            (Some(_), Some(_)) => {}
            _ => mismatches.push(format!("{family}: the paragraph was not laid out")),
        }

        let own_glyphs: HashMap<char, (u32, f64)> = glyphs(&latin)
            .into_iter()
            .map(|(character, _, id, advance)| (character, (id, advance)))
            .collect();
        let mut latin_fonts = BTreeSet::new();
        let mut kana_fonts = BTreeSet::new();
        let mut wrong = None;
        for (character, font, id, advance) in glyphs(&mixed) {
            if KANA.contains(character) {
                kana_fonts.insert(font);
                continue;
            }
            let Some(&(own_id, own_advance)) = own_glyphs.get(&character) else {
                continue;
            };
            latin_fonts.insert(font);
            let spacing = if LATIN.ends_with(character) {
                f64::from(AUTO_SPACE_EM) * FONT_SIZE_PX
            } else {
                0.0
            };
            let wanted = own_advance + spacing;
            if wrong.is_none() && (id != own_id || (advance - wanted).abs() > 0.02) {
                wrong = Some(format!(
                    "{family}: {character:?} draws glyph {id} advancing {advance:.3}px, \
                     the family's own face draws glyph {own_id} and the spacing rules give {wanted:.3}px"
                ));
            }
        }
        if latin_fonts.is_empty() || kana_fonts.is_empty() {
            mismatches.push(format!(
                "{family}: {} Latin and {} Japanese fonts drew glyphs",
                latin_fonts.len(),
                kana_fonts.len()
            ));
        }
        if let Some(shared) = latin_fonts.intersection(&kana_fonts).next() {
            mismatches.push(format!(
                "{family}: Latin and Japanese text both draw with font {shared}"
            ));
        }
        mismatches.extend(wrong);
    }

    let century = Document::open(&package)
        .unwrap()
        .layout(input(json!({"text": JAPANESE, "fontFamily": "Century",
                             "fontSlots": {"eastAsia": "ＭＳ 明朝"},
                             "language": {"eastAsia": "ja-JP"}, "fontSize": 10.5})))
        .unwrap();
    checked.push("Century with ＭＳ 明朝".to_owned());
    match pitch(&century.layout) {
        Some(actual) if (actual - MINCHO_PITCH_AT_14PX).abs() <= 0.01 => {}
        Some(actual) => mismatches.push(format!(
            "Century with ＭＳ 明朝: line pitch {actual:.3}px, \
             the ＭＳ 明朝 row gives {MINCHO_PITCH_AT_14PX:.3}px"
        )),
        None => mismatches.push("Century with ＭＳ 明朝: the paragraph was not laid out".into()),
    }

    println!("checked {} rows: {}", checked.len(), checked.join(", "));
    assert!(checked.len() > 1);
    assert!(
        mismatches.is_empty(),
        "{} mismatches over {} rows:\n{}",
        mismatches.len(),
        checked.len(),
        mismatches.join("\n")
    );
}

#[test]
fn a_character_both_faces_cover_keeps_the_family_face_next_to_kana() {
    let package = common::sample_docx();
    let family = "Century";
    let mut checked = Vec::new();
    let mut mismatches = Vec::new();
    for shared in ['\u{2026}', '\u{201C}', '\u{00D7}'] {
        checked.push(format!("{family} {shared:?}"));
        let both = Document::open(&package)
            .unwrap()
            .layout(paragraphs(vec![
                json!({"text": format!("A{shared}A"), "fontFamily": family, "fontSize": FONT_SIZE_PT}),
                json!({"text": format!("ひ{shared}か"), "fontFamily": family, "fontSize": FONT_SIZE_PT}),
            ]))
            .unwrap();
        let drawn = glyphs(&both);
        let kana_fonts: BTreeSet<u32> = drawn
            .iter()
            .filter(|(character, ..)| "ひか".contains(*character))
            .map(|&(_, font, ..)| font)
            .collect();
        let mut occurrences = drawn.iter().filter(|&&(character, ..)| character == shared);
        let Some(&(_, own_font, own_id, own_advance)) = occurrences.next() else {
            mismatches.push(format!(
                "{family}: {shared:?} drew no glyph next to Latin text"
            ));
            continue;
        };
        match occurrences.next() {
            Some(&(_, font, id, advance))
                if font == own_font
                    && id == own_id
                    && (advance - own_advance).abs() <= 0.02
                    && !kana_fonts.contains(&font) => {}
            Some(&(_, font, id, advance)) => mismatches.push(format!(
                "{family}: {shared:?} next to kana draws font {font} glyph {id} advancing \
                 {advance:.3}px, the family's own face draws font {own_font} glyph {own_id} \
                 advancing {own_advance:.3}px; kana draw with {kana_fonts:?}"
            )),
            None => mismatches.push(format!("{family}: {shared:?} next to kana drew no glyph")),
        }
    }
    println!("checked {} rows: {}", checked.len(), checked.join(", "));
    assert!(
        mismatches.is_empty(),
        "{} mismatches over {} rows:\n{}",
        mismatches.len(),
        checked.len(),
        mismatches.join("\n")
    );
}

/// Arial text with a Han character Liberation Sans lacks, then an Arial
/// paragraph whose mark is a tracked insertion when `marked`.
fn tracked_mark_input(marked: bool) -> LayoutInput {
    serde_json::from_value(tracked_mark_value(marked)).unwrap()
}

/// [`tracked_mark_input`] with Arial as every paragraph's default family, so no
/// font requirement names Calibri, the family the mark is drawn in.
#[cfg(feature = "raster")]
fn tracked_mark_input_in_arial() -> LayoutInput {
    let mut value = tracked_mark_value(true);
    for measured in value["measured"].as_array_mut().unwrap() {
        measured["block"]["attrs"]["defaultFontFamily"] = json!("Arial");
    }
    serde_json::from_value(value).unwrap()
}

fn tracked_mark_value(marked: bool) -> Value {
    let mut value = json!({
        "measured": [
            {
                "block": {"kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 5, "runs": [
                    {"kind": "text", "text": "A日B", "fontFamily": "Arial",
                     "fontSize": FONT_SIZE_PT, "pmStart": 1, "pmEnd": 4}
                ]},
                "measure": {"kind": "paragraph", "lines": [], "totalHeight": 0}
            },
            {
                "block": {"kind": "paragraph", "id": 2, "pmStart": 5, "pmEnd": 9, "runs": [
                    {"kind": "text", "text": "Hi", "fontFamily": "Arial",
                     "fontSize": FONT_SIZE_PT, "pmStart": 6, "pmEnd": 8}
                ]},
                "measure": {"kind": "paragraph", "lines": [], "totalHeight": 0}
            }
        ],
        "options": {"pageSize": {"w": 816, "h": 1056},
                    "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}}
    });
    if marked {
        value["measured"][1]["block"]["attrs"] = json!({
            "pPrIns": {"revisionId": 1, "author": "Ada", "date": "2026-01-01T00:00:00Z"}
        });
    }
    value
}

/// Every glyph outside revision marks as (character, font id, glyph id, advance, x).
fn unrevised_glyphs(result: &LayoutResult) -> Vec<(char, u32, u32, f64, f64)> {
    result
        .display_list
        .pages
        .iter()
        .flat_map(|page| &page.primitives)
        .filter_map(|primitive| match primitive {
            Primitive::GlyphRun(run) if run.attrs.structural_revision.is_none() => Some(run),
            _ => None,
        })
        .flat_map(|run| {
            run.glyphs.iter().filter_map(move |glyph| {
                let character = run.text.get(glyph.cluster as usize..)?.chars().next()?;
                Some((character, run.font_id, glyph.id, glyph.advance, glyph.x))
            })
        })
        .collect()
}

/// Every text item outside revision marks as (text, font shorthand).
fn unrevised_text(result: &LayoutResult) -> Vec<(String, String)> {
    result
        .display_list
        .pages
        .iter()
        .flat_map(|page| &page.primitives)
        .filter_map(|primitive| match primitive {
            Primitive::Text(text) if text.attrs.structural_revision.is_none() => {
                Some((text.text.clone(), text.font.clone()))
            }
            _ => None,
        })
        .collect()
}

#[test]
fn a_tracked_paragraph_mark_leaves_the_faces_of_other_text_alone() {
    let package = common::sample_docx();
    let lay_out = |marked: bool| {
        Document::open(&package)
            .unwrap()
            .layout(tracked_mark_input(marked))
            .unwrap()
    };
    let plain = lay_out(false);
    let marked = lay_out(true);

    assert!(
        marked
            .display_list
            .pages
            .iter()
            .flat_map(|page| &page.primitives)
            .any(|primitive| matches!(primitive, Primitive::GlyphRun(run)
                if run.text == "¶" && run.attrs.structural_revision.is_some())),
        "the tracked paragraph mark drew no glyph run"
    );
    let drawn = unrevised_glyphs(&plain);
    assert_eq!(unrevised_glyphs(&marked), drawn);
    assert_eq!(unrevised_text(&marked), unrevised_text(&plain));
    let font_of = |wanted: char| {
        drawn
            .iter()
            .find(|glyph| glyph.0 == wanted)
            .map(|glyph| glyph.1)
    };
    let latin = font_of('A').expect("'A' drew no glyph");
    let han = font_of('日').expect("'日' drew no glyph");
    assert_ne!(han, latin, "'日' did not resolve past the run's own face");
}

/// A paragraph of tracked-inserted Latin and Japanese text whose mark is a
/// tracked insertion too when `marked`.
fn inserted_east_asian_input(marked: bool) -> LayoutInput {
    let mut value = json!({
        "measured": [{
            "block": {"kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 20, "runs": [
                {"kind": "text", "text": "Inserted ", "fontFamily": "Arial",
                 "fontSize": FONT_SIZE_PT, "isInsertion": true, "pmStart": 1, "pmEnd": 10},
                {"kind": "text", "text": JAPANESE, "fontFamily": "Arial",
                 "fontSlots": {"eastAsia": "MS Mincho"}, "fontSize": FONT_SIZE_PT,
                 "isInsertion": true, "pmStart": 10, "pmEnd": 19}
            ]},
            "measure": {"kind": "paragraph", "lines": [], "totalHeight": 0}
        }],
        "options": {"pageSize": {"w": 816, "h": 1056},
                    "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}}
    });
    if marked {
        value["measured"][0]["block"]["attrs"] = json!({
            "pPrIns": {"revisionId": 1, "author": "Ada", "date": "2026-01-01T00:00:00Z"}
        });
    }
    serde_json::from_value(value).unwrap()
}

/// Every primitive outside the paragraph mark's own revision cues.
fn outside_the_mark(result: &LayoutResult) -> Vec<&Primitive> {
    result
        .display_list
        .pages
        .iter()
        .flat_map(|page| &page.primitives)
        .filter(|primitive| {
            let attrs = match primitive {
                Primitive::Text(text) => &text.attrs,
                Primitive::GlyphRun(run) => &run.attrs,
                Primitive::Rect(rect) => &rect.attrs,
                Primitive::Decoration(decoration) => &decoration.attrs,
                _ => return true,
            };
            attrs
                .structural_revision
                .as_deref()
                .is_none_or(|revision| revision.scope != StructuralRevisionScope::Pmark)
        })
        .collect()
}

#[test]
fn a_tracked_paragraph_mark_leaves_inserted_east_asian_text_alone() {
    let package = common::sample_docx();
    let lay_out = |marked: bool| {
        Document::open(&package)
            .unwrap()
            .layout(inserted_east_asian_input(marked))
            .unwrap()
    };
    let plain = lay_out(false);
    let marked = lay_out(true);
    let underlined = outside_the_mark(&plain).into_iter().any(|primitive| {
        matches!(primitive, Primitive::Decoration(rule) if rule.deco == DecoKind::Underline)
    });

    assert!(underlined, "the inserted text drew no underline");
    assert_eq!(outside_the_mark(&marked), outside_the_mark(&plain));
}

/// The kind of `primitive` when it draws a tracked paragraph mark.
#[cfg(feature = "raster")]
fn mark_kind(primitive: &Primitive) -> Option<&'static str> {
    let (kind, attrs) = match primitive {
        Primitive::Text(text) => ("text", &text.attrs),
        Primitive::GlyphRun(run) => ("glyphRun", &run.attrs),
        _ => return None,
    };
    let revision = attrs.structural_revision.as_deref()?;
    (revision.scope == StructuralRevisionScope::Pmark).then_some(kind)
}

#[cfg(feature = "raster")]
fn mark_kinds(result: &LayoutResult) -> Vec<&'static str> {
    result
        .display_list
        .pages
        .iter()
        .flat_map(|page| &page.primitives)
        .filter_map(mark_kind)
        .collect()
}

#[cfg(feature = "raster")]
#[test]
fn a_tracked_paragraph_mark_keeps_its_kind_once_its_page_is_rasterized() {
    type Case = (fn() -> LayoutInput, &'static str);
    let package = common::sample_docx();
    let cases: [Case; 2] = [
        (|| tracked_mark_input(true), "glyphRun"),
        (tracked_mark_input_in_arial, "text"),
    ];
    for (input, expected) in cases {
        let document = Document::open(&package).unwrap();
        let first = document.layout(input()).unwrap();
        document
            .render_display_list_png(&first.display_list, 0)
            .unwrap();
        let second = document.layout(input()).unwrap();

        assert_eq!(mark_kinds(&first), [expected], "{expected} first");
        assert_eq!(mark_kinds(&second), [expected], "{expected} again");
    }
}

#[test]
fn a_tracked_paragraph_mark_leaves_inserted_east_asian_word_paint_alone() {
    use docx_layout::display_list::DecoKind;

    let package = common::sample_docx();
    let lay_out = |marked| {
        let mut input = serde_json::to_value(inserted_east_asian_input(marked)).unwrap();
        input["options"]["trackedChangeAppearance"] = json!("word");
        for run in input["measured"][0]["block"]["runs"]
            .as_array_mut()
            .unwrap()
        {
            run["revisionPaint"] = json!({ "insertionColor": "#D13438" });
        }
        if marked {
            input["measured"][0]["block"]["attrs"]["pPrIns"]["changeBarOnly"] = json!(true);
        }
        Document::open(&package)
            .unwrap()
            .layout(serde_json::from_value(input).unwrap())
            .unwrap()
    };
    fn text_and_rules(result: &LayoutResult) -> Vec<&Primitive> {
        outside_the_mark(result)
            .into_iter()
            .filter(|primitive| {
                !matches!(primitive, Primitive::Rect(bar) if bar.fill == "#000000"
                    && bar.w.as_f64() == Some(0.96))
            })
            .collect()
    }
    let plain = lay_out(false);
    let marked = lay_out(true);
    assert!(text_and_rules(&plain).iter().any(|primitive| {
        matches!(primitive, Primitive::Decoration(rule) if rule.deco == DecoKind::Underline
            && rule.color == "#D13438" && !rule.dashed)
    }));
    assert_eq!(text_and_rules(&marked), text_and_rules(&plain));
}
