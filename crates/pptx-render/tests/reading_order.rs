use ooxml_text::{FontStore, ShapeDirection, shape_with_direction};
use pptx_edit::DeckSession;
use pptx_render::{
    HitTestResult, PositionedGlyph, PositionedTextLine, PositionedTextRun, Primitive,
    RenderedSlide, SlideRenderer,
};

const DECK: &[u8] = include_bytes!("fixtures/list-style-bullets.pptx");
const SANS: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const NASKH: &[u8] = include_bytes!("../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf");

/// The first line of a paragraph, laid out in one font.
fn line(text: &str, rtl: bool, font: &str) -> PositionedTextLine {
    let paragraph = format!(r#"rtl="{}""#, u8::from(rtl));
    first_line(&slide(text, &paragraph, "", font)).1
}

fn first_line(slide: &RenderedSlide) -> (String, PositionedTextLine) {
    let text = |primitive: &Primitive| match primitive {
        Primitive::TextBox {
            object_id: 3,
            story_id,
            lines,
            ..
        } => Some((story_id.clone().unwrap(), lines[0].clone())),
        _ => None,
    };
    slide.display_list.primitives.iter().find_map(text).unwrap()
}

/// A slide whose first paragraph holds `text`, with attributes of the paragraph and of its run.
fn slide(text: &str, paragraph: &str, run: &str, font: &str) -> RenderedSlide {
    let mut parts = ooxml_opc::unzip_parts(DECK).unwrap();
    for (path, bytes) in &mut parts {
        if path != "ppt/slides/slide1.xml" {
            continue;
        }
        let xml = String::from_utf8(bytes.clone()).unwrap();
        let changed = xml.replacen(
            r#"<a:pPr lvl="0" /><a:r><a:rPr /><a:t>First level</a:t>"#,
            &format!(
                r#"<a:pPr lvl="0" {paragraph}><a:buNone/></a:pPr><a:r><a:rPr {run}><a:latin typeface="{font}"/><a:cs typeface="{font}"/></a:rPr><a:t>{text}</a:t>"#
            ),
            1,
        );
        assert_ne!(changed, xml);
        *bytes = changed.into_bytes();
    }
    let session = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 352).unwrap();
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, SANS).unwrap();
    renderer
        .register_font("Courier New", false, false, SANS)
        .unwrap();
    renderer
        .register_font("Noto Naskh Arabic", false, false, NASKH)
        .unwrap();
    renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap()
}

/// What stands on the line from left to right, letter by letter.
fn seen(line: &PositionedTextLine) -> String {
    let text: Vec<u16> = line
        .runs
        .iter()
        .flat_map(|run| run.text.encode_utf16())
        .collect();
    let mut glyphs: Vec<_> = line.runs.iter().flat_map(|run| &run.glyphs).collect();
    glyphs.sort_by(|a, b| a.x.total_cmp(&b.x));
    glyphs.dedup_by_key(|glyph| glyph.cluster);
    let letters = glyphs
        .iter()
        .map(|glyph| text[(glyph.cluster - line.start) as usize]);
    String::from_utf16(&letters.collect::<Vec<_>>()).unwrap()
}

#[test]
fn a_line_stands_in_the_order_powerpoint_draws() {
    for (rtl, text, expected) in [
        (false, "Say שלום עולם now", "Say םלוע םולש now"),
        (false, "(שלום 12) first", "(12 םולש) first"),
        (false, "Year שנת 2027 טובה ok", "Year הבוט 2027 תנש ok"),
        (false, "Say now", "Say now"),
        (true, "שלום עולם", "םלוע םולש"),
        (true, "שלום Excel עולם", "םלוע Excel םולש"),
        (true, "שנת 2027 טובה", "הבוט 2027 תנש"),
        (true, "Hello, world", "Hello, world"),
        (true, "שלום!", "!םולש"),
    ] {
        assert_eq!(seen(&line(text, rtl, "Arial")), expected, "{text}");
    }
    for (rtl, text, expected) in [
        (false, "Say مرحبا بكم now", "Say مكب ابحرم now"),
        (true, "مرحبا Excel بكم", "مكب Excel ابحرم"),
        (true, "عام 2027 جديد", "ديدج 2027 ماع"),
    ] {
        assert_eq!(
            seen(&line(text, rtl, "Noto Naskh Arabic")),
            expected,
            "{text}"
        );
    }
}

#[test]
fn marks_stay_on_their_letters_in_both_line_directions() {
    let mut fonts = FontStore::new();
    let sans = fonts.register(SANS.to_vec()).unwrap();
    let naskh = fonts.register(NASKH.to_vec()).unwrap();
    let mut raised = 0;
    for (font, family, text) in [
        (naskh, "Noto Naskh Arabic", "بتثن جحخ"),
        (naskh, "Noto Naskh Arabic", "مُحَمَّد كِتَابٌ بَيْتٍ"),
        (naskh, "Noto Naskh Arabic", "السلام لا لأن الإسلام"),
        (sans, "Arial", "שָׁלוֹם בְּרֵאשִׁית"),
    ] {
        for rtl in [false, true] {
            let line = line(text, rtl, family);
            let size = line.runs[0].font_size_px;
            let shaped =
                shape_with_direction(&fonts, font, text, size, &[], ShapeDirection::Rtl).unwrap();
            let mut pen = line.runs[0].x;
            let mut expected = Vec::new();
            for glyph in &shaped {
                let y = line.baseline - glyph.y_offset;
                expected.push((glyph.glyph_id, pen + glyph.x_offset, y));
                pen += glyph.x_advance;
            }
            let placed = line.runs.iter().flat_map(|run| &run.glyphs);
            let mut placed: Vec<_> = placed
                .map(|glyph| (glyph.glyph_id, glyph.x + glyph.x_offset, glyph.y_offset))
                .collect();
            let order = |a: &(u32, f32, f32), b: &(u32, f32, f32)| {
                (a.1.round(), a.0).partial_cmp(&(b.1.round(), b.0)).unwrap()
            };
            placed.sort_by(order);
            expected.sort_by(order);
            raised += expected
                .iter()
                .filter(|glyph| (glyph.2 - line.baseline).abs() > 0.5)
                .count();
            assert_eq!(placed.len(), expected.len(), "{text}");
            for (placed, expected) in placed.iter().zip(&expected) {
                assert_eq!(placed.0, expected.0, "{text} {rtl}");
                assert!((placed.1 - expected.1).abs() < 0.02, "{text} {rtl}");
                assert!((placed.2 - expected.2).abs() < 0.02, "{text} {rtl}");
            }
        }
    }
    assert!(raised > 8, "{raised}");
}

/// The glyphs of a line in the order of its text, each with whether it is a Hebrew letter.
fn letters(line: &PositionedTextLine) -> Vec<(PositionedGlyph, bool)> {
    let of_run = |run: &PositionedTextRun| {
        let hebrew = run.text.contains(['א', 'ב', 'ג']);
        let glyphs = run.glyphs.clone();
        glyphs.into_iter().map(move |glyph| (glyph, hebrew))
    };
    let mut letters: Vec<_> = line.runs.iter().flat_map(of_run).collect();
    letters.sort_by_key(|(glyph, _)| glyph.cluster);
    letters
}

#[test]
fn a_click_and_a_range_find_each_letter_beside_another_direction() {
    for (rtl, text) in [
        (false, "AאB"),
        (false, "AאבB"),
        (false, "AאבגB"),
        (true, "אAב"),
        (true, "אABב"),
        (false, "١"),
        (false, "12א"),
    ] {
        let slide = slide(text, &format!(r#"rtl="{}""#, u8::from(rtl)), "", "Arial");
        let (story, line) = first_line(&slide);
        let middle = line.y + line.height / 2.0;
        let near = |a: f32, b: f32| (a - b).abs() < 0.02;
        for (glyph, hebrew) in letters(&line) {
            let (start, end) = (glyph.cluster, glyph.cluster + 1);
            let hit = |part: f32| match slide.hit_test(glyph.x + glyph.advance * part, middle) {
                Some(HitTestResult::Text { position, .. }) => position,
                other => panic!("{text}: {other:?}"),
            };
            let halves = if hebrew { (end, start) } else { (start, end) };
            assert_eq!((hit(0.25), hit(0.75)), halves, "{text} {start}");
            let [range] = slide.story_bounds(&story, start, end)[..] else {
                panic!("{text} {start}");
            };
            assert!(near(range[0], glyph.x), "{text} {start}");
            assert!(near(range[2], glyph.advance), "{text} {start}");
        }
    }
}

#[test]
fn the_caret_stands_at_the_edge_where_its_letter_is_read_first() {
    for (rtl, text) in [(false, "Say שלום 12 now"), (true, "שלום Excel עולם")] {
        let line = line(text, rtl, "Arial");
        for run in &line.runs {
            let hebrew = run.text.contains('ל');
            for glyph in &run.glyphs {
                let caret = line
                    .caret_stops
                    .iter()
                    .find(|stop| stop.position == glyph.cluster)
                    .unwrap();
                let edge = if hebrew {
                    glyph.x + glyph.advance
                } else {
                    glyph.x
                };
                let blank = text
                    .encode_utf16()
                    .nth((glyph.cluster - line.start) as usize)
                    == Some(u16::from(b' '));
                assert!(
                    blank || (caret.x - edge).abs() < 0.01,
                    "{text} {}",
                    glyph.cluster
                );
            }
        }
    }
}

#[test]
fn blanks_that_end_a_right_to_left_line_leave_its_text_in_place() {
    for align in ["l", "ctr", "r"] {
        for text in ["שלום", "ABC", "שלום ABC"] {
            let placed = |text: &str| {
                let paragraph = format!(r#"rtl="1" algn="{align}""#);
                let (_, line) = first_line(&slide(text, &paragraph, "", "Arial"));
                let count = text.trim_end().chars().count();
                let glyphs = letters(&line).into_iter().take(count);
                glyphs.map(|(glyph, _)| glyph.x).collect::<Vec<_>>()
            };
            let (bare, blank) = (placed(text), placed(&format!("{text}  ")));
            for (bare, blank) in bare.iter().zip(&blank) {
                assert!((bare - blank).abs() < 0.02, "{align} {text}");
            }
        }
    }
}

#[test]
fn letter_spacing_leaves_one_gap_between_two_letters_of_any_direction() {
    for (rtl, text) in [
        (false, "AאB"),
        (false, "AאבB"),
        (true, "אAב"),
        (true, "אABב"),
    ] {
        let paragraph = format!(r#"rtl="{}""#, u8::from(rtl));
        let (_, line) = first_line(&slide(text, &paragraph, r#"spc="300""#, "Arial"));
        let mut glyphs = letters(&line);
        glyphs.sort_by(|a, b| a.0.x.total_cmp(&b.0.x));
        for pair in glyphs.windows(2) {
            let gap = pair[1].0.x - (pair[0].0.x + pair[0].0.advance);
            assert!((gap - 4.0).abs() < 0.02, "{text} {gap}");
        }
        for run in &line.runs {
            let end = run.glyphs.iter().map(|glyph| glyph.x + glyph.advance);
            let end = end.fold(f32::MIN, f32::max);
            assert!(
                (run.x + run.width - end).abs() < 0.02,
                "{text} {}",
                run.text
            );
        }
    }
}

#[test]
fn every_run_holds_its_glyphs_and_reads_in_one_direction() {
    for (rtl, text) in [
        (false, "Year שנת 2027 טובה ok"),
        (true, "שלום (Excel) עולם "),
    ] {
        let line = line(text, rtl, "Arial");
        assert_eq!(
            line.runs
                .iter()
                .map(|run| run.text.as_str())
                .collect::<String>(),
            text
        );
        for run in &line.runs {
            let left = run
                .glyphs
                .iter()
                .map(|glyph| glyph.x)
                .fold(f32::MAX, f32::min);
            assert!((left - run.x).abs() < 0.01, "{:?}", run.text);
            let steps: Vec<bool> = run
                .glyphs
                .windows(2)
                .map(|pair| pair[1].x > pair[0].x)
                .collect();
            assert!(steps.iter().all(|step| *step == steps[0]), "{:?}", run.text);
        }
    }
}
