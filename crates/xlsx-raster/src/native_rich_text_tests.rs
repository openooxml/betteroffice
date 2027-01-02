use serde_json::{Value, json};
use tiny_skia::Pixmap;
use xlsx_model::styles::{Alignment, Font, Xf};
use xlsx_model::{
    Cell, CellRef, CellValue, Color, RichRun, RunStyle, Sheet, SheetId, VAlign, Workbook,
};
use xlsx_render::{DisplayList, DrawCmd, GridMeta, Rect, TextValign, Viewport};

use super::{RasterFonts, piece_measure, render_png_with_fonts};
use crate::{LINE_PAINTS, PieceWidths, clipped_to_target, font, wrapped_lines};

const WIDTH: f32 = 160.0;
const HEIGHT: f32 = 60.0;
const CARLITO: &[u8] = include_bytes!("../assets/Carlito-Regular.ttf");
const SANS: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const RED_BOLD: &str = r##"{"start":0,"end":2,"bold":true,"color":"#ff0000"}"##;
const RED_BOLD_BODY: &str =
    r##"{"start":0,"end":2,"fontFamily":"Body","bold":true,"color":"#ff0000"}"##;

fn fonts() -> RasterFonts {
    let mut fonts = RasterFonts::default();
    for (family, data) in [("Calibri", CARLITO), ("Body", SANS)] {
        for bold in [false, true] {
            fonts
                .register_font(family, bold, false, data.to_vec(), false, false)
                .unwrap();
        }
    }
    fonts
}

fn measure(fonts: &RasterFonts, family: &str, bold: bool, text: &str) -> f32 {
    measure_at(fonts, family, bold, text, 11.0)
}

fn measure_at(fonts: &RasterFonts, family: &str, bold: bool, text: &str, size: f32) -> f32 {
    font::measure_text_with_fonts(fonts.chain(family, bold, false), &fonts.stack, text, size)
}

fn merged(mut base: Value, extra: Value) -> Value {
    for (key, value) in extra.as_object().unwrap() {
        base[key] = value.clone();
    }
    base
}

fn text(fields: Value) -> DrawCmd {
    let base = json!({
        "op": "text",
        "x": 10.0,
        "y": 20.0,
        "text": "ABCD",
        "fontSize": 11.0,
        "color": "#000000",
        "clip": { "x": 0.0, "y": 0.0, "w": WIDTH, "h": HEIGHT },
        "align": "left",
        "fontFamily": "Calibri",
    });
    serde_json::from_value(merged(base, fields)).unwrap()
}

fn runs(runs: &[&str]) -> Value {
    let runs: Vec<Value> = runs
        .iter()
        .map(|run| serde_json::from_str(run).unwrap())
        .collect();
    json!({ "runs": runs })
}

fn rich(fields: Value, with: &[&str]) -> DrawCmd {
    text(merged(fields, runs(with)))
}

fn fill(x: f32, color: &str) -> DrawCmd {
    DrawCmd::FillRect {
        x,
        y: 0.0,
        w: WIDTH - x,
        h: HEIGHT,
        color: color.into(),
        clip: None,
    }
}

fn png(fonts: &RasterFonts, commands: Vec<DrawCmd>) -> Vec<u8> {
    let list = DisplayList {
        width: WIDTH,
        height: HEIGHT,
        commands,
        grid: GridMeta::default(),
        hyperlinks: Vec::new(),
        charts: Vec::new(),
        pictures: Vec::new(),
        truncated: false,
    };
    render_png_with_fonts(&list, fonts).unwrap()
}

fn pixels(fonts: &RasterFonts, commands: Vec<DrawCmd>) -> Pixmap {
    Pixmap::decode_png(&png(fonts, commands)).unwrap()
}

fn pixels_sized(fonts: &RasterFonts, commands: Vec<DrawCmd>, width: f32, height: f32) -> Pixmap {
    let list = DisplayList {
        width,
        height,
        commands,
        grid: GridMeta::default(),
        hyperlinks: Vec::new(),
        charts: Vec::new(),
        pictures: Vec::new(),
        truncated: false,
    };
    Pixmap::decode_png(&render_png_with_fonts(&list, fonts).unwrap()).unwrap()
}

fn dark_count(pixmap: &Pixmap) -> usize {
    (0..pixmap.height())
        .flat_map(|y| (0..pixmap.width()).map(move |x| (x, y)))
        .filter(|&(x, y)| {
            let pixel = pixmap.pixel(x, y).unwrap();
            dark(pixel.red(), pixel.green(), pixel.blue())
        })
        .count()
}

fn dark_bounds(pixmap: &Pixmap) -> (u32, u32) {
    let mut left = pixmap.width();
    let mut right = 0;
    for y in 0..pixmap.height() {
        for x in 0..pixmap.width() {
            let pixel = pixmap.pixel(x, y).unwrap();
            if dark(pixel.red(), pixel.green(), pixel.blue()) {
                left = left.min(x);
                right = right.max(x);
            }
        }
    }
    (left, right)
}

fn has_ink(pixmap: &Pixmap, columns: std::ops::Range<u32>, ink: fn(u8, u8, u8) -> bool) -> bool {
    columns.into_iter().any(|x| {
        (0..pixmap.height()).any(|y| {
            let pixel = pixmap.pixel(x, y).unwrap();
            ink(pixel.red(), pixel.green(), pixel.blue())
        })
    })
}

fn red(r: u8, g: u8, b: u8) -> bool {
    r > 150 && g < 100 && b < 100
}

fn blue(r: u8, g: u8, b: u8) -> bool {
    b > 150 && r < 100 && g < 100
}

fn dark(r: u8, g: u8, b: u8) -> bool {
    r < 100 && g < 100 && b < 100
}

#[test]
fn two_runs_paint_as_adjacent_single_style_commands() {
    let fonts = fonts();
    let ab = measure(&fonts, "Body", true, "AB");
    let cd = measure(&fonts, "Calibri", false, "CD");
    let black = r##"{"start":2,"end":4,"bold":false,"color":"#000000"}"##;
    for (align, x, left) in [
        ("left", 10.0, 10.0),
        ("center", 80.0, 80.0 - (ab + cd) / 2.0),
        ("right", 150.0, 150.0 - (ab + cd)),
    ] {
        let painted = rich(json!({ "x": x, "align": align }), &[RED_BOLD_BODY, black]);
        let pieces = vec![
            text(json!({
                "x": left,
                "text": "AB",
                "fontFamily": "Body",
                "bold": true,
                "color": "#ff0000",
            })),
            text(json!({ "x": left + ab, "text": "CD" })),
        ];
        assert_eq!(png(&fonts, vec![painted]), png(&fonts, pieces), "{align}");
    }
}

#[test]
fn a_made_bold_letter_at_the_edge_of_its_cell_stays_in_it() {
    let fonts = fonts();
    let paint = |bold: bool| {
        let command = text(json!({
            "text": "A",
            "fontFamily": "Body",
            "fontSize": 96.0,
            "bold": bold,
            "x": 40.0,
            "y": 130.0,
            "clip": { "x": 40.0, "y": 0.0, "w": 140.0, "h": 170.0 },
        }));
        dark_bounds(&pixels_sized(&fonts, vec![command], 200.0, 170.0))
    };
    let (plain, bold) = (paint(false), paint(true));
    assert!(
        plain.0 <= 42,
        "the letter stands away from the edge: {plain:?}"
    );
    assert!(bold.0 >= 40, "{bold:?}");
    assert!(bold.1 > plain.1, "{plain:?} {bold:?}");
}

#[test]
fn made_bold_body_text_is_clearly_bolder_at_small_and_large_sizes() {
    let fonts = fonts();
    for size in [11.0, 44.0] {
        let height = size * 4.0 + 40.0;
        let render = |bold: bool| {
            let command = text(json!({
                "text": "Bold",
                "fontFamily": "Body",
                "fontSize": size,
                "bold": bold,
                "x": 20.0,
                "y": size * 2.0,
                "clip": { "x": 0.0, "y": 0.0, "w": 480.0, "h": height },
            }));
            pixels_sized(&fonts, vec![command], 480.0, height)
        };
        let plain = render(false);
        let bold = render(true);
        let (plain_dark, bold_dark) = (dark_count(&plain), dark_count(&bold));
        assert!(
            bold_dark as f32 >= plain_dark as f32 * 1.12,
            "{size}pt: {bold_dark} dark pixels against {plain_dark}"
        );
        let (plain_left, plain_right) = dark_bounds(&plain);
        let (bold_left, bold_right) = dark_bounds(&bold);
        let tolerance = (size / 32.0).max(1.0);
        assert!(
            (bold_left as f32 - plain_left as f32).abs() <= tolerance,
            "{size}pt: bold begins at {bold_left}, plain at {plain_left}"
        );
        assert!(
            (bold_right as f32 - plain_right as f32).abs() <= tolerance,
            "{size}pt: bold ends at {bold_right}, plain at {plain_right}"
        );
    }
}

#[test]
fn runs_with_the_command_style_paint_as_without_runs() {
    let fonts = fonts();
    let plain = png(&fonts, vec![text(json!({}))]);
    for same in [
        vec![r##"{"start":0,"end":4,"fontFamily":"Calibri","color":"#000000"}"##],
        vec![r#"{"start":0,"end":2}"#, r#"{"start":2,"end":4}"#],
        vec![r#"{"start":1,"end":3,"fontSize":11.0,"bold":false}"#],
    ] {
        assert_eq!(png(&fonts, vec![rich(json!({}), &same)]), plain);
    }
}

#[test]
fn text_outside_every_run_paints_in_the_command_font() {
    let fonts = fonts();
    let ab = measure(&fonts, "Body", true, "AB");
    let painted = rich(json!({ "color": "#0000ff" }), &[RED_BOLD_BODY]);
    let pieces = vec![
        text(json!({ "text": "AB", "fontFamily": "Body", "bold": true, "color": "#ff0000" })),
        text(json!({ "x": 10.0 + ab, "text": "CD", "color": "#0000ff" })),
    ];
    assert_eq!(png(&fonts, vec![painted]), png(&fonts, pieces));
}

#[test]
fn underline_and_strike_apply_per_run() {
    let fonts = fonts();
    let ab = measure(&fonts, "Calibri", false, "AB");
    let painted = rich(
        json!({}),
        &[
            r#"{"start":0,"end":2,"underline":true,"underlineStyle":"double"}"#,
            r#"{"start":2,"end":4,"strike":true}"#,
        ],
    );
    let pieces = vec![
        text(json!({ "text": "AB", "underline": true, "underlineStyle": "double" })),
        text(json!({ "x": 10.0 + ab, "text": "CD", "strike": true })),
    ];
    assert_eq!(png(&fonts, vec![painted]), png(&fonts, pieces));
}

#[test]
fn a_superscript_run_paints_at_its_own_size_on_the_common_baseline() {
    let fonts = fonts();
    let raised = r##"{"start":0,"end":2,"bold":true,"color":"#ff0000","baseline":"superscript"}"##;
    let lowered = r##"{"start":2,"end":4,"color":"#ff0000","baseline":"subscript"}"##;
    let level = r##"{"start":2,"end":4,"color":"#ff0000"}"##;
    assert_eq!(
        png(
            &fonts,
            vec![rich(json!({ "fontFamily": "Body" }), &[raised])]
        ),
        png(
            &fonts,
            vec![rich(json!({ "fontFamily": "Body" }), &[RED_BOLD])]
        )
    );
    assert_eq!(
        png(&fonts, vec![rich(json!({}), &[lowered])]),
        png(&fonts, vec![rich(json!({}), &[level])])
    );
}

#[test]
fn rotated_and_stacked_text_paints_as_without_runs() {
    let fonts = fonts();
    let cell = json!({ "x": 0.0, "y": 0.0, "w": WIDTH, "h": HEIGHT });
    for layout in [
        json!({ "rotationDeg": 90.0, "rotationBox": cell }),
        json!({ "stacked": true, "rotationBox": cell }),
    ] {
        assert_eq!(
            png(&fonts, vec![rich(layout.clone(), &[RED_BOLD_BODY])]),
            png(&fonts, vec![text(layout)])
        );
    }
}

#[test]
fn a_wrapped_command_paints_each_line_s_pieces_in_their_own_fonts() {
    let fonts = fonts();
    let ab = measure(&fonts, "Body", true, "AB");
    let cde = measure_at(&fonts, "Calibri", false, "CDE", 14.0);
    let fg = measure_at(&fonts, "Calibri", false, "FG", 14.0);
    let wrap = json!({ "width": cde + 1.0, "lineHeight": 16.0, "valign": "top" });
    let second = r##"{"start":3,"end":9,"fontSize":14.0,"color":"#0000ff"}"##;
    for (align, x) in [("left", 10.0), ("center", 80.0), ("right", 150.0)] {
        let left = |width: f32| match align {
            "left" => x,
            "center" => x - width / 2.0,
            _ => x - width,
        };
        let layout = json!({ "x": x, "y": 14.0, "align": align, "text": "AB CDE FG" });
        let layout = merged(layout, json!({ "wrap": wrap }));
        let painted = rich(layout, &[RED_BOLD_BODY, second]);
        let piece = |x: f32, y: f32, value: &str, style: Value| {
            text(merged(json!({ "x": x, "y": y, "text": value }), style))
        };
        let body = json!({ "fontFamily": "Body", "bold": true, "color": "#ff0000" });
        let larger = json!({ "fontSize": 14.0, "color": "#0000ff" });
        let pieces = vec![
            piece(left(ab), 14.0, "AB", body),
            piece(left(cde), 30.0 + 2.8, "CDE", larger.clone()),
            piece(left(fg), 30.0 + 16.0 * (14.0 / 11.0) + 2.8, "FG", larger),
        ];
        assert_eq!(png(&fonts, vec![painted]), png(&fonts, pieces), "{align}");
    }
}

fn mixed_wrap_list(row_height: f64, valign: VAlign) -> DisplayList {
    let spans = [(0, 5, 20.0), (5, 19, 11.0)];
    wrap_list("abcd abcd abcd abcd", &spans, row_height, valign)
}

/// A wrapped cell of 11 points whose `spans`, in bytes, are blue and of sizes of their own.
fn wrap_list(
    value: &str,
    spans: &[(u32, u32, f64)],
    row_height: f64,
    valign: VAlign,
) -> DisplayList {
    let at = CellRef::new(0, 0);
    let mut sheet = Sheet::new("Sheet1");
    sheet.col_widths.insert(0, 10.0);
    sheet.row_heights.insert(0, row_height);
    sheet.set_cell(
        at,
        Cell {
            value: CellValue::Text {
                value: value.into(),
            },
            style: Some(0),
            ..Cell::default()
        },
    );
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    workbook.styles.fonts.push(Font {
        name: Some("Calibri".into()),
        size_pt: Some(11.0),
        ..Font::default()
    });
    workbook.styles.cell_xfs.push(Xf {
        font: Some(0),
        alignment: Some(Alignment {
            v: Some(valign),
            wrap_text: true,
            ..Alignment::default()
        }),
        ..Xf::default()
    });
    let span = |start, end, size| {
        let mut style = RunStyle::default();
        style.name = Some("Calibri".into());
        style.size_pt = Some(size);
        style.color = Some(Color::Rgb("#0000ff".into()));
        RichRun::new(start, end, style)
    };
    let runs: Vec<_> = spans
        .iter()
        .map(|&(start, end, size)| span(start, end, size))
        .collect();
    let lookup = |cell| (cell == at).then_some(&runs[..]);
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: WIDTH,
        height: 100.0,
    };
    xlsx_render::build_display_list_with_text_runs(&workbook, SheetId(0), &viewport, Some(&lookup))
        .unwrap()
}

#[test]
fn mixed_size_wrapped_cells_send_visible_lines_to_the_native_painter() {
    let fonts = fonts();
    for (height, valign) in [(60.0, VAlign::Bottom), (20.0, VAlign::Top)] {
        let list = mixed_wrap_list(height, valign);
        let cmd = list
            .commands
            .iter()
            .find(|cmd| matches!(cmd, DrawCmd::Text { .. }))
            .unwrap();
        let DrawCmd::Text {
            y,
            text,
            font_size,
            wrap: Some(wrap),
            clip,
            ..
        } = cmd
        else {
            panic!("A1 must wrap");
        };
        let wire = serde_json::to_value(cmd).unwrap();
        assert!(wire["wrap"].get("maxLines").is_none());
        assert_eq!(
            *clip,
            Rect {
                x: 0.0,
                y: 0.0,
                w: list.grid.col_offsets[1],
                h: list.grid.row_offsets[1],
            }
        );
        let pieces = xlsx_render::run_pieces(cmd).unwrap();
        let mut measured = PieceWidths::new(piece_measure(&fonts));
        let lines = wrapped_lines(
            *y,
            *font_size,
            wrap,
            text,
            &pieces,
            &mut measured,
            Some(*clip),
        );
        let painted: Vec<String> = lines
            .iter()
            .map(|(_, line)| {
                line.iter()
                    .map(|piece| &text[piece.range.clone()])
                    .collect()
            })
            .collect();
        let expected = if valign == VAlign::Top {
            "abcd"
        } else {
            "abcd abcd abcd abcd"
        };
        assert_eq!(painted.join(" "), expected);

        let last_y = lines.last().unwrap().0;
        let raster = Pixmap::decode_png(&render_png_with_fonts(&list, &fonts).unwrap()).unwrap();
        let has_text = |rows: std::ops::Range<u32>| {
            rows.into_iter().any(|row| {
                (2..clip.w as u32 - 1).any(|col| raster.pixel(col, row).unwrap().red() < 100)
            })
        };
        assert!(last_y < clip.h);
        if valign == VAlign::Top {
            assert!(has_text(0..clip.h.floor() as u32));
            assert!(!has_text(clip.h.ceil() as u32 + 1..raster.height()));
        } else {
            for (baseline, _) in lines {
                let row = baseline as u32;
                assert!(has_text(row.saturating_sub(8)..row));
            }
        }
    }
}

fn wrapped_baselines(cmd: &DrawCmd) -> Vec<f32> {
    let DrawCmd::Text {
        y,
        text,
        font_size,
        wrap: Some(wrap),
        clip,
        ..
    } = cmd
    else {
        panic!("command must wrap");
    };
    let pieces = xlsx_render::run_pieces(cmd).unwrap();
    let mut measured = PieceWidths::new(
        |_: &str, _: &[xlsx_render::TextPiece], piece: &xlsx_render::TextPiece| {
            piece.range.len() as f32
        },
    );
    let clip = clipped_to_target(*clip, WIDTH as u32, HEIGHT as u32);
    wrapped_lines(*y, *font_size, wrap, text, &pieces, &mut measured, clip)
        .into_iter()
        .map(|(y, _)| y)
        .collect()
}

#[test]
fn a_line_is_no_higher_than_the_characters_seen_on_it() {
    let baselines = |value: &str, spans: &[(u32, u32, f64)]| {
        let list = wrap_list(value, spans, 200.0, VAlign::Top);
        let wrapped = |cmd: &&DrawCmd| matches!(cmd, DrawCmd::Text { .. });
        wrapped_baselines(list.commands.iter().find(wrapped).unwrap())
    };
    let sized = |spans: [(u32, u32); 3], middle: f64| {
        let sizes = [11.0, middle, 11.0];
        std::array::from_fn::<_, 3, _>(|at| (spans[at].0, spans[at].1, sizes[at]))
    };
    let behind_a_break = "א\n\u{301}x";
    let family = format!("אב 👨\u{200d}👩\u{200d}👧 {}", "ג".repeat(30));
    let end = family.len() as u32;
    for (value, unseen, seen) in [
        (
            behind_a_break,
            [(0, 2), (2, 3), (3, 6)],
            [(0, 2), (2, 5), (5, 6)],
        ),
        (
            &family,
            [(0, 9), (9, 23), (23, end)],
            [(0, 5), (5, 23), (23, end)],
        ),
    ] {
        let plain = baselines(value, &sized(unseen, 11.0));
        assert_eq!(plain.len(), 2, "{value:?}");
        assert_eq!(baselines(value, &sized(unseen, 48.0)), plain, "{value:?}");
        assert_ne!(baselines(value, &sized(seen, 48.0)), plain, "{value:?}");
    }
}

#[test]
fn mixed_wrapped_lines_align_by_the_last_lines_ascent_and_descent() {
    let ascent = 96.0 / 72.0 * 0.7;
    let descent = 96.0 / 72.0 * 0.2;
    let pitch = 20.0;
    for last_size in [5.0, 24.0] {
        for valign in [TextValign::Bottom, TextValign::Center] {
            let single_baseline = |size| match valign {
                TextValign::Bottom => HEIGHT - 2.0 - size * descent,
                TextValign::Center => (HEIGHT + size * (ascent - descent)) / 2.0,
                TextValign::Top => unreachable!(),
            };
            let cmd = text(json!({
                "text": "A\nB",
                "y": single_baseline(11.0),
                "wrap": { "width": 40.0, "lineHeight": pitch, "valign": valign },
                "runs": [{ "start": 2, "end": 3, "fontSize": last_size }],
            }));
            let baselines = wrapped_baselines(&cmd);
            assert_eq!(baselines.len(), 2, "{valign:?} at {last_size}pt");
            assert!(baselines[0] - 11.0 * ascent >= 0.0);
            assert!(baselines[0] + 11.0 * descent <= HEIGHT);
            let center_offset = if valign == TextValign::Center {
                pitch / 2.0
            } else {
                0.0
            };
            let expected = single_baseline(last_size) + center_offset;
            assert!((baselines[1] - expected).abs() < 1e-4, "{baselines:?}");
            let single = text(json!({
                "text": "B\nA",
                "y": single_baseline(11.0),
                "wrap": { "width": 40.0, "lineHeight": pitch, "valign": valign, "maxLines": 1 },
                "runs": [{ "start": 0, "end": 1, "fontSize": last_size }],
            }));
            let baselines = wrapped_baselines(&single);
            assert_eq!(baselines.len(), 1);
            assert!((baselines[0] - single_baseline(last_size)).abs() < 1e-4);
        }
    }
}

#[test]
fn mixed_wrapped_lines_are_limited_before_bottom_alignment() {
    let cmd = rich(
        json!({
            "text": "A\nB\nC",
            "y": 50.0,
            "wrap": { "width": 40.0, "lineHeight": 16.0, "valign": "bottom", "maxLines": 2 },
        }),
        &[r#"{"start":0,"end":1,"fontSize":12.0}"#],
    );
    let baselines = wrapped_baselines(&cmd);
    assert_eq!(baselines.len(), 2);
    assert!((baselines[1] - 50.0).abs() < 1e-4);
}

#[test]
fn uniform_run_sizes_different_from_the_base_use_the_old_baselines() {
    let cmd = rich(
        json!({
            "text": "A\nB\nC",
            "wrap": { "width": 40.0, "lineHeight": 16.0, "valign": "bottom", "maxLines": 2 },
        }),
        &[r#"{"start":0,"end":5,"fontSize":14.0}"#],
    );
    assert_eq!(wrapped_baselines(&cmd), [4.0, 20.0]);
}

#[test]
fn a_zero_or_overflowing_pitch_uses_the_old_baselines() {
    for (line_height, expected) in [(0.0, 20.0), (f32::MAX, f32::MAX)] {
        let cmd = rich(
            json!({
                "text": "A\nB",
                "fontSize": 1.0,
                "wrap": { "width": 40.0, "lineHeight": line_height, "valign": "top" },
            }),
            &[r#"{"start":0,"end":1,"fontSize":11.0}"#],
        );
        assert_eq!(wrapped_baselines(&cmd), [20.0, expected]);
    }
}

#[test]
fn a_long_mixed_wrap_only_calls_the_native_painter_for_visible_lines() {
    let cmd = rich(
        json!({
            "text": "a\n".repeat(2000),
            "y": 12.0,
            "clip": { "x": 0.0, "y": 0.0, "w": WIDTH, "h": 20.0 },
            "wrap": { "width": 40.0, "lineHeight": 20.0, "valign": "top" },
        }),
        &[r#"{"start":0,"end":1,"fontSize":12.0}"#],
    );
    let before = LINE_PAINTS.get();
    png(&fonts(), vec![cmd]);
    assert_eq!(LINE_PAINTS.get() - before, 1);
}

#[test]
fn single_size_wrapped_runs_keep_the_existing_native_line_limit_and_positions() {
    let fonts = fonts();
    let existing = json!({
        "text": "a\nb\nc",
        "wrap": { "width": 40.0, "lineHeight": 16.0, "valign": "bottom", "maxLines": 2 },
    });
    let painted = rich(
        existing.clone(),
        &[r##"{"start":4,"end":5,"fontSize":11.0,"color":"#ff0000"}"##],
    );
    assert!(xlsx_render::run_pieces(&painted).is_some());
    let expected = png(&fonts, vec![text(existing)]);
    assert_eq!(png(&fonts, vec![painted]), expected);
}

fn spill_list(neighbour: bool) -> DisplayList {
    let text = |value: &str| Cell {
        value: CellValue::Text {
            value: value.into(),
        },
        ..Cell::default()
    };
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(CellRef::new(0, 0), text("Sales figures rise"));
    if neighbour {
        sheet.set_cell(CellRef::new(0, 1), text("x"));
    }
    let mut workbook = Workbook::default();
    workbook.sheets.push(sheet);
    let coloured = |start, end, rgb: &str, bold| {
        let mut style = RunStyle::default();
        style.bold = Some(bold);
        style.color = Some(Color::Rgb(rgb.into()));
        RichRun::new(start, end, style)
    };
    let runs = [
        coloured(0, 5, "#ff0000", true),
        coloured(6, 13, "#0000ff", false),
    ];
    let lookup = |at: CellRef| (at == CellRef::new(0, 0)).then_some(&runs[..]);
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: WIDTH,
        height: HEIGHT,
    };
    xlsx_render::build_display_list_with_text_runs(&workbook, SheetId(0), &viewport, Some(&lookup))
        .unwrap()
}

fn rich_cell(list: &DisplayList) -> Option<(f32, xlsx_render::Rect, usize)> {
    list.commands.iter().find_map(|command| match command {
        DrawCmd::Text { x, clip, runs, .. } if !runs.is_empty() => Some((*x, *clip, runs.len())),
        _ => None,
    })
}

#[test]
fn a_rich_cell_spills_into_an_empty_neighbour_and_is_cut_at_a_filled_one() {
    let fonts = fonts();
    let (spill, cut) = (spill_list(false), spill_list(true));
    let (spill_cell, cut_cell) = (rich_cell(&spill), rich_cell(&cut));
    assert_eq!(
        (spill_cell.map(|cell| cell.2), cut_cell.map(|cell| cell.2)),
        (Some(2), Some(2))
    );
    let (Some((x, spill_clip, _)), Some((_, cut_clip, _))) = (spill_cell, cut_cell) else {
        unreachable!();
    };
    assert!(spill_clip.w > cut_clip.w, "{spill_clip:?} {cut_clip:?}");
    let edge = (cut_clip.x + cut_clip.w) as u32;
    let spilled = pixels(&fonts, spill.commands);
    let kept = pixels(&fonts, cut.commands);
    assert!(has_ink(&spilled, edge..WIDTH as u32, blue));
    assert!(!has_ink(&kept, edge..WIDTH as u32, red));
    assert!(!has_ink(&kept, edge..WIDTH as u32, blue));
    let sales = measure(&fonts, "Calibri", true, "Sales");
    let before = (x + sales + measure(&fonts, "Calibri", false, " ")).floor() as u32;
    assert!(before < edge, "{before} {edge}");
    for y in 0..kept.height() {
        for x in 0..before {
            assert_eq!(kept.pixel(x, y), spilled.pixel(x, y), "({x}, {y})");
        }
    }
    assert!(has_ink(&kept, 0..before, red));
}

#[test]
fn a_boundary_inside_a_ligature_combining_mark_or_surrogate_pair_paints_all_the_text() {
    let fonts = fonts();
    for (whole, end, first, rest) in [
        ("office", 2, "of", "fice"),
        ("e\u{301}x", 1, "e", "\u{301}x"),
        ("A😀B", 2, "A", "😀B"),
    ] {
        let painted = text(json!({
            "text": whole,
            "runs": [{ "start": 0, "end": end, "color": "#ff0000" }],
        }));
        let pieces = vec![
            text(json!({ "text": first, "color": "#ff0000" })),
            text(json!({ "x": 10.0 + measure(&fonts, "Calibri", false, first), "text": rest })),
        ];
        let ink = pixels(&fonts, vec![painted.clone()]);
        assert_eq!(png(&fonts, vec![painted]), png(&fonts, pieces), "{whole:?}");
        assert!(has_ink(&ink, 0..WIDTH as u32, red), "{whole:?}");
        assert!(has_ink(&ink, 0..WIDTH as u32, dark), "{whole:?}");
    }
}

#[test]
fn pieces_of_right_to_left_text_stand_in_the_order_they_are_seen() {
    let fonts = fonts();
    let run = |start, end, level| xlsx_render::TextRun {
        start,
        end,
        bidi_level: Some(level),
        ..Default::default()
    };
    let width = |part: &str| measure(&fonts, "Calibri", false, part);
    for (align, x) in [("left", 10.0), ("right", 150.0)] {
        let whole = "ab אבג cd";
        let mut painted = text(json!({ "text": whole, "x": x, "align": align }));
        let DrawCmd::Text { runs, .. } = &mut painted else {
            unreachable!()
        };
        *runs = vec![
            run(0, 3, 0),
            run(3, 4, 1),
            xlsx_render::TextRun {
                color: Some("#ff0000".into()),
                ..run(4, 5, 1)
            },
            run(5, 6, 1),
            run(6, 9, 0),
        ];
        let seen = [
            ("ab ", false),
            ("ג", false),
            ("ב", true),
            ("א", false),
            (" cd", false),
        ];
        let total: f32 = ["ab ", "א", "ב", "ג", " cd"]
            .iter()
            .map(|part| width(part))
            .sum();
        let mut pen = if align == "left" { x } else { x - total };
        let mut alone = Vec::new();
        for (part, is_red) in seen {
            let color = if is_red { "#ff0000" } else { "#000000" };
            alone.push(text(json!({ "text": part, "x": pen, "color": color })));
            pen += width(part);
        }
        assert_eq!(png(&fonts, vec![painted]), png(&fonts, alone), "{align}");
    }
}

#[test]
fn a_right_to_left_piece_knows_the_letters_of_its_line_it_joins_with() {
    let command = |level: u8| {
        let run = |start: u32, end: u32| json!({ "start": start, "end": end, "bidiLevel": level, "bold": start == 3 });
        text(json!({ "text": "مرحبا بك", "runs": [run(0, 3), run(3, 5), run(5, 8)] }))
    };
    let DrawCmd::Text { text, .. } = &command(1) else {
        unreachable!();
    };
    let pieces = xlsx_render::run_pieces(&command(1)).unwrap();
    let around = |line: &[xlsx_render::TextPiece], index: usize| {
        let around = super::in_line(text, line, &line[index]).around;
        (around.before.to_owned(), around.after.to_owned())
    };
    assert_eq!(around(&pieces, 0), (String::new(), "با بك".to_owned()));
    assert_eq!(around(&pieces, 1), ("مرح".to_owned(), " بك".to_owned()));
    assert_eq!(around(&pieces[..2], 1), ("مرح".to_owned(), String::new()));
    let left_to_right = xlsx_render::run_pieces(&command(2)).unwrap();
    assert_eq!(around(&left_to_right, 1), Default::default());
}

#[test]
fn a_joined_word_breaks_no_sooner_than_it_is_wide() {
    let mut fonts = fonts();
    let arabic = include_bytes!("../../../packages/fonts/assets/NotoSansArabic-Regular.ttf");
    fonts
        .register_font("Arabic", false, false, arabic.to_vec(), false, false)
        .unwrap();
    let (word, letter) = ("بب", "ب");
    let whole = measure(&fonts, "Arabic", false, word);
    let apart = 2.0 * measure(&fonts, "Arabic", false, letter);
    assert!(apart > whole + 1.0, "{apart} {whole}");
    let lines = |width: f32| {
        let command = text(json!({
            "text": word,
            "fontFamily": "Arabic",
            "wrap": { "width": width, "lineHeight": 20.0, "valign": "top" },
            "runs": [
                { "start": 0, "end": 1, "bidiLevel": 1, "color": "#ff0000" },
                { "start": 1, "end": 2, "bidiLevel": 1 },
            ],
        }));
        let DrawCmd::Text {
            y,
            font_size,
            wrap: Some(wrap),
            text,
            ..
        } = &command
        else {
            unreachable!();
        };
        let pieces = xlsx_render::run_pieces(&command).unwrap();
        assert_eq!(pieces.len(), 2);
        let together: f32 = pieces
            .iter()
            .map(|piece| fonts.measure_in_line(text, &pieces, piece))
            .sum();
        assert!((together - whole).abs() < 0.01, "{together} {whole}");
        let mut measured = PieceWidths::new(piece_measure(&fonts));
        wrapped_lines(*y, *font_size, wrap, text, &pieces, &mut measured, None).len()
    };
    assert_eq!(lines((whole + apart) / 2.0), 1);
    assert_eq!(lines(whole - 1.0), 2);
}

#[test]
fn letters_a_control_turns_round_are_painted_from_right_to_left() {
    let fonts = fonts();
    let run = |start: u32, end: u32, level: u8, color: &str| json!({ "start": start, "end": end, "bidiLevel": level, "color": color });
    let (black, red) = ("#000000", "#ff0000");
    let turned = text(json!({
        "text": "\u{202e}nmu\u{202c}",
        "runs": [run(0, 1, 0, black), run(1, 4, 1, red), run(4, 5, 0, black)],
    }));
    let seen = text(json!({ "text": "umn", "color": red }));
    assert_eq!(png(&fonts, vec![turned]), png(&fonts, vec![seen]));
}

#[test]
fn right_to_left_text_without_levels_paints_as_without_runs() {
    let fonts = fonts();
    for whole in ["שלום עולם", "abc אבג 123", "مرحبا"] {
        let plain = json!({ "text": whole });
        assert_eq!(
            png(&fonts, vec![rich(plain.clone(), &[RED_BOLD_BODY])]),
            png(&fonts, vec![text(plain)]),
            "{whole:?}"
        );
    }
}

#[test]
fn a_clip_narrower_than_the_runs_cuts_them_at_its_edge() {
    let fonts = fonts();
    let ab = measure(&fonts, "Body", true, "AB");
    let cd = measure(&fonts, "Calibri", false, "CD");
    let edge = (10.0 + ab + cd / 2.0).floor();
    let blue_run = r##"{"start":2,"end":4,"color":"#0000ff"}"##;
    let clipped = |w: f32| {
        let clip = json!({ "clip": { "x": 0.0, "y": 0.0, "w": w, "h": HEIGHT } });
        rich(clip, &[RED_BOLD_BODY, blue_run])
    };
    let cut = pixels(&fonts, vec![fill(edge, "#cccccc"), clipped(edge)]);
    let whole = pixels(&fonts, vec![fill(edge, "#cccccc"), clipped(WIDTH)]);
    let before = (10.0 + ab).floor() as u32;
    for y in 0..cut.height() {
        for x in edge as u32..cut.width() {
            let pixel = cut.pixel(x, y).unwrap();
            let rgb = (pixel.red(), pixel.green(), pixel.blue());
            assert_eq!(rgb, (0xcc, 0xcc, 0xcc), "({x}, {y})");
        }
        for x in 0..before {
            assert_eq!(cut.pixel(x, y), whole.pixel(x, y), "({x}, {y})");
        }
    }
    assert!(has_ink(&cut, 0..before, red));
    assert!(has_ink(&cut, (10.0 + ab).ceil() as u32..edge as u32, blue));
}

/// What painting `commands` adds on this thread to the commands entering the
/// run path, the span breaker's entries and the piece widths measured.
fn run_work(fonts: &RasterFonts, commands: Vec<DrawCmd>) -> (usize, u64, usize) {
    let (paths, measures) = crate::run_counts();
    let spans = xlsx_render::wrap::span_breaks();
    png(fonts, commands);
    let (paths_after, measures_after) = crate::run_counts();
    let spans_after = xlsx_render::wrap::span_breaks();
    (
        paths_after - paths,
        spans_after - spans,
        measures_after - measures,
    )
}

#[test]
fn text_without_runs_never_enters_the_run_path_or_the_span_breaker() {
    let fonts = fonts();
    let cell = json!({ "x": 0.0, "y": 0.0, "w": WIDTH, "h": HEIGHT });
    let wrap = json!({ "width": 20.0, "lineHeight": 16.0, "valign": "top" });
    let plain = vec![
        text(json!({})),
        text(json!({ "text": "AB CDE FG", "wrap": wrap.clone() })),
        text(json!({ "rotationDeg": 90.0, "rotationBox": cell.clone() })),
        text(json!({ "stacked": true, "rotationBox": cell })),
    ];
    assert_eq!(run_work(&fonts, plain), (0, 0, 0));
    let wrapped = rich(json!({ "text": "AB CDE FG", "wrap": wrap }), &[RED_BOLD]);
    let (paths, spans, _) = run_work(&fonts, vec![wrapped]);
    assert_eq!((paths, spans), (1, 1));
}

#[test]
fn a_wrapped_command_measures_each_piece_once() {
    let fonts = fonts();
    let wrap = json!({ "width": 1000.0, "lineHeight": 16.0, "valign": "top" });
    let blue_bold = r##"{"start":3,"end":5,"bold":true,"color":"#0000ff"}"##;
    let painted = rich(
        json!({ "text": "AB CD\nEF", "wrap": wrap }),
        &[RED_BOLD_BODY, blue_bold],
    );
    assert_eq!(run_work(&fonts, vec![painted]), (1, 1, 4));
}

#[test]
fn a_wrapped_line_from_right_to_left_breaks_where_it_is_painted_too_wide() {
    let fonts = fonts();
    let wide = |text: &str| measure(&fonts, "Body", false, text);
    // From left to right the stop moves under the T; in the other order the two do not meet.
    let (together, apart) = (wide("אT."), wide("א") + wide("T") + wide("."));
    assert!(apart > together + 0.5, "{together} {apart}");
    let wrapped = |width: f32| {
        let wrap = json!({ "width": width, "lineHeight": 18.0, "valign": "top" });
        let cell = json!({
            "x": 150.0, "align": "right", "text": "אT.", "fontFamily": "Body", "rtl": true, "wrap": wrap,
        });
        png(&fonts, vec![text(cell)])
    };
    let between = wrapped((together + apart) / 2.0);
    assert!(between == wrapped(together - 0.5));
    assert!(between != wrapped(apart + 0.5));
}
