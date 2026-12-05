#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use ooxml_drawingml::GeometryPathCommand as Command;
use pptx_edit::{ColorValue, DeckSession, EditCtx, EditError, PatternFill, ShapeFill};
use pptx_parse::{DeckWrite, PptxError, ShapeNode, ShapePatch, ShapeWrite, SlideWrite, parse_pptx};
use pptx_render::{Paint, Primitive, SlideRenderer, SurfaceDisplayList};

const SLIDE: &str = "ppt/slides/slide1.xml";
const UP: &str = r#"<a:pattFill prst="ltUpDiag"><a:fgClr><a:srgbClr val="112233"/></a:fgClr><a:bgClr><a:srgbClr val="DDEEFF"/></a:bgClr></a:pattFill>"#;
const DOWN: &str = r#"<a:pattFill prst="ltDnDiag"><a:fgClr><a:srgbClr val="112233"/></a:fgClr><a:bgClr><a:srgbClr val="DDEEFF"/></a:bgClr></a:pattFill>"#;
const SOLID: &str = r#"<a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill>"#;
const PARENT_FILL: &str = r#"<a:solidFill><a:srgbClr val="CC2200"/></a:solidFill>"#;
const PLACEHOLDER: &str = r#"<p:ph type="body" idx="1"/>"#;
const PX_PER_POINT: f64 = 96.0 / 72.0;

fn deck(shapes: &str, parent_shapes: &str, backgrounds: [&str; 3]) -> Vec<u8> {
    let source = support::deck(&[(shapes, false)], "", "", parent_shapes, None);
    let mut parts = ooxml_opc::unzip_parts(&source).unwrap();
    for (name, bytes) in &mut parts {
        let xml = match name.as_str() {
            "ppt/presentation.xml" => std::str::from_utf8(bytes).unwrap().replace(
                r#"cx="9144000" cy="5143500""#,
                r#"cx="12192000" cy="6858000""#,
            ),
            SLIDE | support::LAYOUT | support::MASTER => {
                let index = match name.as_str() {
                    SLIDE => 0,
                    support::LAYOUT => 1,
                    _ => 2,
                };
                let fill = backgrounds[index];
                if fill.is_empty() {
                    continue;
                }
                std::str::from_utf8(bytes).unwrap().replacen(
                    "<p:spTree>",
                    &format!("<p:bg><p:bgPr>{fill}<a:effectLst/></p:bgPr></p:bg><p:spTree>"),
                    1,
                )
            }
            _ => continue,
        };
        *bytes = xml.into_bytes();
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn shape(id: u32, x: i64, rotation: i64, placeholder: &str, fill: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Shape {id}"/><p:cNvSpPr/><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm rot="{rotation}"><a:off x="{x}" y="508000"/><a:ext cx="508000" cy="762000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>{fill}<a:ln><a:noFill/></a:ln></p:spPr><p:style><a:fillRef idx="1"><a:srgbClr val="00CC00"/></a:fillRef></p:style></p:sp>"#
    )
}

fn with_theme(source: &[u8]) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(source).unwrap();
    let (_, relationships) = parts
        .iter_mut()
        .find(|(name, _)| name == "ppt/slideMasters/_rels/slideMaster1.xml.rels")
        .unwrap();
    *relationships = std::str::from_utf8(relationships)
        .unwrap()
        .replace(
            "</Relationships>",
            r#"<Relationship Id="theme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>"#,
        )
        .into_bytes();
    parts.push((
        "ppt/theme/theme1.xml".to_owned(),
        br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Partial"><a:accent1><a:srgbClr val="112233"/></a:accent1></a:clrScheme></a:themeElements></a:theme>"#.to_vec(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn render(source: &[u8]) -> SurfaceDisplayList {
    let session = DeckSession::open(source, 1).unwrap();
    SlideRenderer::new()
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap()
        .display_list
}

fn solid(color: &str) -> Paint {
    Paint::Solid {
        color: color.to_owned(),
    }
}

fn hatch_pair(primitives: &[Primitive]) -> &Primitive {
    let [
        Primitive::Shape {
            path: base,
            fill: bg,
            clip: None,
            stroke: None,
            ..
        },
        hatch @ Primitive::Shape {
            clip: Some(clip),
            fill: fg,
            stroke: None,
            ..
        },
    ] = primitives
    else {
        panic!("expected one solid base and one clipped hatch");
    };
    assert_eq!(base, clip);
    assert_eq!(bg.as_ref(), Some(&solid("#DDEEFF")));
    assert_eq!(fg.as_ref(), Some(&solid("#112233")));
    hatch
}

fn diagonal_points(hatch: &Primitive, across: impl Fn(f64, f64) -> f64) -> Vec<f64> {
    let Primitive::Shape {
        x,
        y,
        w,
        h,
        path,
        transform,
        ..
    } = hatch
    else {
        unreachable!();
    };
    let (sin, cos) = f64::from(transform.rotation_deg).to_radians().sin_cos();
    let (x, y, w, h) = (f64::from(*x), f64::from(*y), f64::from(*w), f64::from(*h));
    path.iter()
        .filter_map(|command| {
            let (u, v) = match *command {
                Command::Move { x, y } | Command::Line { x, y } => (x, y),
                _ => return None,
            };
            let dx = (u - 0.5) * w;
            let dy = (v - 0.5) * h;
            let world_x = x + w / 2.0 + dx * cos - dy * sin;
            let world_y = y + h / 2.0 + dx * sin + dy * cos;
            Some(across(world_x, world_y) / PX_PER_POINT)
        })
        .collect()
}

fn assert_background_bands(display: &SurfaceDisplayList, count: usize, period: f64, width: f64) {
    assert_eq!((display.width, display.height), (1280.0, 720.0));
    let hatch = hatch_pair(&display.primitives);
    let Primitive::Shape { path, .. } = hatch else {
        unreachable!();
    };
    assert_eq!(path.len(), count * 5);
    assert!(path.as_chunks::<5>().0.iter().all(|band| matches!(
        band,
        [
            Command::Move { .. },
            Command::Line { .. },
            Command::Line { .. },
            Command::Line { .. },
            Command::Close
        ]
    )));
    let points = diagonal_points(hatch, |x, y| x + y);
    for (index, band) in points.as_chunks::<4>().0.iter().enumerate() {
        let edge = (period - width) / 2.0 + period * index as f64;
        for (actual, expected) in band.iter().zip([edge, edge, edge + width, edge + width]) {
            assert!((actual - expected).abs() < 1e-8);
        }
    }
}

#[test]
fn pattern_backgrounds_parse_at_all_levels_and_save_untouched() {
    let scheme = UP.replace(
        r#"<a:srgbClr val="112233"/>"#,
        r#"<a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr>"#,
    );
    let default_preset = UP.replace(r#" prst="ltUpDiag""#, "");
    let source = deck(
        &shape(2, 0, 0, "", UP),
        "",
        [&scheme, &default_preset, DOWN],
    );
    let session = DeckSession::open(&source, 1).unwrap();
    let package = session.package();
    let [slide, layout, master] = [
        package.slides[0].background.as_ref().unwrap(),
        package.layouts[0].background.as_ref().unwrap(),
        package.masters[0].background.as_ref().unwrap(),
    ];
    for fill in [slide, layout, master] {
        assert_eq!(fill.fill_type, "pattern");
        assert_eq!(fill.color, None);
        assert_eq!(fill.gradient, None);
    }
    let slide = slide.pattern.as_ref().unwrap();
    assert_eq!(slide.preset, "ltUpDiag");
    assert_eq!(slide.fg.theme_color.as_deref(), Some("accent1"));
    assert_eq!(
        slide.fg.transforms,
        [ooxml_drawingml::ColorTransform::Alpha(0.5)]
    );
    assert_eq!(slide.bg.rgb.as_deref(), Some("DDEEFF"));
    let layout = layout.pattern.as_ref().unwrap();
    assert_eq!(layout.preset, "pct5");
    assert_eq!(layout.fg.rgb.as_deref(), Some("112233"));
    assert_eq!(layout.bg.rgb.as_deref(), Some("DDEEFF"));
    assert_eq!(master.pattern.as_ref().unwrap().preset, "ltDnDiag");

    let saved = session.save().unwrap();
    let before = ooxml_opc::unzip_parts(&source).unwrap();
    let after = ooxml_opc::unzip_parts(&saved).unwrap();
    for part in [SLIDE, support::LAYOUT, support::MASTER] {
        assert_eq!(
            before.iter().find(|(name, _)| name == part),
            after.iter().find(|(name, _)| name == part),
        );
    }
}

#[test]
fn missing_or_unsupported_pattern_colors_keep_the_legacy_parse_and_paint() {
    let parent = shape(5, 0, 0, PLACEHOLDER, PARENT_FILL);
    let no_fill = shape(2, 0, 0, PLACEHOLDER, "<a:noFill/>");
    let expected = render(&deck(&no_fill, &parent, ["", PARENT_FILL, ""]));
    for pattern in [
        "<a:pattFill/>".to_owned(),
        UP.replace(r#"<a:fgClr><a:srgbClr val="112233"/></a:fgClr>"#, ""),
        UP.replace(r#"<a:bgClr><a:srgbClr val="DDEEFF"/></a:bgClr>"#, ""),
        UP.replace(
            r#"<a:srgbClr val="112233"/>"#,
            r#"<a:scrgbClr r="50000" g="0" b="0"/>"#,
        ),
        UP.replace(
            r#"<a:srgbClr val="DDEEFF"/>"#,
            r#"<a:hslClr hue="0" sat="50000" lum="50000"/>"#,
        ),
    ] {
        let authored = shape(2, 0, 0, PLACEHOLDER, &pattern);
        let source = deck(&authored, &parent, [&pattern, PARENT_FILL, ""]);
        let package = parse_pptx(&source).unwrap();
        let slide = &package.slides[0];
        assert!(slide.background.is_none());
        let ShapeNode::Shape(shape) = &slide.shapes[0] else {
            unreachable!();
        };
        assert!(shape.fill.is_none());
        assert!(shape.style.as_ref().unwrap().fill_disabled);
        assert_eq!(render(&source), expected, "{pattern}");
    }
}

#[test]
fn pattern_paint_requires_resolved_opaque_colors_even_when_the_colors_match() {
    let parent = shape(5, 0, 0, PLACEHOLDER, PARENT_FILL);
    let no_fill = shape(2, 0, 0, PLACEHOLDER, "<a:noFill/>");
    let expected = render(&with_theme(&deck(&no_fill, &parent, ["", PARENT_FILL, ""])));
    let replace_rgb = |rgb, color| UP.replace(rgb, color);
    for pattern in [
        replace_rgb(r#"<a:srgbClr val="112233"/>"#, r#"<a:schemeClr val="phClr"/>"#),
        replace_rgb(r#"<a:srgbClr val="112233"/>"#, r#"<a:schemeClr val="unknown"/>"#),
        replace_rgb(
            r#"<a:srgbClr val="112233"/>"#,
            r#"<a:srgbClr val="112233"><a:alpha val="99999"/></a:srgbClr>"#,
        ),
        replace_rgb(
            r#"<a:srgbClr val="DDEEFF"/>"#,
            r#"<a:srgbClr val="DDEEFF"><a:alpha val="50000"/></a:srgbClr>"#,
        ),
        r#"<a:pattFill prst="pct50"><a:fgClr><a:schemeClr val="phClr"/></a:fgClr><a:bgClr><a:schemeClr val="phClr"/></a:bgClr></a:pattFill>"#.to_owned(),
    ] {
        let authored = shape(2, 0, 0, PLACEHOLDER, &pattern);
        let source = with_theme(&deck(&authored, &parent, [&pattern, PARENT_FILL, ""]));
        assert_eq!(render(&source), expected, "{pattern}");
    }
    let scheme = replace_rgb(
        r#"<a:srgbClr val="112233"/>"#,
        r#"<a:schemeClr val="accent1"/>"#,
    );
    let defined = render(&with_theme(&deck("", "", [&scheme, "", ""])));
    hatch_pair(&defined.primitives);
}

#[test]
fn a_pattern_background_wins_at_each_level_and_repeats_every_four_points() {
    for level in 0..3 {
        let mut backgrounds = ["", "", ""];
        backgrounds[level] = UP;
        backgrounds[level + 1..].fill(PARENT_FILL);
        assert_background_bands(&render(&deck("", "", backgrounds)), 375, 4.0, 1.0);
    }
}

#[test]
fn wide_up_diagonal_background_has_three_point_bands_every_eight_points() {
    let wide = UP.replace("ltUpDiag", "wdUpDiag");
    let display = render(&deck("", "", [&wide, "", ""]));
    assert_background_bands(&display, 188, 8.0, 3.0);
}

#[test]
fn a_hatch_over_budget_keeps_its_ground_and_allows_later_hatches() {
    let source = deck(&shape(2, 0, 0, "", UP), "", [UP, "", ""]);
    let session = DeckSession::open(&source, 1).unwrap();
    let mut snapshot = session.snapshot().unwrap();
    snapshot.width_emu = 15_240_000_000;
    let display = SlideRenderer::new()
        .layout_slide(session.package(), &snapshot, 0)
        .unwrap()
        .display_list;
    assert!(matches!(
        &display.primitives[0],
        Primitive::Shape { object_id: 0, fill: Some(fill), clip: None, .. }
            if *fill == solid("#DDEEFF")
    ));
    hatch_pair(&display.primitives[1..]);
}

#[test]
fn reaching_the_shape_limit_preserves_the_pattern_ground() {
    let source = deck(&shape(2, 0, 0, "", UP), "", ["", "", ""]);
    let session = DeckSession::open(&source, 1).unwrap();
    let mut snapshot = session.snapshot().unwrap();
    let shapes = &mut snapshot.slides[0].shapes;
    let mut hidden = shapes[0].clone();
    hidden.hidden = true;
    drop(shapes.splice(..0, std::iter::repeat_n(hidden, 19_999)));
    let display = SlideRenderer::new()
        .layout_slide(session.package(), &snapshot, 0)
        .unwrap()
        .display_list;
    assert!(matches!(
        display.primitives.as_slice(),
        [Primitive::Shape { fill: Some(fill), clip: None, .. }] if *fill == solid("#DDEEFF")
    ));
}

#[test]
fn shape_patterns_beat_placeholder_and_fill_ref_and_stay_aligned_after_rotation() {
    let shapes = shape(2, 0, 0, PLACEHOLDER, DOWN) + &shape(3, 698_500, 5_400_000, "", DOWN);
    let parent = shape(5, 0, 0, PLACEHOLDER, PARENT_FILL);
    let source = deck(&shapes, &parent, ["", "", ""]);
    let package = parse_pptx(&source).unwrap();
    for node in &package.slides[0].shapes {
        let ShapeNode::Shape(shape) = node else {
            unreachable!();
        };
        let fill = shape.fill.as_ref().unwrap();
        assert_eq!(fill.pattern.as_ref().unwrap().preset, "ltDnDiag");
        let style = shape.style.as_ref().unwrap();
        assert!(style.fill.is_some());
        assert!(!style.fill_disabled);
    }

    let display = render(&source);
    assert_eq!(display.primitives.len(), 4);
    for pair in display.primitives.as_chunks::<2>().0 {
        let hatch = hatch_pair(pair);
        let Primitive::Shape {
            clip: Some(clip), ..
        } = hatch
        else {
            unreachable!();
        };
        assert!(
            clip.iter()
                .any(|command| matches!(command, Command::Cubic { .. }))
        );
        let points = diagonal_points(hatch, |x, y| x - y);
        for band in points.as_chunks::<4>().0.iter() {
            assert!((band[0] - band[1]).abs() < 1e-5);
            assert!((band[2] - band[0] - 1.0).abs() < 1e-5);
            let phase = (band[0] - 1.5) / 4.0;
            assert!((phase - phase.round()).abs() < 1e-5);
        }
    }
}

#[test]
fn connector_shapes_and_shapes_with_multiple_paths_keep_the_legacy_paint() {
    let basic = shape(2, 0, 0, "", UP);
    let connector = basic
        .replace("<p:sp>", "<p:cxnSp>")
        .replace("</p:sp>", "</p:cxnSp>")
        .replace("p:nvSpPr", "p:nvCxnSpPr")
        .replace("p:cNvSpPr", "p:cNvCxnSpPr");
    let path = r#"<a:path w="100" h="100"><a:moveTo><a:pt x="50" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:lnTo><a:pt x="0" y="100"/></a:lnTo><a:close/></a:path>"#;
    let custom = format!("<a:custGeom><a:pathLst>{path}{path}</a:pathLst></a:custGeom>");
    let multipath = basic.replace(
        r#"<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>"#,
        &custom,
    );
    for actual in [
        connector,
        basic.replace("ellipse", "straightConnector1"),
        basic.replace("ellipse", "bentConnector3"),
        basic.replace("ellipse", "curvedConnector3"),
        basic.replace("ellipse", "line"),
        multipath,
    ] {
        let expected = actual.replace(UP, "<a:noFill/>");
        assert_eq!(
            render(&deck(&actual, "", ["", "", ""])),
            render(&deck(&expected, "", ["", "", ""])),
        );
    }
}

#[test]
fn a_single_closed_shape_paints_ground_with_shadow_then_hatch_then_stroke() {
    let rect = shape(2, 0, 0, "", UP)
        .replace("ellipse", "rect")
        .replace(
            "<a:ln><a:noFill/></a:ln>",
            r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:ln><a:effectLst><a:outerShdw dist="38100"><a:srgbClr val="223344"/></a:outerShdw></a:effectLst>"#,
        );
    let display = render(&deck(&rect, "", ["", "", ""]));
    let [
        Primitive::Shape {
            path: ground,
            fill: Some(bg),
            shadow: Some(_),
            stroke: None,
            ..
        },
        Primitive::Shape {
            clip: Some(clip),
            fill: Some(fg),
            shadow: None,
            stroke: None,
            ..
        },
        Primitive::Shape {
            path: outline,
            fill: None,
            shadow: None,
            stroke: Some(stroke),
            ..
        },
    ] = display.primitives.as_slice()
    else {
        panic!("expected ground, clipped hatch, and stroke");
    };
    assert_eq!(ground, clip);
    assert_eq!(ground, outline);
    assert_eq!(*bg, solid("#DDEEFF"));
    assert_eq!(*fg, solid("#112233"));
    assert_eq!(stroke.color, "#ABCDEF");
}

#[test]
fn unsupported_shape_patterns_paint_as_explicit_no_fill() {
    let parent = shape(5, 0, 0, PLACEHOLDER, PARENT_FILL);
    let expected = deck(
        &shape(2, 0, 0, PLACEHOLDER, "<a:noFill/>"),
        &parent,
        ["", "", ""],
    );
    let expected = render(&expected);
    for preset in ["pct50", "narHorz"] {
        let unsupported = UP.replace("ltUpDiag", preset);
        let actual = deck(
            &shape(2, 0, 0, PLACEHOLDER, &unsupported),
            &parent,
            ["", "", ""],
        );
        assert_eq!(render(&actual), expected);
    }
}

#[test]
fn unsupported_background_patterns_fall_through_as_if_absent() {
    let expected = render(&deck("", "", ["", "", PARENT_FILL]));
    for preset in ["pct50", "narHorz"] {
        let unsupported = UP.replace("ltUpDiag", preset);
        let actual = deck("", "", [&unsupported, &unsupported, PARENT_FILL]);
        assert_eq!(render(&actual), expected);
    }
}

#[test]
fn a_pictures_shape_properties_keep_their_unsupported_fill_barrier() {
    let picture = format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="762000"/></a:xfrm>{UP}</p:spPr></p:pic>"#
    );
    let package = parse_pptx(&deck(&picture, "", ["", "", ""])).unwrap();
    let ShapeNode::Picture(picture) = &package.slides[0].shapes[0] else {
        unreachable!();
    };
    assert!(picture.fill.is_none());
    assert!(picture.style.as_ref().unwrap().fill_disabled);
}

#[test]
fn equal_pattern_colors_are_identical_to_a_solid_fill_even_for_other_presets() {
    let expected = render(&deck(&shape(2, 0, 0, "", SOLID), "", [SOLID, "", ""]));
    for preset in ["ltUpDiag", "ltDnDiag", "wdUpDiag", "pct5"] {
        let pattern = UP.replace("ltUpDiag", preset).replace("112233", "DDEEFF");
        let source = deck(&shape(2, 0, 0, "", &pattern), "", [&pattern, "", ""]);
        assert_eq!(render(&source), expected);
    }
}

#[test]
fn shape_fills_without_patterns_keep_their_json() {
    let json = r#"{"type":"solid","color":{"rgb":"DDEEFF"}}"#;
    let fill: ShapeFill = serde_json::from_str(json).unwrap();
    assert_eq!(serde_json::to_string(&fill).unwrap(), json);
}

#[test]
fn source_patterns_stay_out_of_the_crdt_but_render_and_save_with_the_source() {
    let source = deck(&shape(2, 0, 0, "", UP), "", [UP, UP, UP]);
    let legacy_xml = deck(
        &shape(2, 0, 0, "", "<a:pattFill/>"),
        "",
        ["<a:pattFill/>"; 3],
    );
    let legacy =
        DeckSession::from_package_with_source(parse_pptx(&legacy_xml).unwrap(), &source, 1)
            .unwrap();
    let current = DeckSession::open(&source, 1).unwrap();
    let update = legacy.encode_state_as_update_v1();
    assert_eq!(current.encode_state_as_update_v1(), update);
    assert_eq!(current.snapshot().unwrap(), legacy.snapshot().unwrap());
    let session = DeckSession::open_from_update_with_source(&update, &source, 2).unwrap();
    let snapshot = session.snapshot().unwrap();
    assert_eq!(snapshot, legacy.snapshot().unwrap());
    assert!(snapshot.slides[0].shapes[0].fill.is_none());
    assert!(snapshot.slides[0].background.is_none());
    let display = SlideRenderer::new()
        .layout_slide(session.package(), &snapshot, 0)
        .unwrap()
        .display_list;
    hatch_pair(&display.primitives[..2]);
    hatch_pair(&display.primitives[2..]);
    let saved = session.save().unwrap();
    let original = ooxml_opc::unzip_parts(&source).unwrap();
    let saved = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(
        original.iter().find(|(name, _)| name == SLIDE),
        saved.iter().find(|(name, _)| name == SLIDE),
    );
}

fn authored_pattern(preset: &str) -> ShapeFill {
    ShapeFill {
        pattern: Some(PatternFill {
            preset: preset.to_owned(),
            fg: ColorValue {
                theme_color: Some("accent1".to_owned()),
                transforms: vec![ooxml_drawingml::ColorTransform::Alpha(0.5)],
                ..ColorValue::default()
            },
            bg: ColorValue::from_attribute("DDEEFF"),
        }),
        ..ShapeFill::named("pattern")
    }
}

fn write_shape_fill(source: &[u8], fill: ShapeFill) -> Result<Vec<u8>, PptxError> {
    pptx_parse::write_pptx_with_edits(
        &parse_pptx(source).unwrap(),
        &DeckWrite {
            slides: vec![SlideWrite::Patch {
                part_path: SLIDE.to_owned(),
                shapes: vec![ShapeWrite::Patch {
                    source_index: 0,
                    patch: Box::new(ShapePatch {
                        fill: Some(fill),
                        ..ShapePatch::default()
                    }),
                }],
                background: None,
                layout_part_path: None,
            }],
            comments: None,
            notes: None,
        },
    )
}

#[test]
fn writing_a_shape_fill_and_setting_a_slide_background_round_trip_the_pattern() {
    let source = deck(&shape(2, 0, 0, "", SOLID), "", ["", "", ""]);
    let fill = authored_pattern("ltUpDiag");
    let saved = write_shape_fill(&source, fill.clone()).unwrap();
    let session = DeckSession::open(&saved, 1).unwrap();
    let snapshot = session.snapshot().unwrap();
    assert!(snapshot.slides[0].shapes[0].fill.is_none());
    session
        .set_slide_background(
            &EditCtx::local("pattern"),
            &snapshot.slides[0].id,
            Some(&fill),
        )
        .unwrap();
    let saved = session.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let (_, xml) = parts.iter().find(|(name, _)| name == SLIDE).unwrap();
    let xml = std::str::from_utf8(xml).unwrap();
    assert_eq!(xml.matches(r#"<a:pattFill prst="ltUpDiag">"#).count(), 2);
    assert_eq!(
        xml.matches(r#"<a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr>"#)
            .count(),
        2
    );
    let package = parse_pptx(&saved).unwrap();
    let ShapeNode::Shape(shape) = &package.slides[0].shapes[0] else {
        unreachable!();
    };
    assert_eq!(shape.fill.as_ref(), Some(&fill));
    assert_eq!(package.slides[0].background.as_ref(), Some(&fill));
}

#[test]
fn fill_edits_reject_unknown_presets_and_invalid_colors() {
    let source = deck(&shape(2, 0, 0, "", SOLID), "", ["", "", ""]);
    let session = DeckSession::open(&source, 1).unwrap();
    let snapshot = session.snapshot().unwrap();
    let mut invalid_color = authored_pattern("ltUpDiag");
    invalid_color.pattern.as_mut().unwrap().bg = ColorValue::from_attribute("bogus");
    for fill in [authored_pattern("bogus"), invalid_color] {
        assert!(matches!(
            session.set_slide_background(
                &EditCtx::local("pattern"),
                &snapshot.slides[0].id,
                Some(&fill)
            ),
            Err(EditError::InvalidFill(_))
        ));
        assert!(write_shape_fill(&source, fill).is_err());
    }
    assert_eq!(session.snapshot().unwrap(), snapshot);
}
