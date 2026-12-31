use pptx_edit::{DeckSession, EditCtx, LineEnd, ShapeStroke};
use pptx_render::{Paint, Primitive, SlideRenderer, Stroke, StrokeEnd, SurfaceDisplayList};

const MATRIX: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/style-matrix-deck.pptx");
const MASTER: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/master-style-deck.pptx");
const LINE_ENDS: &[u8] = include_bytes!("fixtures/line-ends.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn render(session: &DeckSession) -> SurfaceDisplayList {
    render_index(session, 0)
}

fn render_index(session: &DeckSession, index: usize) -> SurfaceDisplayList {
    let mut renderer = SlideRenderer::new();
    for bold in [false, true] {
        renderer.register_font("Arial", bold, false, FONT).unwrap();
    }
    renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), index)
        .unwrap()
        .display_list
}

fn shape<'a>(list: &'a SurfaceDisplayList, name: &str) -> (Option<&'a Paint>, Option<&'a Stroke>) {
    list.primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Shape {
                name: actual,
                shape_id: Some(id),
                fill,
                stroke,
                ..
            } if actual == name && id.starts_with("slide:") => {
                Some((fill.as_ref(), stroke.as_ref()))
            }
            _ => None,
        })
        .unwrap_or_else(|| panic!("missing {name}"))
}

fn solid(value: &str) -> Option<Paint> {
    Some(Paint::Solid {
        color: value.to_owned(),
    })
}

fn matrix_stroke(color: &str) -> Stroke {
    Stroke {
        color: color.to_owned(),
        width: 3.0,
        dashed: true,
        dash_style: Some("dash".to_owned()),
        paint: None,
        join: Some("bevel".to_owned()),
        head_end: Some(StrokeEnd {
            kind: "triangle".to_owned(),
            width: 15.0,
            length: 6.0,
        }),
        tail_end: Some(StrokeEnd {
            kind: "oval".to_owned(),
            width: 6.0,
            length: 15.0,
        }),
    }
}

#[test]
fn theme_matrix_renders_reference_colours_indices_and_explicit_line_defaults() {
    let session = DeckSession::open(MATRIX, 8010).unwrap();
    let list = render(&session);
    for name in ["PictureLine", "MasterPictureLine"] {
        let stroke = list.primitives.iter().find_map(|p| match p {
            Primitive::Image {
                name: actual,
                stroke,
                ..
            } if actual == name => stroke.as_ref(),
            _ => None,
        });
        assert_eq!(stroke, Some(&matrix_stroke("#CDEFAB")), "{name}");
    }

    for (name, color) in [
        ("FillRef3", "#464646"),
        ("FillRef1001", "#494949"),
        ("FillRef1002", "#556677"),
        ("ExplicitFill", "#112233"),
    ] {
        assert_eq!(shape(&list, name).0, solid(color).as_ref(), "{name}");
    }
    for name in [
        "FillRef0",
        "FillRef1000",
        "ExplicitNoFill",
        "UnsupportedFill",
        "LineSlot2",
    ] {
        assert_eq!(shape(&list, name), (None, None), "{name}");
    }
    let Some(Paint::Gradient {
        stops, angle_deg, ..
    }) = shape(&list, "Gradient2").0
    else {
        panic!("missing gradient")
    };
    assert_eq!(*angle_deg, Some(90.0));
    assert_eq!(
        stops
            .iter()
            .map(|s| (s.position, s.color.as_str()))
            .collect::<Vec<_>>(),
        [(0.0, "#464646"), (0.5, "#123456"), (1.0, "#494949")]
    );
    for (name, expected) in [
        ("LnRef3", matrix_stroke("#0F9ED5")),
        (
            "WidthOnly",
            Stroke {
                color: "#464646".to_owned(),
                width: 4.0,
                dashed: false,
                dash_style: None,
                paint: None,
                join: None,
                head_end: None,
                tail_end: None,
            },
        ),
        ("ExplicitLineColour", matrix_stroke("#112233")),
    ] {
        assert_eq!(shape(&list, name).1, Some(&expected), "{name}");
    }
}

#[test]
fn a_placeholders_own_style_outranks_what_it_inherits() {
    let list = render(&DeckSession::open(MATRIX, 8011).unwrap());
    for name in ["Placeholder50", "Placeholder51", "Placeholder52"] {
        assert_eq!(
            shape(&list, name),
            (solid("#12506D").as_ref(), Some(&matrix_stroke("#156082"))),
            "{name}"
        );
    }
    let inherited = render_index(&DeckSession::open(MATRIX, 8014).unwrap(), 1);
    for (name, color) in [
        ("PhOwnStyle", "#A02B93"),
        ("PhInheritStyle", "#4EA72E"),
        ("PhInheritFill", "#00FF00"),
    ] {
        assert_eq!(shape(&inherited, name).0, solid(color).as_ref(), "{name}");
    }
}

#[test]
fn a_style_reference_to_slot_zero_keeps_the_inherited_paint() {
    let mut parts = ooxml_opc::unzip_parts(MATRIX).unwrap();
    for (path, bytes) in &mut parts {
        if path == "ppt/slides/slide2.xml" {
            *bytes = String::from_utf8(bytes.clone())
                .unwrap()
                .replace(r#"<a:fillRef idx="1">"#, r#"<a:fillRef idx="0">"#)
                .into_bytes();
        }
    }
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let list = render_index(&DeckSession::open(&bytes, 8017).unwrap(), 1);
    assert_eq!(shape(&list, "PhOwnStyle").0, solid("#00FF00").as_ref());
}

#[test]
fn master_shapes_render_theme_fills() {
    let list = render(&DeckSession::open(MASTER, 8012).unwrap());
    let fills: Vec<_> = list
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Shape {
                shape_id: Some(id),
                fill: Some(Paint::Solid { color }),
                ..
            } => Some((id.split(':').next().unwrap(), color.as_str())),
            _ => None,
        })
        .collect();
    assert!(fills.contains(&("master", "#000000")));
    assert!(fills.contains(&("slide", "#FF0000")));
    assert_eq!(
        shape(&list, "Oval 3").1,
        Some(&Stroke {
            color: "#042433".to_owned(),
            width: 2.0,
            dashed: false,
            dash_style: None,
            paint: None,
            join: Some("miter".to_owned()),
            head_end: None,
            tail_end: None,
        })
    );
}

#[test]
fn edited_outlines_override_the_resolved_style() {
    let session = DeckSession::open(MATRIX, 8013).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let target = slide.shapes.iter().find(|s| s.name == "WidthOnly").unwrap();
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &target.id,
            &ShapeStroke {
                color: None,
                width_pt: Some(1.5),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    assert_eq!(
        shape(&render(&session), "WidthOnly").1,
        Some(&Stroke {
            color: "#000000".to_owned(),
            width: 2.0,
            dashed: false,
            dash_style: None,
            paint: None,
            join: None,
            head_end: None,
            tail_end: None,
        })
    );
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &target.id,
            &ShapeStroke {
                color: Some("#FEDCBA".to_owned()),
                width_pt: Some(1.5),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let list = render(&session);
    assert_eq!(
        shape(&list, "WidthOnly").1,
        Some(&Stroke {
            color: "#FEDCBA".to_owned(),
            width: 2.0,
            dashed: false,
            dash_style: None,
            paint: None,
            join: None,
            head_end: None,
            tail_end: None,
        })
    );
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &target.id,
            &ShapeStroke::default(),
        )
        .unwrap();
    assert_eq!(shape(&render(&session), "WidthOnly").1, None);
}

#[test]
fn theme_reference_and_style_alpha_reach_fills_gradients_and_outlines() {
    for (style_alpha, suffix) in [(false, "80"), (true, "40")] {
        let mut parts = ooxml_opc::unzip_parts(MATRIX).unwrap();
        for (path, bytes) in &mut parts {
            if path == "ppt/slides/slide1.xml" {
                *bytes = String::from_utf8(bytes.clone())
                    .unwrap()
                    .replace(
                        r#"<a:srgbClr val="808080">"#,
                        r#"<a:srgbClr val="808080"><a:alpha val="50000"/>"#,
                    )
                    .into_bytes();
            }
            if style_alpha && path == "ppt/theme/theme1.xml" {
                *bytes = String::from_utf8(bytes.clone())
                    .unwrap()
                    .replace(
                        r#"<a:schemeClr val="phClr">"#,
                        r#"<a:schemeClr val="phClr"><a:alpha val="25000"/>"#,
                    )
                    .into_bytes();
            }
        }
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let list = render(&DeckSession::open(&bytes, 8015).unwrap());
        assert_eq!(
            shape(&list, "FillRef3").0,
            solid(&format!("#464646{suffix}")).as_ref()
        );
        assert_eq!(
            shape(&list, "WidthOnly").1.unwrap().color,
            format!("#464646{suffix}")
        );
        let Some(Paint::Gradient { stops, .. }) = shape(&list, "Gradient2").0 else {
            panic!("missing gradient")
        };
        assert_eq!(
            stops
                .iter()
                .map(|stop| stop.color.clone())
                .collect::<Vec<_>>(),
            [
                format!("#464646{suffix}"),
                "#123456".to_owned(),
                format!("#494949{suffix}")
            ]
        );
    }
}

fn explicit_none_end() -> LineEnd {
    LineEnd {
        end_type: "none".to_owned(),
        width: None,
        length: None,
    }
}

fn slide1_xml(bytes: &[u8]) -> String {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find_map(|(path, data)| (path == "ppt/slides/slide1.xml").then_some(data))
        .map(|data| String::from_utf8(data).unwrap())
        .unwrap()
}

#[test]
fn clearing_existing_shape_arrowheads_suppresses_them_live_and_after_save() {
    let session = DeckSession::open(LINE_ENDS, 8016).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let target = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "default-medium")
        .unwrap();

    let initial = render(&session);
    let initial_stroke = shape(&initial, "default-medium").1.unwrap();
    assert_eq!(
        initial_stroke
            .head_end
            .as_ref()
            .map(|end| end.kind.as_str()),
        Some("triangle")
    );
    assert_eq!(
        initial_stroke
            .tail_end
            .as_ref()
            .map(|end| end.kind.as_str()),
        Some("stealth")
    );

    // Omitting headEnd/tailEnd while changing color and dash preserves both arrowheads.
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &target.id,
            &ShapeStroke {
                color: Some("#DC2626".to_owned()),
                dash: Some("dash".to_owned()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let recolored = render(&session);
    let recolored_stroke = shape(&recolored, "default-medium").1.unwrap();
    assert_eq!(recolored_stroke.color, "#DC2626");
    assert_eq!(recolored_stroke.dash_style.as_deref(), Some("dash"));
    assert_eq!(
        recolored_stroke
            .head_end
            .as_ref()
            .map(|end| end.kind.as_str()),
        Some("triangle")
    );
    assert_eq!(
        recolored_stroke
            .tail_end
            .as_ref()
            .map(|end| end.kind.as_str()),
        Some("stealth")
    );

    // Clearing headEnd suppresses it immediately in live layout while leaving tailEnd intact.
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &target.id,
            &ShapeStroke {
                head_end: Some(explicit_none_end()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let head_cleared = render(&session);
    let head_cleared_stroke = shape(&head_cleared, "default-medium").1.unwrap();
    assert_eq!(head_cleared_stroke.head_end, None);
    assert_eq!(
        head_cleared_stroke
            .tail_end
            .as_ref()
            .map(|end| end.kind.as_str()),
        Some("stealth")
    );

    // Clearing tailEnd suppresses both ends in live layout and display-list JSON.
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &target.id,
            &ShapeStroke {
                tail_end: Some(explicit_none_end()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let both_cleared = render(&session);
    let both_cleared_stroke = shape(&both_cleared, "default-medium").1.unwrap();
    assert_eq!(both_cleared_stroke.head_end, None);
    assert_eq!(both_cleared_stroke.tail_end, None);
    let stroke_json = serde_json::to_string(both_cleared_stroke).unwrap();
    assert!(!stroke_json.contains("headEnd"), "{stroke_json}");
    assert!(!stroke_json.contains("tailEnd"), "{stroke_json}");

    // Save emits explicit none on both ends and reopened layout keeps them suppressed.
    let saved = session.save().unwrap();
    let xml = slide1_xml(&saved);
    let start = xml
        .find(&format!(
            "<p:sp><p:nvSpPr><p:cNvPr id=\"{}\"",
            target.source_id
        ))
        .unwrap();
    let end = start + xml[start..].find("</p:sp>").unwrap() + "</p:sp>".len();
    let shape_xml = &xml[start..end];
    assert!(
        shape_xml.contains(r#"<a:headEnd type="none"/>"#),
        "{shape_xml}"
    );
    assert!(
        shape_xml.contains(r#"<a:tailEnd type="none"/>"#),
        "{shape_xml}"
    );

    let reopened = DeckSession::open(&saved, 8017).unwrap();
    let reloaded = render(&reopened);
    let reloaded_stroke = shape(&reloaded, "default-medium").1.unwrap();
    assert_eq!(reloaded_stroke.color, "#DC2626");
    assert_eq!(reloaded_stroke.dash_style.as_deref(), Some("dash"));
    assert_eq!(reloaded_stroke.head_end, None);
    assert_eq!(reloaded_stroke.tail_end, None);
}

#[test]
fn clearing_theme_inherited_arrowheads_stays_cleared_live_and_after_save() {
    let session = DeckSession::open(MATRIX, 8018).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let explicit_color_shape = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "ExplicitLineColour")
        .unwrap();
    let style_only_shape = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "LnRef3")
        .unwrap();

    // ExplicitLineColour inherits width/dash/join/headEnd/tailEnd from lnRef idx=3.
    let initial = render(&session);
    assert_eq!(
        shape(&initial, "ExplicitLineColour").1,
        Some(&matrix_stroke("#112233"))
    );
    assert_eq!(shape(&initial, "LnRef3").1, Some(&matrix_stroke("#0F9ED5")));

    // Clear only headEnd on ExplicitLineColour: headEnd becomes None, inherited tailEnd stays.
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &explicit_color_shape.id,
            &ShapeStroke {
                head_end: Some(explicit_none_end()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let mut expected_explicit = matrix_stroke("#112233");
    expected_explicit.head_end = None;
    assert_eq!(
        shape(&render(&session), "ExplicitLineColour").1,
        Some(&expected_explicit)
    );

    // Save + reopen keeps inherited headEnd suppressed while preserving inherited tailEnd.
    let mid_saved = session.save().unwrap();
    let mid_reopened = DeckSession::open(&mid_saved, 8019).unwrap();
    assert_eq!(
        shape(&render(&mid_reopened), "ExplicitLineColour").1,
        Some(&expected_explicit)
    );

    // Now clear tailEnd on ExplicitLineColour AND clear both ends on LnRef3 (no direct a:ln).
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &explicit_color_shape.id,
            &ShapeStroke {
                tail_end: Some(explicit_none_end()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &slide.id,
            &style_only_shape.id,
            &ShapeStroke {
                head_end: Some(explicit_none_end()),
                tail_end: Some(explicit_none_end()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();

    expected_explicit.tail_end = None;
    let live = render(&session);
    assert_eq!(
        shape(&live, "ExplicitLineColour").1,
        Some(&expected_explicit)
    );
    let live_style_only = shape(&live, "LnRef3").1.unwrap();
    assert_eq!(live_style_only.head_end, None);
    assert_eq!(live_style_only.tail_end, None);

    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 8020).unwrap();
    let reloaded = render(&reopened);
    assert_eq!(
        shape(&reloaded, "ExplicitLineColour").1,
        Some(&expected_explicit)
    );
    let reloaded_style_only = shape(&reloaded, "LnRef3").1.unwrap();
    assert_eq!(reloaded_style_only.head_end, None);
    assert_eq!(reloaded_style_only.tail_end, None);
}
