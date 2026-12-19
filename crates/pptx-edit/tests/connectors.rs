use std::collections::BTreeMap;

use pptx_edit::{
    DeckSession, EditCtx, LineDraft, LineEnd, PresetShapeDraft, ProposalChangeKind, ProposalEdit,
    ProposalRequest, ShapeDraft, ShapePoint, ShapeRect, ShapeSnapshot, ShapeStroke,
    TextAutofitMode, TextInsets, TextStyle, TextVerticalAnchor,
};
use yrs::{Map, MapRef, ReadTxn, Transact};

const SOURCE: &[u8] = include_bytes!("fixtures/deck-schema-v2-connectors.pptx");
const V2_UPDATE: &[u8] = include_bytes!("fixtures/deck-schema-v2-connectors.update.bin");
const V2_MOVED_UPDATE: &[u8] =
    include_bytes!("fixtures/deck-schema-v2-connectors-moved.update.bin");
const SLIDE: &str = "ppt/slides/slide1.xml";

fn context() -> EditCtx {
    EditCtx::local("connectors")
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn slide_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove(SLIDE).unwrap()).unwrap()
}

fn element<'a>(xml: &'a str, open: &str, close: &str) -> &'a str {
    let start = xml.find(open).unwrap_or_else(|| panic!("missing {open}"));
    let end = start + xml[start..].find(close).unwrap() + close.len();
    &xml[start..end]
}

fn connector(xml: &str) -> &str {
    element(xml, "<p:cxnSp>", "</p:cxnSp>")
}

fn shape(xml: &str, id: u32) -> &str {
    element(
        xml,
        &format!("<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\""),
        "</p:sp>",
    )
}

fn shape_named(session: &DeckSession, name: &str) -> (String, ShapeSnapshot) {
    let slide = session.snapshot().unwrap().slides.remove(0);
    let shape = slide.shapes.into_iter().find(|shape| shape.name == name);
    (
        slide.id,
        shape.unwrap_or_else(|| panic!("no shape named {name}")),
    )
}

#[test]
fn a_fresh_deck_models_the_connector_and_saves_byte_for_byte() {
    let session = DeckSession::open(SOURCE, 20).unwrap();
    let names: Vec<String> = session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .map(|shape| shape.name.clone())
        .collect();
    assert_eq!(names, ["Before", "Straight Arrow Connector 2", "After"]);
    assert_eq!(parts(&session.save().unwrap()), parts(SOURCE));
}

#[test]
fn an_edit_after_a_connector_reaches_the_shape_after_it() {
    let session = DeckSession::open(SOURCE, 21).unwrap();
    let (slide_id, after) = shape_named(&session, "After");
    session
        .move_shape(&context(), &slide_id, &after.id, 952_500, 1_047_750)
        .unwrap();

    let source = slide_xml(SOURCE);
    let saved = slide_xml(&session.save().unwrap());
    assert!(shape(&saved, 4).contains(r#"<a:off x="952500" y="1047750"/>"#));
    assert_eq!(connector(&saved), connector(&source));
    assert_eq!(shape(&saved, 2), shape(&source, 2));
}

#[test]
fn a_connector_edit_keeps_its_joins() {
    let session = DeckSession::open(SOURCE, 22).unwrap();
    let (slide_id, connector_shape) = shape_named(&session, "Straight Arrow Connector 2");
    session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &connector_shape.id,
            &ShapeStroke {
                color: Some("#0000FF".to_owned()),
                width_pt: Some(3.0),
                ..ShapeStroke::default()
            },
        )
        .unwrap();

    let saved = slide_xml(&session.save().unwrap());
    let written = connector(&saved);
    assert!(written.starts_with(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="Straight Arrow Connector 2"/><p:cNvCxnSpPr><a:stCxn id="2" idx="1"/><a:endCxn id="4" idx="2"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>"#
    ));
    assert!(written.contains(r#"<a:srgbClr val="0000FF"/>"#));
    assert_eq!(shape(&saved, 4), shape(&slide_xml(SOURCE), 4));
}

#[test]
fn an_untouched_pre_connector_update_saves_its_source_byte_for_byte() {
    let session = DeckSession::open_from_update_with_source(V2_UPDATE, SOURCE, 23).unwrap();
    assert_eq!(slide_xml(&session.save().unwrap()), slide_xml(SOURCE));
    assert_eq!(parts(&session.save().unwrap()), parts(SOURCE));
}

#[test]
fn a_pre_connector_update_edits_the_shape_after_the_connector_not_the_connector() {
    let session = DeckSession::open_from_update_with_source(V2_MOVED_UPDATE, SOURCE, 24).unwrap();

    let source = slide_xml(SOURCE);
    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(connector(&saved), connector(&source));
    assert_eq!(shape(&saved, 2), shape(&source, 2));
    assert!(
        saved.contains(r#"<p:cNvPr id="4" name="After"/>"#),
        "{saved}"
    );
    assert!(shape(&saved, 4).contains(r#"<a:off x="952500" y="1047750"/>"#));
    assert_eq!(saved.matches("<p:sp>").count(), 2);
    assert_eq!(saved.matches("<p:cxnSp>").count(), 1);
}

#[test]
fn a_pre_connector_update_keeps_numbering_shapes_without_the_connector() {
    let session = DeckSession::open_from_update_with_source(V2_MOVED_UPDATE, SOURCE, 25).unwrap();
    let (slide_id, after) = shape_named(&session, "After");
    assert_eq!(after.id, format!("{slide_id}:shape:1"));
    assert_eq!(session.snapshot().unwrap().slides[0].shapes.len(), 2);

    session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &after.id,
            &ShapeStroke {
                color: Some("#00FF00".to_owned()),
                width_pt: Some(1.0),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert!(shape(&saved, 4).contains(r#"<a:srgbClr val="00FF00"/>"#));
    assert_eq!(connector(&saved), connector(&slide_xml(SOURCE)));
}

#[test]
fn legacy_nested_and_trailing_connectors_survive_save_and_child_edits() {
    let source = include_bytes!("fixtures/deck-schema-v2-nested-connectors.pptx");
    let update = include_bytes!("fixtures/deck-schema-v2-nested-connectors.update.bin");
    let session = DeckSession::open_from_update_with_source(update, source, 26).unwrap();
    assert_eq!(parts(&session.save().unwrap()), parts(source));
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let after = &slide.shapes[0].children[1];
    assert_eq!(after.source_id, 4);
    assert_eq!(after.id, "slide:0:256:shape:0.1");
    {
        let mut txn = session.yrs_doc().transact_mut();
        let shapes = txn.get_map("pptx:shapes").unwrap();
        let shape = shapes
            .get(&txn, &after.id)
            .unwrap()
            .cast::<MapRef>()
            .unwrap();
        shape.insert(&mut txn, "x", 952_500.0);
        shape.insert(&mut txn, "y", 1_047_750.0);
    }
    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert_eq!(connector(&xml), connector(&slide_xml(source)));
    assert!(shape(&xml, 4).contains(r#"<a:off x="952500" y="1047750"/>"#));
    assert_eq!(xml.matches("<p:cxnSp>").count(), 3);
    let fresh = DeckSession::open(&saved, 27).unwrap();
    let snapshot = fresh.snapshot().unwrap();
    assert_eq!(snapshot.slides[0].shapes.len(), 2);
    assert_eq!(snapshot.slides[0].shapes[0].children.len(), 4);
    assert_eq!(snapshot.slides[0].shapes[0].children[3].children.len(), 1);
}

#[test]
fn add_line_supports_all_directions_connectors_dashes_arrows_and_round_trips() {
    let session = DeckSession::open(SOURCE, 28).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();

    let directions = [
        (
            "H-LR",
            (100_000, 200_000),
            (600_000, 200_000),
            (100_000, 200_000, 500_000, 0, false, false),
        ),
        (
            "H-RL",
            (600_000, 250_000),
            (100_000, 250_000),
            (100_000, 250_000, 500_000, 0, true, false),
        ),
        (
            "V-TB",
            (300_000, 100_000),
            (300_000, 700_000),
            (300_000, 100_000, 0, 600_000, false, false),
        ),
        (
            "V-BT",
            (350_000, 700_000),
            (350_000, 100_000),
            (350_000, 100_000, 0, 600_000, false, true),
        ),
        (
            "D-DR",
            (100_000, 100_000),
            (500_000, 400_000),
            (100_000, 100_000, 400_000, 300_000, false, false),
        ),
        (
            "D-DL",
            (500_000, 100_000),
            (100_000, 400_000),
            (100_000, 100_000, 400_000, 300_000, true, false),
        ),
        (
            "D-UR",
            (100_000, 400_000),
            (500_000, 100_000),
            (100_000, 100_000, 400_000, 300_000, false, true),
        ),
        (
            "D-UL",
            (500_000, 400_000),
            (100_000, 100_000),
            (100_000, 100_000, 400_000, 300_000, true, true),
        ),
    ];

    for (name, from, to, expected) in directions {
        let receipt = session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: name.to_owned(),
                    from: ShapePoint {
                        x: from.0,
                        y: from.1,
                    },
                    to: ShapePoint { x: to.0, y: to.1 },
                    geometry: None,
                    stroke: Some(ShapeStroke {
                        color: Some("#2563EB".to_owned()),
                        width_pt: Some(2.0),
                        dash: Some("dash".to_owned()),
                        head_end: Some(LineEnd {
                            end_type: "oval".to_owned(),
                            width: Some("sm".to_owned()),
                            length: Some("sm".to_owned()),
                        }),
                        tail_end: Some(LineEnd {
                            end_type: "triangle".to_owned(),
                            width: Some("med".to_owned()),
                            length: Some("lg".to_owned()),
                        }),
                    }),
                },
            )
            .unwrap();
        let (_, added) = shape_named(&session, name);
        assert_eq!(added.id, receipt.shape_id);
        assert_eq!(added.geometry, "line");
        assert_eq!(
            (
                added.x,
                added.y,
                added.width,
                added.height,
                added.flip_h,
                added.flip_v
            ),
            expected,
            "{name}"
        );
        assert!(added.fill.is_none());
        let outline = added.outline.as_ref().unwrap();
        assert_eq!(outline.width, Some(25_400.0));
        assert_eq!(outline.style.as_deref(), Some("dash"));
        assert_eq!(outline.head_end.as_ref().unwrap().end_type, "oval");
        assert_eq!(outline.tail_end.as_ref().unwrap().end_type, "triangle");
    }

    let bent = session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Elbow".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 900_000,
                    y: 600_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                stroke: None,
            },
        )
        .unwrap();
    let (_, elbow) = shape_named(&session, "Elbow");
    assert_eq!(elbow.geometry, "bentConnector3");
    assert_eq!(elbow.outline.as_ref().unwrap().width, Some(12_700.0));
    assert_eq!(elbow.resolved_outline_color.as_deref(), Some("#000000"));

    session
        .resize_shape(&context(), &slide_id, &bent.shape_id, 700_000, 0)
        .unwrap();
    session
        .set_shape_rect(
            &context(),
            &slide_id,
            &bent.shape_id,
            ShapeRect {
                x: 200_000,
                y: 200_000,
                width: 0,
                height: 400_000,
            },
        )
        .unwrap();
    assert!(
        session
            .resize_shape(&context(), &slide_id, &bent.shape_id, 0, 0)
            .is_err()
    );

    let (_, box_shape) = shape_named(&session, "Before");
    assert!(
        session
            .resize_shape(&context(), &slide_id, &box_shape.id, 0, 500_000)
            .is_err()
    );

    assert!(
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: "Zero".to_owned(),
                    from: ShapePoint { x: 100, y: 100 },
                    to: ShapePoint { x: 100, y: 100 },
                    geometry: None,
                    stroke: None,
                },
            )
            .is_err()
    );
    assert!(
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: "NotConnector".to_owned(),
                    from: ShapePoint { x: 0, y: 0 },
                    to: ShapePoint { x: 100, y: 100 },
                    geometry: Some("rect".to_owned()),
                    stroke: None,
                },
            )
            .is_err()
    );

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert_eq!(xml.matches("<p:cxnSp>").count(), 1 + directions.len() + 1);
    assert!(xml.contains(r#"<a:xfrm flipH="1" flipV="1">"#), "{xml}");
    assert!(xml.contains(r#"<a:prstDash val="dash"/>"#), "{xml}");
    assert!(
        xml.contains(r#"<a:headEnd len="sm" type="oval" w="sm"/>"#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<a:tailEnd len="lg" type="triangle" w="med"/>"#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<a:prstGeom prst="bentConnector3">"#),
        "{xml}"
    );

    let reopened = DeckSession::open(&saved, 29).unwrap();
    let original_shapes = &session.snapshot().unwrap().slides[0].shapes;
    let reopened_shapes = &reopened.snapshot().unwrap().slides[0].shapes;
    assert_eq!(reopened_shapes.len(), original_shapes.len());
    for (before, after) in original_shapes.iter().zip(reopened_shapes) {
        assert_eq!(
            (
                &before.name,
                &before.geometry,
                before.x,
                before.y,
                before.width,
                before.height,
                before.flip_h,
                before.flip_v,
                &before.fill,
                &before.outline
            ),
            (
                &after.name,
                &after.geometry,
                after.x,
                after.y,
                after.width,
                after.height,
                after.flip_h,
                after.flip_v,
                &after.fill,
                &after.outline
            ),
            "round-trip mismatch for {}",
            before.name
        );
    }
}

#[test]
fn set_shape_stroke_updates_and_clears_dash_and_line_ends() {
    let session = DeckSession::open(SOURCE, 30).unwrap();
    let (slide_id, shape) = shape_named(&session, "Before");

    let receipt = session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &shape.id,
            &ShapeStroke {
                color: Some("#0F172A".to_owned()),
                width_pt: Some(2.5),
                dash: Some("lgDash".to_owned()),
                head_end: Some(LineEnd {
                    end_type: "diamond".to_owned(),
                    width: Some("sm".to_owned()),
                    length: None,
                }),
                tail_end: Some(LineEnd {
                    end_type: "stealth".to_owned(),
                    width: Some("lg".to_owned()),
                    length: Some("med".to_owned()),
                }),
            },
        )
        .unwrap();
    let after = receipt.after.as_ref().unwrap();
    assert_eq!(after.dash.as_deref(), Some("lgDash"));
    assert_eq!(after.head_end.as_ref().unwrap().end_type, "diamond");
    assert_eq!(after.tail_end.as_ref().unwrap().end_type, "stealth");

    let patched = session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &shape.id,
            &ShapeStroke {
                dash: Some("dot".to_owned()),
                head_end: Some(LineEnd {
                    end_type: "none".to_owned(),
                    width: Some("lg".to_owned()),
                    length: None,
                }),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let patched_after = patched.after.as_ref().unwrap();
    assert_eq!(patched_after.color.as_deref(), Some("#0F172A"));
    assert_eq!(patched_after.width_pt, Some(2.5));
    assert_eq!(patched_after.dash.as_deref(), Some("dot"));
    assert!(patched_after.head_end.is_none());
    assert_eq!(patched_after.tail_end.as_ref().unwrap().end_type, "stealth");

    let live_outline = shape_named(&session, "Before").1.outline.unwrap();
    assert_eq!(
        live_outline.head_end,
        Some(LineEnd {
            end_type: "none".to_owned(),
            width: None,
            length: None,
        })
    );
    assert_eq!(live_outline.tail_end.as_ref().unwrap().end_type, "stealth");

    assert!(
        session
            .set_shape_stroke(
                &context(),
                &slide_id,
                &shape.id,
                &ShapeStroke {
                    dash: Some("zigzag".to_owned()),
                    ..ShapeStroke::default()
                },
            )
            .is_err()
    );
    assert!(
        session
            .set_shape_stroke(
                &context(),
                &slide_id,
                &shape.id,
                &ShapeStroke {
                    tail_end: Some(LineEnd {
                        end_type: "star".to_owned(),
                        width: None,
                        length: None,
                    }),
                    ..ShapeStroke::default()
                },
            )
            .is_err()
    );
    assert!(
        session
            .set_shape_stroke(
                &context(),
                &slide_id,
                &shape.id,
                &ShapeStroke {
                    head_end: Some(LineEnd {
                        end_type: "none".to_owned(),
                        width: Some("xl".to_owned()),
                        length: None,
                    }),
                    ..ShapeStroke::default()
                },
            )
            .is_err()
    );

    let saved = session.save().unwrap();
    let saved_xml = slide_xml(&saved);
    let saved_shape_xml = self::shape(&saved_xml, shape.source_id);
    assert!(
        saved_shape_xml.contains(r#"<a:headEnd type="none"/>"#),
        "expected explicit none headEnd in saved XML: {saved_shape_xml}"
    );
    let reopened = DeckSession::open(&saved, 31).unwrap();
    let (_, reloaded) = shape_named(&reopened, "Before");
    let outline = reloaded.outline.as_ref().unwrap();
    assert_eq!(outline.style.as_deref(), Some("dot"));
    assert_eq!(
        outline.head_end,
        Some(LineEnd {
            end_type: "none".to_owned(),
            width: None,
            length: None,
        })
    );
    assert_eq!(outline.tail_end.as_ref().unwrap().end_type, "stealth");

    session.add_undo_barrier();
    let cleared = session
        .set_shape_stroke(&context(), &slide_id, &shape.id, &ShapeStroke::default())
        .unwrap();
    assert!(cleared.after.is_none());
    let cleared_outline = shape_named(&session, "Before").1.outline;
    assert!(cleared_outline.as_ref().is_none_or(|outline| {
        outline.color.is_none()
            && outline.width.is_none()
            && outline.style.is_none()
            && outline.head_end.is_none()
            && outline.tail_end.is_none()
    }));
    assert!(session.undo());
    assert_eq!(
        shape_named(&session, "Before")
            .1
            .outline
            .as_ref()
            .unwrap()
            .style
            .as_deref(),
        Some("dot")
    );
}

#[test]
fn add_shape_with_embedded_text_style_and_stroke_round_trips() {
    let session = DeckSession::open(SOURCE, 32).unwrap();
    let before = session.snapshot().unwrap();
    let slide_id = before.slides[0].id.clone();

    assert!(
        session
            .add_shape(
                &context(),
                &slide_id,
                &PresetShapeDraft {
                    name: "Bad".to_owned(),
                    geometry: "rect".to_owned(),
                    rect: ShapeRect {
                        x: 100_000,
                        y: 100_000,
                        width: 1_000_000,
                        height: 500_000,
                    },
                    fill: None,
                    stroke: None,
                    text: None,
                    style: Some(TextStyle {
                        bold: Some(true),
                        ..TextStyle::default()
                    }),
                    text_anchor: None,
                    autofit: None,
                    text_insets: None,
                },
            )
            .is_err()
    );
    assert!(
        session
            .add_shape(
                &context(),
                &slide_id,
                &PresetShapeDraft {
                    name: "BadAnchorWithoutText".to_owned(),
                    geometry: "rect".to_owned(),
                    rect: ShapeRect {
                        x: 100_000,
                        y: 100_000,
                        width: 1_000_000,
                        height: 500_000,
                    },
                    fill: None,
                    stroke: None,
                    text: None,
                    style: None,
                    text_anchor: Some(TextVerticalAnchor::Center),
                    autofit: None,
                    text_insets: None,
                },
            )
            .is_err()
    );
    assert!(serde_json::from_str::<TextVerticalAnchor>(r#""middle""#).is_err());
    assert!(
        serde_json::from_str::<PresetShapeDraft>(
            r#"{"name":"BadAnchorValue","geometry":"rect","rect":{"x":100000,"y":100000,"width":1000000,"height":500000},"text":"Hi","textAnchor":"middle"}"#
        )
        .is_err()
    );
    assert!(
        serde_json::from_str::<ShapeDraft>(
            r#"{"name":"Unknown","rect":{"x":0,"y":0,"width":1000,"height":1000},"text":"Hi","style":{},"extra":1}"#
        )
        .is_err()
    );
    assert!(serde_json::from_str::<ShapeStroke>(r##"{"color":"#4F46E5","extra":1}"##).is_err());

    let receipt = session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "Service Card".to_owned(),
                geometry: "roundRect".to_owned(),
                rect: ShapeRect {
                    x: 200_000,
                    y: 300_000,
                    width: 2_000_000,
                    height: 900_000,
                },
                fill: Some("#EEF2FF".to_owned()),
                stroke: Some(ShapeStroke {
                    color: Some("#4F46E5".to_owned()),
                    width_pt: Some(1.5),
                    dash: Some("dash".to_owned()),
                    head_end: None,
                    tail_end: None,
                }),
                text: Some("API Gateway\nRouting".to_owned()),
                style: Some(TextStyle {
                    bold: Some(true),
                    font_size_pt: Some(14.0),
                    color: Some("#1E1B4B".to_owned()),
                    font_family: Some("Liberation Sans".to_owned()),
                    ..TextStyle::default()
                }),
                text_anchor: Some(TextVerticalAnchor::Center),
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();

    let (_, card) = shape_named(&session, "Service Card");
    assert_eq!(card.id, receipt.shape_id);
    assert!(!card.text_box);
    assert_eq!(card.text_anchor, Some(TextVerticalAnchor::Center));
    assert_eq!(card.text_stories.len(), 1);
    assert_eq!(card.text_stories[0].plain_text(), "API Gateway\nRouting");
    assert_eq!(
        card.outline.as_ref().unwrap().style.as_deref(),
        Some("dash")
    );

    session.add_undo_barrier();
    let footer = session
        .add_text_box(
            &context(),
            &slide_id,
            &ShapeDraft {
                name: "Bottom Label".to_owned(),
                rect: ShapeRect {
                    x: 200_000,
                    y: 1_300_000,
                    width: 2_000_000,
                    height: 400_000,
                },
                text: "Footnote".to_owned(),
                style: TextStyle::default(),
                text_anchor: Some(TextVerticalAnchor::Bottom),
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();
    assert_eq!(
        shape_named(&session, "Bottom Label").1.text_anchor,
        Some(TextVerticalAnchor::Bottom)
    );
    assert_eq!(shape_named(&session, "Bottom Label").1.id, footer.shape_id);

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(xml.contains(r#"name="Service Card""#), "{xml}");
    assert!(
        !xml.contains(r#"name="Service Card"/><p:cNvSpPr txBox="1""#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<p:txBody><a:bodyPr anchor="ctr"/>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<p:txBody><a:bodyPr anchor="b"/>"#), "{xml}");
    assert!(xml.contains("API Gateway"), "{xml}");
    assert!(xml.contains(r#"<a:prstDash val="dash"/>"#), "{xml}");

    let reopened = DeckSession::open(&saved, 33).unwrap();
    let (_, reloaded) = shape_named(&reopened, "Service Card");
    assert!(!reloaded.text_box);
    assert_eq!(reloaded.geometry, "roundRect");
    assert_eq!(reloaded.text_anchor, Some(TextVerticalAnchor::Center));
    assert_eq!(reloaded.resolved_fill_color.as_deref(), Some("#EEF2FF"));
    assert_eq!(reloaded.resolved_outline_color.as_deref(), Some("#4F46E5"));
    assert_eq!(
        reloaded.outline.as_ref().unwrap().style.as_deref(),
        Some("dash")
    );
    assert_eq!(reloaded.text_stories.len(), 1);
    assert_eq!(
        reloaded.text_stories[0].plain_text(),
        "API Gateway\nRouting"
    );
    assert_eq!(
        reloaded.text_stories[0].paragraphs[0].runs[0].style.bold,
        Some(true)
    );
    assert_eq!(
        shape_named(&reopened, "Bottom Label").1.text_anchor,
        Some(TextVerticalAnchor::Bottom)
    );

    let after_edits = session.snapshot().unwrap();
    assert!(session.undo());
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
    assert!(!session.can_undo());
    assert!(session.redo());
    let (_, redone_card) = shape_named(&session, "Service Card");
    assert_eq!(redone_card.text_anchor, Some(TextVerticalAnchor::Center));
    assert_eq!(
        redone_card.text_stories[0].plain_text(),
        "API Gateway\nRouting"
    );
    assert!(session.redo());
    assert_eq!(session.snapshot().unwrap(), after_edits);
    assert!(!session.can_redo());
}

#[test]
fn autofit_and_text_insets_validate_roundtrip_and_serialize_body_pr() {
    let session = DeckSession::open(SOURCE, 37).unwrap();
    let slide_id = session.slide_ids().unwrap()[0].clone();

    // autofit and text_insets on add_shape require text
    for (autofit, insets) in [
        (Some(TextAutofitMode::Normal), None),
        (
            None,
            Some(TextInsets {
                left: Some(0),
                ..TextInsets::default()
            }),
        ),
    ] {
        assert!(
            session
                .add_shape(
                    &context(),
                    &slide_id,
                    &PresetShapeDraft {
                        name: "MissingText".to_owned(),
                        geometry: "rect".to_owned(),
                        rect: ShapeRect {
                            x: 0,
                            y: 0,
                            width: 1_000_000,
                            height: 500_000,
                        },
                        fill: None,
                        stroke: None,
                        text: None,
                        style: None,
                        text_anchor: None,
                        autofit,
                        text_insets: insets,
                    },
                )
                .is_err()
        );
    }

    // Invalid autofit value and negative inset are rejected
    assert!(serde_json::from_str::<TextAutofitMode>(r#""shrink""#).is_err());
    assert!(
        serde_json::from_str::<PresetShapeDraft>(
            r#"{"name":"BadAutofit","geometry":"rect","rect":{"x":0,"y":0,"width":1000000,"height":500000},"text":"Hi","autofit":"shrink"}"#
        )
        .is_err()
    );
    assert!(
        session
            .add_text_box(
                &context(),
                &slide_id,
                &ShapeDraft {
                    name: "NegativeInset".to_owned(),
                    rect: ShapeRect {
                        x: 0,
                        y: 0,
                        width: 1_000_000,
                        height: 500_000,
                    },
                    text: "Hi".to_owned(),
                    style: TextStyle::default(),
                    text_anchor: None,
                    autofit: None,
                    text_insets: Some(TextInsets {
                        left: Some(-1),
                        ..TextInsets::default()
                    }),
                },
            )
            .is_err()
    );

    let zero_insets = TextInsets {
        left: Some(0),
        top: Some(0),
        right: Some(0),
        bottom: Some(0),
    };
    session
        .add_text_box(
            &context(),
            &slide_id,
            &ShapeDraft {
                name: "Hero Metric".to_owned(),
                rect: ShapeRect {
                    x: 100_000,
                    y: 100_000,
                    width: 3_800_000,
                    height: 1_162_050,
                },
                text: "62%".to_owned(),
                style: TextStyle {
                    font_size_pt: Some(88.0),
                    ..TextStyle::default()
                },
                text_anchor: Some(TextVerticalAnchor::Top),
                autofit: Some(TextAutofitMode::Normal),
                text_insets: Some(zero_insets),
            },
        )
        .unwrap();

    let badge_insets = TextInsets {
        left: Some(19_050),
        top: None,
        right: Some(19_050),
        bottom: None,
    };
    session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "Fixed Badge".to_owned(),
                geometry: "roundRect".to_owned(),
                rect: ShapeRect {
                    x: 100_000,
                    y: 1_400_000,
                    width: 600_000,
                    height: 300_000,
                },
                fill: Some("#0F172A".to_owned()),
                stroke: None,
                text: Some("02".to_owned()),
                style: Some(TextStyle {
                    font_size_pt: Some(12.0),
                    color: Some("#FFFFFF".to_owned()),
                    ..TextStyle::default()
                }),
                text_anchor: Some(TextVerticalAnchor::Center),
                autofit: Some(TextAutofitMode::None),
                text_insets: Some(badge_insets),
            },
        )
        .unwrap();

    let (_, hero) = shape_named(&session, "Hero Metric");
    assert_eq!(hero.text_anchor, Some(TextVerticalAnchor::Top));
    assert_eq!(hero.autofit, Some(TextAutofitMode::Normal));
    assert_eq!(hero.text_insets, Some(zero_insets));

    let (_, badge) = shape_named(&session, "Fixed Badge");
    assert_eq!(badge.text_anchor, Some(TextVerticalAnchor::Center));
    assert_eq!(badge.autofit, Some(TextAutofitMode::None));
    assert_eq!(badge.text_insets, Some(badge_insets));

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains(
            r#"<a:bodyPr anchor="t" bIns="0" lIns="0" rIns="0" tIns="0"><a:normAutofit/></a:bodyPr>"#
        ),
        "{xml}"
    );
    assert!(
        xml.contains(
            r#"<a:bodyPr anchor="ctr" lIns="19050" rIns="19050"><a:noAutofit/></a:bodyPr>"#
        ),
        "{xml}"
    );

    let parsed = pptx_parse::parse_pptx(&saved).unwrap();
    let hero_node = parsed.slides[0]
        .shapes
        .iter()
        .find_map(|node| match node {
            pptx_parse::ShapeNode::Shape(shape) if shape.base.name == "Hero Metric" => Some(shape),
            _ => None,
        })
        .unwrap();
    let hero_body = hero_node.text.as_ref().unwrap();
    assert_eq!(hero_body.anchor.as_deref(), Some("t"));
    assert_eq!(hero_body.inset_left, Some(0));
    assert_eq!(hero_body.inset_top, Some(0));
    assert_eq!(hero_body.inset_right, Some(0));
    assert_eq!(hero_body.inset_bottom, Some(0));
    assert_eq!(
        hero_body.autofit,
        Some(pptx_parse::TextAutofit::Normal {
            font_scale: None,
            line_space_reduction: None,
        })
    );

    let badge_node = parsed.slides[0]
        .shapes
        .iter()
        .find_map(|node| match node {
            pptx_parse::ShapeNode::Shape(shape) if shape.base.name == "Fixed Badge" => Some(shape),
            _ => None,
        })
        .unwrap();
    let badge_body = badge_node.text.as_ref().unwrap();
    assert_eq!(badge_body.anchor.as_deref(), Some("ctr"));
    assert_eq!(badge_body.inset_left, Some(19_050));
    assert_eq!(badge_body.inset_top, None);
    assert_eq!(badge_body.inset_right, Some(19_050));
    assert_eq!(badge_body.inset_bottom, None);
    assert_eq!(badge_body.autofit, Some(pptx_parse::TextAutofit::None));

    let reopened = DeckSession::open(&saved, 38).unwrap();
    let (_, reopened_hero) = shape_named(&reopened, "Hero Metric");
    assert_eq!(reopened_hero.text_anchor, Some(TextVerticalAnchor::Top));
    assert_eq!(reopened_hero.autofit, Some(TextAutofitMode::Normal));
    assert_eq!(reopened_hero.text_insets, Some(zero_insets));
    let (_, reopened_badge) = shape_named(&reopened, "Fixed Badge");
    assert_eq!(reopened_badge.text_anchor, Some(TextVerticalAnchor::Center));
    assert_eq!(reopened_badge.autofit, Some(TextAutofitMode::None));
    assert_eq!(reopened_badge.text_insets, Some(badge_insets));
}

#[test]
fn add_line_proposal_previews_accepts_and_undoes_with_refs() {
    let session = DeckSession::open(SOURCE, 34).unwrap();
    let before = session.snapshot().unwrap();
    let slide_id = before.slides[0].id.clone();

    let proposal = session
        .propose(ProposalRequest {
            agent_id: "diagram-agent".to_owned(),
            note: Some("Connect nodes".to_owned()),
            edits: vec![
                ProposalEdit::AddLine {
                    reference: Some("edge".to_owned()),
                    slide_id: slide_id.clone(),
                    draft: LineDraft {
                        name: "Proposed Edge".to_owned(),
                        from: ShapePoint {
                            x: 100_000,
                            y: 100_000,
                        },
                        to: ShapePoint {
                            x: 900_000,
                            y: 500_000,
                        },
                        geometry: Some("straightConnector1".to_owned()),
                        stroke: Some(ShapeStroke {
                            color: Some("#0EA5E9".to_owned()),
                            width_pt: Some(2.0),
                            ..ShapeStroke::default()
                        }),
                    },
                },
                ProposalEdit::SetShapeStroke {
                    slide_id: slide_id.clone(),
                    shape_id: "@edge".to_owned(),
                    stroke: ShapeStroke {
                        dash: Some("dashDot".to_owned()),
                        tail_end: Some(LineEnd {
                            end_type: "arrow".to_owned(),
                            width: Some("med".to_owned()),
                            length: Some("med".to_owned()),
                        }),
                        ..ShapeStroke::default()
                    },
                },
            ],
        })
        .unwrap();

    assert!(proposal.refs.contains_key("edge"));
    assert!(
        proposal
            .changes
            .iter()
            .any(|change| change.kind == Some(ProposalChangeKind::Inserted))
    );
    let preview = session.preview_proposal(&proposal.id).unwrap();
    let preview_line = preview.snapshot.slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == "Proposed Edge")
        .unwrap();
    assert_eq!(
        preview_line.outline.as_ref().unwrap().style.as_deref(),
        Some("dashDot")
    );
    assert_eq!(
        preview_line
            .outline
            .as_ref()
            .unwrap()
            .tail_end
            .as_ref()
            .unwrap()
            .end_type,
        "arrow"
    );
    assert_eq!(session.snapshot().unwrap(), before);

    let accepted = session.accept_proposal(&proposal.id, false).unwrap();
    assert!(accepted.applied);
    assert_eq!(accepted.snapshot, preview.snapshot);

    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn line_draft_and_shape_point_reject_unknown_fields() {
    assert!(
        serde_json::from_str::<ShapePoint>(r#"{"x":1,"y":2,"z":3}"#)
            .unwrap_err()
            .to_string()
            .contains("unknown field `z`")
    );
    assert!(
        serde_json::from_str::<LineDraft>(
            r#"{"from":{"x":0,"y":0},"to":{"x":10,"y":10},"unknown":true}"#
        )
        .unwrap_err()
        .to_string()
        .contains("unknown field `unknown`")
    );
}

#[test]
fn clearing_existing_arrowheads_preserves_explicit_none_and_omitting_keeps_them() {
    let line_ends = include_bytes!("../../pptx-render/tests/fixtures/line-ends.pptx");
    let session = DeckSession::open(line_ends, 35).unwrap();
    let (slide_id, target) = shape_named(&session, "default-medium");
    let explicit_none = || LineEnd {
        end_type: "none".to_owned(),
        width: None,
        length: None,
    };

    // Updating only color/dash preserves existing arrowheads.
    let recolored = session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &target.id,
            &ShapeStroke {
                color: Some("#DC2626".to_owned()),
                dash: Some("dash".to_owned()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let recolored_after = recolored.after.as_ref().unwrap();
    assert_eq!(recolored_after.color.as_deref(), Some("#DC2626"));
    assert_eq!(recolored_after.dash.as_deref(), Some("dash"));
    assert_eq!(
        recolored_after.head_end.as_ref().unwrap().end_type,
        "triangle"
    );
    assert_eq!(
        recolored_after.tail_end.as_ref().unwrap().end_type,
        "stealth"
    );

    let preserved_save = session.save().unwrap();
    let preserved_reopened = DeckSession::open(&preserved_save, 36).unwrap();
    let preserved_outline = shape_named(&preserved_reopened, "default-medium")
        .1
        .outline
        .unwrap();
    assert_eq!(
        preserved_outline.head_end.as_ref().unwrap().end_type,
        "triangle"
    );
    assert_eq!(
        preserved_outline.tail_end.as_ref().unwrap().end_type,
        "stealth"
    );

    // Clearing both ends records explicit "none" in the outline and None in the receipt.
    let cleared = session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &target.id,
            &ShapeStroke {
                head_end: Some(explicit_none()),
                tail_end: Some(explicit_none()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let cleared_before = cleared.before.as_ref().unwrap();
    assert_eq!(
        cleared_before.head_end.as_ref().unwrap().end_type,
        "triangle"
    );
    assert_eq!(
        cleared_before.tail_end.as_ref().unwrap().end_type,
        "stealth"
    );
    let cleared_after = cleared.after.as_ref().unwrap();
    assert!(cleared_after.head_end.is_none());
    assert!(cleared_after.tail_end.is_none());

    let live_outline = shape_named(&session, "default-medium").1.outline.unwrap();
    assert_eq!(live_outline.head_end, Some(explicit_none()));
    assert_eq!(live_outline.tail_end, Some(explicit_none()));

    let saved = session.save().unwrap();
    let saved_xml = slide_xml(&saved);
    let saved_shape_xml = shape(&saved_xml, target.source_id);
    assert!(
        saved_shape_xml.contains(r#"<a:headEnd type="none"/>"#),
        "expected explicit headEnd none in saved XML: {saved_shape_xml}"
    );
    assert!(
        saved_shape_xml.contains(r#"<a:tailEnd type="none"/>"#),
        "expected explicit tailEnd none in saved XML: {saved_shape_xml}"
    );

    let reopened = DeckSession::open(&saved, 37).unwrap();
    let reloaded_outline = shape_named(&reopened, "default-medium").1.outline.unwrap();
    assert_eq!(reloaded_outline.head_end, Some(explicit_none()));
    assert_eq!(reloaded_outline.tail_end, Some(explicit_none()));

    // Subsequent dash-only edit preserves the explicit "none" overrides.
    session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &target.id,
            &ShapeStroke {
                dash: Some("dot".to_owned()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let after_dash = shape_named(&session, "default-medium").1.outline.unwrap();
    assert_eq!(after_dash.style.as_deref(), Some("dot"));
    assert_eq!(after_dash.head_end, Some(explicit_none()));
    assert_eq!(after_dash.tail_end, Some(explicit_none()));
}
