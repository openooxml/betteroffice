use std::collections::{BTreeMap, HashMap};

use ooxml_drawingml::{GeometryPathCommand, connector_geometry_for_rendering};
use pptx_edit::{
    ConnectorSide, DeckSession, EditCtx, LineDraft, LineEnd, PresetShapeDraft, ProposalChangeKind,
    ProposalEdit, ProposalRequest, ShapePoint, ShapeRect, ShapeSnapshot, ShapeStroke,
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
                    ..LineDraft::default()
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
                ..LineDraft::default()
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
                    ..LineDraft::default()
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
                    ..LineDraft::default()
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
                        ..LineDraft::default()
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
fn elbow_connectors_route_vertical_swimlanes_and_same_side_uturns() {
    let session = DeckSession::open(SOURCE, 41).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();

    // Two swimlane boxes stacked across rows: Node1 (top-left) -> Node2 (bottom-right)
    session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "Node1".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: 222 * 9525,
                    y: 158 * 9525,
                    width: 124 * 9525,
                    height: 76 * 9525,
                },
                fill: Some("#FFFFFF".to_owned()),
            },
        )
        .unwrap();
    session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "Node2".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: 394 * 9525,
                    y: 310 * 9525,
                    width: 124 * 9525,
                    height: 76 * 9525,
                },
                fill: Some("#FFFFFF".to_owned()),
            },
        )
        .unwrap();

    // 1. Auto-inferred Bottom -> Top swimlane handoff rotates 90 deg (V -> H -> V)
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Swimlane Handoff".to_owned(),
                from: ShapePoint {
                    x: 284 * 9525,
                    y: 234 * 9525,
                },
                to: ShapePoint {
                    x: 456 * 9525,
                    y: 310 * 9525,
                },
                geometry: Some("bentConnector3".to_owned()),
                stroke: Some(ShapeStroke {
                    color: Some("#2563EB".to_owned()),
                    width_pt: Some(2.0),
                    tail_end: Some(LineEnd {
                        end_type: "triangle".to_owned(),
                        width: Some("med".to_owned()),
                        length: Some("med".to_owned()),
                    }),
                    ..ShapeStroke::default()
                }),
                ..LineDraft::default()
            },
        )
        .unwrap();

    let (_, handoff) = shape_named(&session, "Swimlane Handoff");
    assert_eq!(handoff.geometry, "bentConnector3");
    assert_eq!(handoff.rotation_deg, 90.0);
    assert!(!handoff.flip_h);
    assert!(handoff.flip_v);
    assert_eq!(handoff.width, 76 * 9525);
    assert_eq!(handoff.height, 172 * 9525);

    // 2. Same-side Bottom -> Bottom U-turn uses rot=90 deg + unpinned adj1 > 1.0
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Return Loop".to_owned(),
                from: ShapePoint {
                    x: 787 * 9525,
                    y: 306 * 9525,
                },
                to: ShapePoint {
                    x: 560 * 9525,
                    y: 306 * 9525,
                },
                geometry: Some("bentConnector3".to_owned()),
                from_side: Some(ConnectorSide::Bottom),
                to_side: Some(ConnectorSide::Bottom),
                detour: Some(48 * 9525),
                stroke: Some(ShapeStroke {
                    color: Some("#38BDF8".to_owned()),
                    width_pt: Some(2.0),
                    tail_end: Some(LineEnd {
                        end_type: "triangle".to_owned(),
                        width: Some("med".to_owned()),
                        length: Some("med".to_owned()),
                    }),
                    ..ShapeStroke::default()
                }),
                ..LineDraft::default()
            },
        )
        .unwrap();

    let (_, uturn) = shape_named(&session, "Return Loop");
    assert_eq!(uturn.geometry, "bentConnector3");
    assert_eq!(uturn.rotation_deg, 90.0);
    assert!(*uturn.adjust_values.get("adj1").unwrap() > 1.0);

    // 3. Round-trip save & reopen preserves rot="5400000" and unpinned adj1
    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(xml.contains(r#"rot="5400000""#), "{xml}");
    let reopened = DeckSession::open(&saved, 42).unwrap();
    let (_, reopened_handoff) = shape_named(&reopened, "Swimlane Handoff");
    assert_eq!(reopened_handoff.rotation_deg, 90.0);
    let (_, reopened_uturn) = shape_named(&reopened, "Return Loop");
    assert_eq!(reopened_uturn.rotation_deg, 90.0);
    assert!(*reopened_uturn.adjust_values.get("adj1").unwrap() > 1.0);
}

#[test]
fn connector_side_routing_covers_wraps_lbends_overrides_and_validation() {
    let session = DeckSession::open(SOURCE, 43).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();

    // Horizontal same-side Right -> Right U-turn
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Right UTurn".to_owned(),
                from: ShapePoint {
                    x: 400_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                from_side: Some(ConnectorSide::Right),
                to_side: Some(ConnectorSide::Right),
                detour: Some(200_000),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, right_uturn) = shape_named(&session, "Right UTurn");
    assert_eq!(right_uturn.geometry, "bentConnector3");
    assert_eq!(right_uturn.rotation_deg, 0.0);
    assert!(!right_uturn.flip_h);
    assert_eq!(right_uturn.adjust_values.get("adj1").copied(), Some(2.0));

    // Backwards horizontal Right -> Left upgrades to bentConnector5 wrap
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Back Wrap H".to_owned(),
                from: ShapePoint {
                    x: 800_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 400_000,
                    y: 600_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                from_side: Some(ConnectorSide::Right),
                to_side: Some(ConnectorSide::Left),
                detour: Some(200_000),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, back_h) = shape_named(&session, "Back Wrap H");
    assert_eq!(back_h.geometry, "bentConnector5");
    assert_eq!(back_h.rotation_deg, 0.0);
    assert!(back_h.flip_h);
    assert_eq!(back_h.adjust_values.get("adj1").copied(), Some(-0.5));
    assert_eq!(back_h.adjust_values.get("adj2").copied(), Some(0.5));
    assert_eq!(back_h.adjust_values.get("adj3").copied(), Some(1.5));

    // Perpendicular forward Right -> Top produces a 2-segment L-bend
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "L-Bend HV".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                from_side: Some(ConnectorSide::Right),
                to_side: Some(ConnectorSide::Top),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, lbend_hv) = shape_named(&session, "L-Bend HV");
    assert_eq!(lbend_hv.geometry, "bentConnector2");
    assert_eq!(lbend_hv.rotation_deg, 0.0);
    assert!(!lbend_hv.flip_h);
    assert!(!lbend_hv.flip_v);

    // Perpendicular forward Bottom -> Left rotates 90 deg for V -> H L-bend
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "L-Bend VH".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                geometry: Some("bentConnector2".to_owned()),
                from_side: Some(ConnectorSide::Bottom),
                to_side: Some(ConnectorSide::Left),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, lbend_vh) = shape_named(&session, "L-Bend VH");
    assert_eq!(lbend_vh.geometry, "bentConnector2");
    assert_eq!(lbend_vh.rotation_deg, 90.0);
    assert!(!lbend_vh.flip_h);
    assert!(lbend_vh.flip_v);

    // Perpendicular backwards Left -> Bottom wraps with bentConnector4
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Wrap HV".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 600_000,
                },
                geometry: Some("bentConnector2".to_owned()),
                from_side: Some(ConnectorSide::Left),
                to_side: Some(ConnectorSide::Bottom),
                detour: Some(200_000),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, wrap_hv) = shape_named(&session, "Wrap HV");
    assert_eq!(wrap_hv.geometry, "bentConnector4");
    assert_eq!(wrap_hv.adjust_values.get("adj1").copied(), Some(-0.5));
    assert_eq!(wrap_hv.adjust_values.get("adj2").copied(), Some(1.5));

    // Caller adjust_values override computed placement adjustments, and set_shape_adjust stays unpinned
    let custom = session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Custom Adj".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                from_side: Some(ConnectorSide::Right),
                to_side: Some(ConnectorSide::Left),
                adjust_values: Some(BTreeMap::from([("adj1".to_owned(), 1.75)])),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, custom_shape) = shape_named(&session, "Custom Adj");
    assert_eq!(custom_shape.adjust_values.get("adj1").copied(), Some(1.75));

    let adjusted = session
        .set_shape_adjust(
            &context(),
            &slide_id,
            &custom.shape_id,
            &BTreeMap::from([("adj1".to_owned(), -2.25)]),
        )
        .unwrap();
    assert_eq!(adjusted.after.get("adj1").copied(), Some(-2.25));

    // Negative, zero, or excessive detour and invalid adjust_values are rejected
    for bad_detour in [-1, 0, 50_000_001] {
        assert!(
            session
                .add_line(
                    &context(),
                    &slide_id,
                    &LineDraft {
                        name: "Bad Detour".to_owned(),
                        from: ShapePoint { x: 0, y: 0 },
                        to: ShapePoint {
                            x: 500_000,
                            y: 500_000,
                        },
                        geometry: Some("bentConnector3".to_owned()),
                        detour: Some(bad_detour),
                        ..LineDraft::default()
                    },
                )
                .is_err(),
            "expected detour {bad_detour} to be rejected"
        );
    }
    assert!(
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: "Bad Adjust".to_owned(),
                    from: ShapePoint { x: 0, y: 0 },
                    to: ShapePoint {
                        x: 500_000,
                        y: 500_000,
                    },
                    geometry: Some("bentConnector3".to_owned()),
                    adjust_values: Some(BTreeMap::from([("bogus".to_owned(), 0.5)])),
                    ..LineDraft::default()
                },
            )
            .is_err()
    );
}

fn rendered_connector_vertices(shape: &ShapeSnapshot) -> Vec<(f64, f64)> {
    let adjustments: HashMap<String, f64> = shape
        .adjust_values
        .iter()
        .map(|(k, v)| (k.clone(), *v))
        .collect();
    let commands = connector_geometry_for_rendering(&shape.geometry, &adjustments)
        .unwrap_or_else(|| panic!("unsupported connector geometry {}", shape.geometry));
    let cx = shape.x as f64 + shape.width as f64 / 2.0;
    let cy = shape.y as f64 + shape.height as f64 / 2.0;
    let angle = shape.rotation_deg.to_radians();
    let (sin, cos) = angle.sin_cos();
    let sx = if shape.flip_h { -1.0 } else { 1.0 };
    let sy = if shape.flip_v { -1.0 } else { 1.0 };

    let mut vertices = Vec::new();
    for cmd in commands {
        let (u, v) = match cmd {
            GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => (x, y),
            GeometryPathCommand::Cubic { x, y, .. } | GeometryPathCommand::Quad { x, y, .. } => {
                (x, y)
            }
            GeometryPathCommand::Close => continue,
        };
        let px = shape.x as f64 + u * shape.width as f64;
        let py = shape.y as f64 + v * shape.height as f64;
        let dx = (px - cx) * sx;
        let dy = (py - cy) * sy;
        let out = (cx + dx * cos - dy * sin, cy + dx * sin + dy * cos);
        if vertices.last().is_none_or(|&(lx, ly): &(f64, f64)| {
            (lx - out.0).abs() > 1.0 || (ly - out.1).abs() > 1.0
        }) {
            vertices.push(out);
        }
    }
    vertices
}

fn assert_segment_direction(
    label: &str,
    a: (f64, f64),
    b: (f64, f64),
    expected_dx_sign: i8,
    expected_dy_sign: i8,
) {
    let dx = b.0 - a.0;
    let dy = b.1 - a.1;
    if expected_dx_sign > 0 {
        assert!(
            dx > 1_000.0 && dy.abs() < 10.0,
            "{label}: expected +X, got ({dx}, {dy})"
        );
    } else if expected_dx_sign < 0 {
        assert!(
            dx < -1_000.0 && dy.abs() < 10.0,
            "{label}: expected -X, got ({dx}, {dy})"
        );
    } else if expected_dy_sign > 0 {
        assert!(
            dy > 1_000.0 && dx.abs() < 10.0,
            "{label}: expected +Y, got ({dx}, {dy})"
        );
    } else {
        assert!(
            dy < -1_000.0 && dx.abs() < 10.0,
            "{label}: expected -Y, got ({dx}, {dy})"
        );
    }
}

fn assert_exit_side(label: &str, vertices: &[(f64, f64)], side: ConnectorSide) {
    assert!(vertices.len() >= 2, "{label}: expected at least 2 vertices");
    let (sx, sy) = match side {
        ConnectorSide::Right => (1, 0),
        ConnectorSide::Left => (-1, 0),
        ConnectorSide::Bottom => (0, 1),
        ConnectorSide::Top => (0, -1),
    };
    assert_segment_direction(
        &format!("{label} exit {side:?}"),
        vertices[0],
        vertices[1],
        sx,
        sy,
    );
}

fn assert_entry_side(label: &str, vertices: &[(f64, f64)], side: ConnectorSide) {
    assert!(vertices.len() >= 2, "{label}: expected at least 2 vertices");
    let n = vertices.len();
    let (sx, sy) = match side {
        ConnectorSide::Left => (1, 0),
        ConnectorSide::Right => (-1, 0),
        ConnectorSide::Top => (0, 1),
        ConnectorSide::Bottom => (0, -1),
    };
    assert_segment_direction(
        &format!("{label} entry {side:?}"),
        vertices[n - 2],
        vertices[n - 1],
        sx,
        sy,
    );
}

fn assert_all_guide_vals_fit_i32(xml: &str) {
    let mut rest = xml;
    let mut count = 0usize;
    while let Some(pos) = rest.find(r#"fmla="val "#) {
        let after = &rest[pos + r#"fmla="val "#.len()..];
        let end = after.find('"').expect("unterminated fmla attribute");
        let num = &after[..end];
        num.parse::<i32>()
            .unwrap_or_else(|e| panic!("guide fmla=\"val {num}\" overflows i32: {e}"));
        count += 1;
        rest = &after[end + 1..];
    }
    assert!(
        count > 0,
        "expected at least one <a:gd fmla=\"val N\"/> in saved XML"
    );
}

#[test]
fn collinear_connectors_route_exact_sides_detour_cleanly_and_stay_within_i32_guides() {
    let session = DeckSession::open(SOURCE, 44).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();

    let cases: [(
        &str,
        ShapePoint,
        ShapePoint,
        ConnectorSide,
        ConnectorSide,
        i64,
    ); 10] = [
        (
            "Top->Right dx==0",
            ShapePoint {
                x: 400_000,
                y: 500_000,
            },
            ShapePoint {
                x: 400_000,
                y: 200_000,
            },
            ConnectorSide::Top,
            ConnectorSide::Right,
            200_000,
        ),
        (
            "Right->Top dx==0",
            ShapePoint {
                x: 400_000,
                y: 200_000,
            },
            ShapePoint {
                x: 400_000,
                y: 500_000,
            },
            ConnectorSide::Right,
            ConnectorSide::Top,
            200_000,
        ),
        (
            "Right->Top dy==0",
            ShapePoint {
                x: 200_000,
                y: 300_000,
            },
            ShapePoint {
                x: 600_000,
                y: 300_000,
            },
            ConnectorSide::Right,
            ConnectorSide::Top,
            200_000,
        ),
        (
            "Right->Left dy==0 back-wrap",
            ShapePoint {
                x: 800_000,
                y: 300_000,
            },
            ShapePoint {
                x: 400_000,
                y: 300_000,
            },
            ConnectorSide::Right,
            ConnectorSide::Left,
            200_000,
        ),
        (
            "Right->Left dx==0",
            ShapePoint {
                x: 400_000,
                y: 200_000,
            },
            ShapePoint {
                x: 400_000,
                y: 600_000,
            },
            ConnectorSide::Right,
            ConnectorSide::Left,
            200_000,
        ),
        (
            "Bottom->Top dx==0 back-wrap",
            ShapePoint {
                x: 400_000,
                y: 600_000,
            },
            ShapePoint {
                x: 400_000,
                y: 200_000,
            },
            ConnectorSide::Bottom,
            ConnectorSide::Top,
            200_000,
        ),
        (
            "Bottom->Top dy==0",
            ShapePoint {
                x: 200_000,
                y: 300_000,
            },
            ShapePoint {
                x: 600_000,
                y: 300_000,
            },
            ConnectorSide::Bottom,
            ConnectorSide::Top,
            200_000,
        ),
        (
            "Bottom->Bottom dy==0 U-turn",
            ShapePoint {
                x: 787 * 9525,
                y: 306 * 9525,
            },
            ShapePoint {
                x: 560 * 9525,
                y: 306 * 9525,
            },
            ConnectorSide::Bottom,
            ConnectorSide::Bottom,
            48 * 9525,
        ),
        (
            "Right->Right dx==0 U-turn",
            ShapePoint {
                x: 500_000,
                y: 200_000,
            },
            ShapePoint {
                x: 500_000,
                y: 600_000,
            },
            ConnectorSide::Right,
            ConnectorSide::Right,
            200_000,
        ),
        (
            "Nearly collinear Right->Right dx==10",
            ShapePoint {
                x: 500_000,
                y: 200_000,
            },
            ShapePoint {
                x: 500_010,
                y: 600_000,
            },
            ConnectorSide::Right,
            ConnectorSide::Right,
            457_200,
        ),
    ];

    for (name, from, to, from_side, to_side, detour) in cases {
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: name.to_owned(),
                    from,
                    to,
                    geometry: Some("bentConnector3".to_owned()),
                    from_side: Some(from_side),
                    to_side: Some(to_side),
                    detour: Some(detour),
                    ..LineDraft::default()
                },
            )
            .unwrap();
        let (_, shape) = shape_named(&session, name);
        let vertices = rendered_connector_vertices(&shape);
        let first = vertices.first().copied().unwrap();
        let last = vertices.last().copied().unwrap();
        assert!(
            (first.0 - from.x as f64).abs() <= 1_300.0
                && (first.1 - from.y as f64).abs() <= 1_300.0,
            "{name}: start vertex {first:?} too far from {from:?}"
        );
        assert!(
            (last.0 - to.x as f64).abs() <= 1_300.0 && (last.1 - to.y as f64).abs() <= 1_300.0,
            "{name}: end vertex {last:?} too far from {to:?}"
        );
        assert_exit_side(name, &vertices, from_side);
        assert_entry_side(name, &vertices, to_side);

        // Collinear bentConnector5 back-wraps must detour off the shared axis (not a 1D spike)
        if name == "Right->Left dy==0 back-wrap" {
            let max_y_offset = vertices
                .iter()
                .map(|&(_, y)| (y - from.y as f64).abs())
                .fold(0.0_f64, f64::max);
            assert!(
                max_y_offset >= (detour as f64) - 2_000.0,
                "{name}: expected cross-axis detour >= {detour}, got {max_y_offset}"
            );
        }
        if name == "Bottom->Top dx==0 back-wrap" {
            let max_x_offset = vertices
                .iter()
                .map(|&(x, _)| (x - from.x as f64).abs())
                .fold(0.0_f64, f64::max);
            assert!(
                max_x_offset >= (detour as f64) - 2_000.0,
                "{name}: expected cross-axis detour >= {detour}, got {max_x_offset}"
            );
        }
    }

    // Clamp extreme explicit adjust_values and set_shape_adjust strictly inside PowerPoint's i32 limit
    let extreme = session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Extreme Adj".to_owned(),
                from: ShapePoint {
                    x: 100_000,
                    y: 100_000,
                },
                to: ShapePoint {
                    x: 500_000,
                    y: 400_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                adjust_values: Some(BTreeMap::from([("adj1".to_owned(), 1_000_000.0)])),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, extreme_shape) = shape_named(&session, "Extreme Adj");
    assert_eq!(
        extreme_shape.adjust_values.get("adj1").copied(),
        Some(21_474.0)
    );
    let clamped_set = session
        .set_shape_adjust(
            &context(),
            &slide_id,
            &extreme.shape_id,
            &BTreeMap::from([("adj1".to_owned(), -500_000.0)]),
        )
        .unwrap();
    assert_eq!(clamped_set.after.get("adj1").copied(), Some(-21_474.0));

    let xml = slide_xml(&session.save().unwrap());
    assert_all_guide_vals_fit_i32(&xml);
}

#[test]
fn connector_routing_scope_inference_symmetry_rotation_skip_and_defaults() {
    let session = DeckSession::open(SOURCE, 45).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();

    // [m2] Omitting geometry with side-routing options defaults to bentConnector3;
    // explicit straight or curvedConnector3..5 rejects side-routing options.
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Default Bent".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                from_side: Some(ConnectorSide::Right),
                to_side: Some(ConnectorSide::Right),
                detour: Some(200_000),
                ..LineDraft::default()
            },
        )
        .unwrap();
    assert_eq!(
        shape_named(&session, "Default Bent").1.geometry,
        "bentConnector3"
    );

    for unsupported in [
        "line",
        "straightConnector1",
        "curvedConnector3",
        "curvedConnector4",
        "curvedConnector5",
    ] {
        assert!(
            session
                .add_line(
                    &context(),
                    &slide_id,
                    &LineDraft {
                        name: format!("Reject {unsupported}"),
                        from: ShapePoint {
                            x: 200_000,
                            y: 200_000
                        },
                        to: ShapePoint {
                            x: 600_000,
                            y: 500_000
                        },
                        geometry: Some(unsupported.to_owned()),
                        from_side: Some(ConnectorSide::Right),
                        ..LineDraft::default()
                    },
                )
                .is_err(),
            "expected routing options on {unsupported} to be rejected"
        );
    }

    // [M1] curvedConnector2 preserves curvedConnector2 on a 2-segment L-bend and never emits curvedConnector3..5
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Curved L-Bend".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                geometry: Some("curvedConnector2".to_owned()),
                from_side: Some(ConnectorSide::Bottom),
                to_side: Some(ConnectorSide::Left),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, curved_lbend) = shape_named(&session, "Curved L-Bend");
    assert_eq!(curved_lbend.geometry, "curvedConnector2");
    assert_eq!(curved_lbend.rotation_deg, 90.0);

    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Curved Fallback UTurn".to_owned(),
                from: ShapePoint {
                    x: 200_000,
                    y: 200_000,
                },
                to: ShapePoint {
                    x: 600_000,
                    y: 500_000,
                },
                geometry: Some("curvedConnector2".to_owned()),
                from_side: Some(ConnectorSide::Right),
                to_side: Some(ConnectorSide::Right),
                detour: Some(200_000),
                ..LineDraft::default()
            },
        )
        .unwrap();
    assert_eq!(
        shape_named(&session, "Curved Fallback UTurn").1.geometry,
        "bentConnector3"
    );

    // [M3] Arrowheads never alter connector topology, and single-endpoint inference is symmetric across all 4 sides
    let box_receipt = session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "AnchorBox".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: 2_000_000,
                    y: 2_000_000,
                    width: 800_000,
                    height: 400_000,
                },
                fill: Some("#FFFFFF".to_owned()),
            },
        )
        .unwrap();
    let arrow_stroke = Some(ShapeStroke {
        color: Some("#000000".to_owned()),
        width_pt: Some(2.0),
        head_end: Some(LineEnd {
            end_type: "oval".to_owned(),
            width: None,
            length: None,
        }),
        tail_end: Some(LineEnd {
            end_type: "triangle".to_owned(),
            width: None,
            length: None,
        }),
        ..ShapeStroke::default()
    });
    for geom in ["bentConnector2", "bentConnector3"] {
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: format!("NoArrow-{geom}"),
                    from: ShapePoint {
                        x: 2_400_000,
                        y: 2_400_000,
                    },
                    to: ShapePoint {
                        x: 3_500_000,
                        y: 3_000_000,
                    },
                    geometry: Some(geom.to_owned()),
                    ..LineDraft::default()
                },
            )
            .unwrap();
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: format!("WithArrow-{geom}"),
                    from: ShapePoint {
                        x: 2_400_000,
                        y: 2_400_000,
                    },
                    to: ShapePoint {
                        x: 3_500_000,
                        y: 3_000_000,
                    },
                    geometry: Some(geom.to_owned()),
                    stroke: arrow_stroke.clone(),
                    ..LineDraft::default()
                },
            )
            .unwrap();
        let (_, plain) = shape_named(&session, &format!("NoArrow-{geom}"));
        let (_, arrowed) = shape_named(&session, &format!("WithArrow-{geom}"));
        assert_eq!(
            (
                &plain.geometry,
                plain.x,
                plain.y,
                plain.width,
                plain.height,
                plain.rotation_deg,
                plain.flip_h,
                plain.flip_v,
                &plain.adjust_values
            ),
            (
                &arrowed.geometry,
                arrowed.x,
                arrowed.y,
                arrowed.width,
                arrowed.height,
                arrowed.rotation_deg,
                arrowed.flip_h,
                arrowed.flip_v,
                &arrowed.adjust_values
            ),
            "arrowheads changed connector topology for {geom}"
        );
    }
    // Single-endpoint bentConnector2 infers perpendicular L-bend symmetrically for (None, Some(Left))
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "SingleToLeft".to_owned(),
                from: ShapePoint {
                    x: 1_200_000,
                    y: 1_200_000,
                },
                to: ShapePoint {
                    x: 2_000_000,
                    y: 2_200_000,
                },
                geometry: Some("bentConnector2".to_owned()),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, single_to_left) = shape_named(&session, "SingleToLeft");
    assert_eq!(single_to_left.geometry, "bentConnector2");
    assert_eq!(single_to_left.rotation_deg, 90.0);

    // [m1] Rotated shapes are skipped by infer_endpoint_side
    {
        let mut txn = session.yrs_doc().transact_mut();
        let shapes = txn.get_map("pptx:shapes").unwrap();
        let shape = shapes
            .get(&txn, &box_receipt.shape_id)
            .unwrap()
            .cast::<MapRef>()
            .unwrap();
        shape.insert(&mut txn, "rotationDeg", 45.0_f64);
    }
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "IgnoresRotated".to_owned(),
                from: ShapePoint {
                    x: 2_400_000,
                    y: 2_400_000,
                },
                to: ShapePoint {
                    x: 3_500_000,
                    y: 3_000_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, ignores_rotated) = shape_named(&session, "IgnoresRotated");
    assert_eq!(ignores_rotated.rotation_deg, 0.0);

    // [m1] Exact tie between two visible boxes prefers the top-most (latest in slide order)
    session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "BottomBox".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: 5_000_000,
                    y: 4_000_000,
                    width: 600_000,
                    height: 600_000,
                },
                fill: Some("#FFFFFF".to_owned()),
            },
        )
        .unwrap();
    session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "TopBox".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: 5_600_000,
                    y: 3_400_000,
                    width: 600_000,
                    height: 600_000,
                },
                fill: Some("#FFFFFF".to_owned()),
            },
        )
        .unwrap();
    // Point (5_600_000, 4_000_000) is on TopBox's Bottom/Left AND BottomBox's Top/Right with identical area & distance.
    // With horizontal_dominant (dx=900k > dy=200k), BottomBox offers Right (axis_tie=0) and TopBox offers Left (axis_tie=0);
    // TopBox is top-most so it wins -> Left exit!
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "TopMostTie".to_owned(),
                from: ShapePoint {
                    x: 5_600_000,
                    y: 4_000_000,
                },
                to: ShapePoint {
                    x: 6_500_000,
                    y: 4_200_000,
                },
                geometry: Some("bentConnector3".to_owned()),
                to_side: Some(ConnectorSide::Left),
                ..LineDraft::default()
            },
        )
        .unwrap();
    let (_, topmost_tie) = shape_named(&session, "TopMostTie");
    let vertices = rendered_connector_vertices(&topmost_tie);
    assert_exit_side("TopMostTie", &vertices, ConnectorSide::Left);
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
    assert!(
        serde_json::from_str::<LineDraft>(
            r#"{"from":{"x":0,"y":0},"to":{"x":10,"y":10},"fromSide":"center"}"#
        )
        .is_err()
    );
    let parsed: LineDraft = serde_json::from_str(
        r#"{"from":{"x":0,"y":0},"to":{"x":100,"y":200},"geometry":"bentConnector3","fromSide":"bottom","toSide":"top","detour":342900,"adjustValues":{"adj1":0.75}}"#,
    )
    .unwrap();
    assert_eq!(parsed.from_side, Some(ConnectorSide::Bottom));
    assert_eq!(parsed.to_side, Some(ConnectorSide::Top));
    assert_eq!(parsed.detour, Some(342_900));
    assert_eq!(
        parsed.adjust_values,
        Some(BTreeMap::from([("adj1".to_owned(), 0.75)]))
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
