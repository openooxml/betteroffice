use std::collections::BTreeMap;

use ooxml_drawingml::{GeometryPathCommand, connector_geometry_for_rendering};
use pptx_edit::{
    ConnectorSide, DeckSession, EditCtx, EditError, LineDraft, LineEnd, ProposalChangeKind,
    ProposalEdit, ProposalRequest, ShapePoint, ShapeRect, ShapeSnapshot, ShapeStroke,
};
use yrs::{Map, MapRef, ReadTxn, Transact};

const SOURCE: &[u8] = include_bytes!("fixtures/deck-schema-v2-connectors.pptx");
const NESTED: &[u8] = include_bytes!("fixtures/deck-schema-v2-nested-connectors.pptx");
const START: &str = r#"<a:stCxn id="2" idx="1"/>"#;
const END: &str = r#"<a:endCxn id="4" idx="2"/>"#;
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

fn with_slide(xml: String) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(SOURCE).unwrap();
    parts.iter_mut().find(|(path, _)| path == SLIDE).unwrap().1 = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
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
fn deleting_either_target_detaches_only_its_end_and_undo_restores_it() {
    let source = slide_xml(SOURCE);
    for (name, end) in [("Before", START), ("After", END)] {
        let session = DeckSession::open(SOURCE, 41).unwrap();
        let (slide, target) = shape_named(&session, name);
        session
            .remove_shape(&context(), &slide, &target.id)
            .unwrap();
        let saved = slide_xml(&session.save().unwrap());
        assert_eq!(connector(&saved), connector(&source).replace(end, ""));
        assert!(session.undo());
        assert_eq!(slide_xml(&session.save().unwrap()), source);
        assert!(session.redo());
        assert_eq!(slide_xml(&session.save().unwrap()), saved);
    }
}

#[test]
fn detaching_preserves_locks_extensions_and_an_already_dangling_end() {
    let start = "<a:stCxn idx='1' id='2' />";
    let xml = slide_xml(SOURCE)
        .replace(START, &format!("<a:cxnSpLocks noMove='1' />\n{start}"))
        .replace(
            END,
            concat!(
                "<a:endCxn idx='2' id='99' />",
                "<a:extLst><a:ext uri='custom'><a:stCxn id='2' idx='9'/></a:ext></a:extLst>"
            ),
        );
    let session = DeckSession::open(&with_slide(xml.clone()), 42).unwrap();
    let (slide, target) = shape_named(&session, "Before");
    session
        .remove_shape(&context(), &slide, &target.id)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(connector(&saved), connector(&xml).replace(start, ""));
}

#[test]
fn deleting_a_group_detaches_the_surviving_connector_from_its_children() {
    let session = DeckSession::open(NESTED, 43).unwrap();
    let (slide, group) = shape_named(&session, "Outer");
    session.remove_shape(&context(), &slide, &group.id).unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let source = slide_xml(NESTED);
    let outside = connector(source.rsplit_once("</p:grpSp>").unwrap().1);
    assert!(outside.contains(START) && outside.contains(END));
    assert_eq!(saved.matches("<p:cxnSp>").count(), 1);
    assert_eq!(
        connector(&saved),
        outside.replace(START, "").replace(END, "")
    );
}

#[test]
fn removing_one_group_child_in_the_writer_detaches_connectors_at_every_depth() {
    use pptx_parse::{DeckWrite, ShapePatch, ShapeWrite, SlideWrite, write_pptx_with_edits};

    let keep = |source_index| ShapeWrite::Keep { source_index };
    let deck = DeckWrite {
        slide_size: None,
        slides: vec![SlideWrite::Patch {
            part_path: SLIDE.to_owned(),
            shapes: vec![
                ShapeWrite::Patch {
                    source_index: 0,
                    patch: Box::new(ShapePatch {
                        children: vec![keep(1), keep(2), keep(3)],
                        ..ShapePatch::default()
                    }),
                },
                keep(1),
            ],
            background: None,
            layout_part_path: None,
            hidden: None,
            transition: None,
        }],
        comments: None,
        notes: None,
    };
    let package = pptx_parse::parse_pptx(NESTED).unwrap();
    let saved = slide_xml(&write_pptx_with_edits(&package, &deck).unwrap());
    let source = slide_xml(NESTED);
    assert_eq!(source.matches(START).count(), 3);
    assert_eq!(
        saved,
        source.replace(shape(&source, 2), "").replace(START, "")
    );
}

#[test]
fn deleting_a_target_detaches_both_ends_in_each_alternate_copy() {
    let xml = slide_xml(SOURCE);
    let line = connector(&xml).replace(END, r#"<a:endCxn id="2" idx="2"/>"#);
    let twins = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x" xmlns:x="urn:x">{line}</mc:Choice><mc:Fallback>{line}</mc:Fallback></mc:AlternateContent>"#
    );
    let source = with_slide(xml.replace(connector(&xml), &twins));
    let session = DeckSession::open(&source, 44).unwrap();
    let (slide, target) = shape_named(&session, "Before");
    session
        .remove_shape(&context(), &slide, &target.id)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(saved.matches("<p:cxnSp>").count(), 2);
    assert!(!saved.contains("stCxn"));
    assert!(!saved.contains("endCxn"));
}

#[test]
fn deleting_one_target_in_a_shared_fallback_keeps_the_other_attached() {
    let xml = slide_xml(SOURCE);
    let before = shape(&xml, 2);
    let after = shape(&xml, 4);
    let wrapper = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback>{before}{after}</mc:Fallback></mc:AlternateContent>"#
    );
    let source = with_slide(xml.replace(after, "").replace(before, &wrapper));
    let session = DeckSession::open(&source, 53).unwrap();
    let (slide, target) = shape_named(&session, "Before");
    session
        .remove_shape(&context(), &slide, &target.id)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    assert_eq!(shape(&saved, 4), after);
    assert_eq!(connector(&saved), connector(&xml).replace(START, ""));
}

#[test]
fn a_legacy_session_detaches_an_unmodeled_connector() {
    let session = DeckSession::open_from_update_with_source(V2_UPDATE, SOURCE, 45).unwrap();
    let (slide, target) = shape_named(&session, "After");
    session
        .remove_shape(&context(), &slide, &target.id)
        .unwrap();
    let saved = slide_xml(&session.save().unwrap());
    let source = slide_xml(SOURCE);
    assert_eq!(connector(&saved), connector(&source).replace(END, ""));
}

#[test]
fn a_concurrent_stroke_edit_survives_detachment_and_local_undo() {
    let left = DeckSession::open(SOURCE, 46).unwrap();
    let right = DeckSession::open(SOURCE, 47).unwrap();
    let base = left.encode_state_vector_v1();
    let (slide, target) = shape_named(&left, "Before");
    let (_, line) = shape_named(&right, "Straight Arrow Connector 2");
    left.remove_shape(&context(), &slide, &target.id).unwrap();
    right
        .set_shape_stroke(
            &context(),
            &slide,
            &line.id,
            &ShapeStroke {
                color: Some("#0088FF".to_owned()),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let styled = slide_xml(&right.save().unwrap());
    assert!(styled.contains("0088FF"));
    let deletion = left.encode_diff_v1(&base).unwrap();
    let stroke = right.encode_diff_v1(&base).unwrap();
    left.apply_update_v1(&stroke).unwrap();
    right.apply_update_v1(&deletion).unwrap();
    let saved = slide_xml(&left.save().unwrap());
    assert_eq!(saved, slide_xml(&right.save().unwrap()));
    assert_eq!(connector(&saved), connector(&styled).replace(START, ""));
    assert!(left.undo());
    let restored = slide_xml(&left.save().unwrap());
    assert_eq!(connector(&restored), connector(&styled));
}

#[test]
fn copies_detach_independently_and_inherit_prior_deletions() {
    let session = DeckSession::open(SOURCE, 48).unwrap();
    let ctx = context();
    let (slide, target) = shape_named(&session, "Before");
    session.duplicate_slide(&ctx, &slide, 1).unwrap();
    let copy = &session.snapshot().unwrap().slides[1];
    session
        .remove_shape(&ctx, &copy.id, &copy.shapes[2].id)
        .unwrap();
    let saved = session.save().unwrap();
    assert_eq!(slide_xml(&saved), slide_xml(SOURCE));
    session.remove_shape(&ctx, &slide, &target.id).unwrap();
    session.duplicate_slide(&ctx, &slide, 2).unwrap();
    let saved = parts(&session.save().unwrap());
    let source = slide_xml(SOURCE);
    for (part, end) in [
        (SLIDE, START),
        ("ppt/slides/slide2.xml", END),
        ("ppt/slides/slide3.xml", START),
    ] {
        let xml = std::str::from_utf8(&saved[part]).unwrap();
        assert_eq!(connector(xml), connector(&source).replace(end, ""));
    }
}

#[test]
fn reusing_a_deleted_id_after_reopening_cannot_reconnect_the_line() {
    let session = DeckSession::open(SOURCE, 49).unwrap();
    let (slide, target) = shape_named(&session, "After");
    session
        .remove_shape(&context(), &slide, &target.id)
        .unwrap();
    let reopened = DeckSession::open(&session.save().unwrap(), 50).unwrap();
    for (deck, expected_id) in [(&reopened, 4), (&session, 5)] {
        deck.add_line(
            &context(),
            &slide,
            &LineDraft {
                name: "Replacement".to_owned(),
                to: ShapePoint { x: 200_000, y: 0 },
                ..LineDraft::default()
            },
        )
        .unwrap();
        let saved = slide_xml(&deck.save().unwrap());
        assert!(saved.contains(&format!(
            r#"<p:cNvPr id="{expected_id}" name="Replacement"/>"#
        )));
        assert!(saved.contains("<p:cNvCxnSpPr/>"));
        assert!(!saved.contains("endCxn"));
    }
}

#[test]
fn deleting_the_target_and_connector_keeps_both_out_of_the_file() {
    let session = DeckSession::open(SOURCE, 51).unwrap();
    let slide = &session.snapshot().unwrap().slides[0];
    for shape in &slide.shapes[..2] {
        session
            .remove_shape(&context(), &slide.id, &shape.id)
            .unwrap();
    }
    let saved = slide_xml(&session.save().unwrap());
    assert!(!saved.contains("Before"));
    assert!(!saved.contains("cxnSp"));
    assert_eq!(shape(&saved, 4), shape(&slide_xml(SOURCE), 4));
}

#[test]
fn the_editor_cannot_delete_a_group_child_directly() {
    let session = DeckSession::open(NESTED, 52).unwrap();
    let (slide, group) = shape_named(&session, "Outer");
    assert!(matches!(
        session.remove_shape(&context(), &slide, &group.children[0].id),
        Err(EditError::ShapeNotFound(_))
    ));
    assert_eq!(slide_xml(&session.save().unwrap()), slide_xml(NESTED));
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
    let source = NESTED;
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

const SIDES: [ConnectorSide; 4] = [
    ConnectorSide::Top,
    ConnectorSide::Right,
    ConnectorSide::Bottom,
    ConnectorSide::Left,
];

fn outward(side: ConnectorSide) -> [f64; 2] {
    match side {
        ConnectorSide::Top => [0.0, -1.0],
        ConnectorSide::Right => [1.0, 0.0],
        ConnectorSide::Bottom => [0.0, 1.0],
        ConnectorSide::Left => [-1.0, 0.0],
    }
}

fn slide_points(shape: &ShapeSnapshot) -> Vec<[f64; 2]> {
    let adjustments = shape.adjust_values.clone().into_iter().collect();
    let (sin, cos) = shape.rotation_deg.to_radians().sin_cos();
    let [width, height] = [shape.width as f64, shape.height as f64];
    connector_geometry_for_rendering(&shape.geometry, &adjustments)
        .unwrap()
        .into_iter()
        .map(|command| {
            let (GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y }) = command
            else {
                panic!("{command:?}");
            };
            let dx = (x - 0.5) * width * if shape.flip_h { -1.0 } else { 1.0 };
            let dy = (y - 0.5) * height * if shape.flip_v { -1.0 } else { 1.0 };
            [
                shape.x as f64 + width / 2.0 + dx * cos - dy * sin,
                shape.y as f64 + height / 2.0 + dx * sin + dy * cos,
            ]
        })
        .collect()
}

#[test]
fn routed_connectors_leave_and_arrive_at_right_angles_to_their_sides() {
    let session = DeckSession::open(SOURCE, 41).unwrap();
    let slide_id = session.slide_ids().unwrap()[0].clone();
    let from = ShapePoint {
        x: 3_000_000,
        y: 2_000_000,
    };
    let spans = [-900_001, -10, 0, 10, 900_001];
    let mut routes = Vec::new();
    for dx in spans {
        for dy in spans.into_iter().filter(|dy| (dx, *dy) != (0, 0)) {
            let to = ShapePoint {
                x: from.x + dx,
                y: from.y + dy,
            };
            for from_side in SIDES {
                for to_side in SIDES {
                    for detour in [None, Some(2_500)] {
                        let name = format!("{dx} {dy} {from_side:?} {to_side:?} {detour:?}");
                        session
                            .add_line(
                                &context(),
                                &slide_id,
                                &LineDraft {
                                    name: name.clone(),
                                    from,
                                    to,
                                    from_side: Some(from_side),
                                    to_side: Some(to_side),
                                    detour,
                                    ..LineDraft::default()
                                },
                            )
                            .unwrap();
                        routes.push((name, to, from_side, to_side));
                    }
                }
            }
        }
    }
    let reopened = DeckSession::open(&session.save().unwrap(), 42).unwrap();
    for deck in [&session, &reopened] {
        let snapshot = deck.snapshot().unwrap();
        for (name, to, from_side, to_side) in &routes {
            let shape = snapshot.slides[0]
                .shapes
                .iter()
                .find(|shape| shape.name == *name)
                .unwrap();
            let mut points = slide_points(shape);
            for (point, end) in [(points[0], &from), (points[points.len() - 1], to)] {
                assert!(
                    (point[0] - end.x as f64).abs() <= 1_251.0
                        && (point[1] - end.y as f64).abs() <= 1_251.0,
                    "{name}: {points:?}"
                );
            }
            points.dedup_by(|a, b| (a[0] - b[0]).abs() < 1.0 && (a[1] - b[1]).abs() < 1.0);
            let directions: Vec<_> = points
                .windows(2)
                .map(|pair| [pair[1][0] - pair[0][0], pair[1][1] - pair[0][1]])
                .collect();
            for [dx, dy] in &directions {
                assert!(dx.abs() < 1.0 || dy.abs() < 1.0, "{name}: {points:?}");
            }
            let along = |[dx, dy]: [f64; 2], side: ConnectorSide| {
                let [x, y] = outward(side);
                dx * x + dy * y
            };
            assert!(along(directions[0], *from_side) > 1.0, "{name}: {points:?}");
            assert!(
                along(directions[directions.len() - 1], *to_side) < -1.0,
                "{name}: {points:?}"
            );
        }
    }
}

#[test]
fn routes_use_the_preset_with_the_bends_they_need() {
    use ConnectorSide::{Bottom, Left, Right, Top};
    let session = DeckSession::open(SOURCE, 43).unwrap();
    let slide_id = session.slide_ids().unwrap()[0].clone();
    let cases = [
        ((200, 300), Bottom, Top, "3 90 300x200 [0.5]"),
        ((200, 300), Right, Right, "3 0 200x300 [2.0]"),
        ((-400, 400), Right, Left, "5 0 400x400 [-0.5, 0.5, 1.5]"),
        ((400, 300), Right, Top, "2 0 400x300 []"),
        ((400, 300), Bottom, Left, "2 90 300x400 []"),
        ((400, 400), Left, Bottom, "4 0 400x400 [-0.5, 1.5]"),
    ];
    for ((dx, dy), from_side, to_side, expected) in cases {
        let name = format!("{from_side:?} {to_side:?} {dx}");
        session
            .add_line(
                &context(),
                &slide_id,
                &LineDraft {
                    name: name.clone(),
                    from: ShapePoint {
                        x: 800_000,
                        y: 200_000,
                    },
                    to: ShapePoint {
                        x: 800_000 + dx * 1_000,
                        y: 200_000 + dy * 1_000,
                    },
                    geometry: Some("bentConnector3".to_owned()),
                    from_side: Some(from_side),
                    to_side: Some(to_side),
                    detour: Some(200_000),
                    ..LineDraft::default()
                },
            )
            .unwrap();
        let (_, shape) = shape_named(&session, &name);
        let route = format!(
            "{} {} {}x{} {:?}",
            shape.geometry.trim_start_matches("bentConnector"),
            shape.rotation_deg,
            shape.width / 1_000,
            shape.height / 1_000,
            shape.adjust_values.values().collect::<Vec<_>>()
        );
        assert_eq!(route, expected, "{name}");
    }
}

#[test]
fn explicit_bends_replace_the_defaults_and_round_trip() {
    let session = DeckSession::open(SOURCE, 44).unwrap();
    let slide_id = session.slide_ids().unwrap()[0].clone();
    let line = LineDraft {
        name: "Bends".to_owned(),
        from: ShapePoint {
            x: 200_000,
            y: 200_000,
        },
        to: ShapePoint {
            x: 600_000,
            y: 500_000,
        },
        geometry: Some("bentConnector4".to_owned()),
        adjust_values: Some(BTreeMap::from([("adj1".to_owned(), 1.75)])),
        ..LineDraft::default()
    };
    session.add_line(&context(), &slide_id, &line).unwrap();
    session
        .add_line(
            &context(),
            &slide_id,
            &LineDraft {
                name: "Routed".to_owned(),
                from_side: Some(ConnectorSide::Bottom),
                to_side: Some(ConnectorSide::Top),
                ..line.clone()
            },
        )
        .unwrap();
    let reopened = DeckSession::open(&session.save().unwrap(), 45).unwrap();
    for deck in [&session, &reopened] {
        let (_, bends) = shape_named(deck, "Bends");
        assert_eq!(bends.rotation_deg, 0.0);
        assert_eq!(bends.adjust_values["adj1"], 1.75);
        let (_, routed) = shape_named(deck, "Routed");
        assert_eq!(routed.geometry, "bentConnector3");
        assert_eq!(routed.rotation_deg, 90.0);
        assert_eq!(routed.adjust_values["adj1"], 1.75);
    }

    let before = session.snapshot().unwrap();
    let sides = (Some(ConnectorSide::Right), Some(ConnectorSide::Left));
    let refused = |change: &dyn Fn(&mut LineDraft)| {
        let mut draft = line.clone();
        change(&mut draft);
        session.add_line(&context(), &slide_id, &draft).unwrap_err()
    };
    for change in [
        &(|draft: &mut LineDraft| draft.from_side = sides.0) as &dyn Fn(&mut LineDraft),
        &|draft| draft.to_side = sides.1,
        &|draft| draft.detour = Some(200_000),
        &|draft| {
            (draft.from_side, draft.to_side) = sides;
            draft.geometry = Some("curvedConnector2".to_owned());
        },
        &|draft| {
            (draft.from_side, draft.to_side) = sides;
            draft.detour = Some(2_499);
        },
        &|draft| {
            (draft.from_side, draft.to_side) = sides;
            draft.detour = Some(50_000_001);
        },
    ] {
        assert!(matches!(refused(change), EditError::InvalidGeometry(_)));
    }
    for (geometry, guide, value) in [
        ("bentConnector2", "adj1", 0.5),
        ("bentConnector3", "adj2", 0.5),
        ("curvedConnector3", "adj1", 0.5),
        ("bentConnector3", "adj1", 21_475.0),
        ("bentConnector3", "adj1", f64::NAN),
    ] {
        let error = refused(&|draft| {
            draft.geometry = Some(geometry.to_owned());
            draft.adjust_values = Some(BTreeMap::from([(guide.to_owned(), value)]));
        });
        assert!(
            matches!(error, EditError::InvalidAdjustment(_)),
            "{geometry} {guide} {value}"
        );
    }
    assert_eq!(session.snapshot().unwrap(), before);
}
