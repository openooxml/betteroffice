use std::collections::BTreeMap;

use pptx_edit::{
    CommentFlavor, DeckSession, DeckSnapshot, EditCtx, EditError, EditFailureCode, EditRequest,
    PresetShapeDraft, ShapeDraft, ShapeKind, ShapeRect, ShapeSnapshot, ShapeStroke, SlideSize,
    SlideTransition, TextStyle, TextStylePatch, TransitionDirection, TransitionEffect,
    TransitionMotion, TransitionOrientation, TransitionSpeed,
};
use pptx_parse::Bullet;
use yrs::{Map, MapRef, ReadTxn, Transact};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const GRADIENT_OUTLINE_FIXTURE: &[u8] =
    include_bytes!("../../pptx-parse/tests/fixtures/gradient-outline.pptx");
const PROPOSAL_SLIDE_PROPS_FIXTURE: &[u8] = include_bytes!("fixtures/proposal-slide-props.pptx");
const NUMBERED_FIXTURE: &[u8] =
    include_bytes!("../../pptx-parse/tests/fixtures/slide-number-fields.pptx");

fn open_fixture() -> DeckSession {
    DeckSession::open(FIXTURE, 7).unwrap()
}

fn reopen(session: &DeckSession) -> DeckSession {
    DeckSession::open(&session.save().unwrap(), 8).unwrap()
}

fn context() -> EditCtx {
    EditCtx::local("test")
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn first_shape_of_kind(snapshot: &DeckSnapshot, kind: ShapeKind) -> (String, ShapeSnapshot) {
    snapshot
        .slides
        .iter()
        .find_map(|slide| {
            slide
                .shapes
                .iter()
                .find(|shape| shape.kind == kind && shape.source_id != 0)
                .map(|shape| (slide.id.clone(), shape.clone()))
        })
        .expect("fixture has a shape of the requested kind")
}

fn first_story(snapshot: &DeckSnapshot) -> (String, String, String) {
    snapshot
        .slides
        .iter()
        .find_map(|slide| {
            slide.shapes.iter().find_map(|shape| {
                shape
                    .text_stories
                    .first()
                    .map(|story| (slide.id.clone(), shape.id.clone(), story.id.clone()))
            })
        })
        .expect("fixture has a text story")
}

fn story_text(snapshot: &DeckSnapshot, story_id: &str) -> String {
    snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .flat_map(shape_stories)
        .find(|story| story.id == story_id)
        .map(|story| story.plain_text())
        .expect("story survives the round trip")
}

fn shape_stories(shape: &ShapeSnapshot) -> Vec<&pptx_edit::StorySnapshot> {
    let mut stories: Vec<_> = shape.text_stories.iter().collect();
    for child in &shape.children {
        stories.extend(shape_stories(child));
    }
    stories
}

#[test]
fn an_unedited_deck_saves_part_identical() {
    let session = open_fixture();
    assert_eq!(parts(&session.save().unwrap()), parts(FIXTURE));
}

#[test]
fn restored_connector_with_omitted_guide_saves_part_identical() {
    let mut entries = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let (_, slide) = entries
        .iter_mut()
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    *slide = br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <p:cSld><p:spTree><p:cxnSp>
        <p:nvCxnSpPr><p:cNvPr id="2" name="Connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>
        <a:prstGeom prst="bentConnector4"><a:avLst><a:gd name="adj1" fmla="*/ 50000 1 2"/>
        </a:avLst></a:prstGeom></p:spPr></p:cxnSp></p:spTree></p:cSld></p:sld>"#
        .to_vec();
    let source = ooxml_opc::rezip_parts(&entries).unwrap();
    let session = DeckSession::open(&source, 7).unwrap();
    let snapshot = session.snapshot().unwrap();
    let connector = &snapshot.slides[0].shapes[0];
    assert_eq!(connector.adjust_values.get("adj1"), Some(&0.25));
    {
        let mut txn = session.yrs_doc().transact_mut();
        let shape = txn
            .get_map("pptx:shapes")
            .unwrap()
            .get(&txn, &connector.id)
            .unwrap()
            .cast::<MapRef>()
            .unwrap();
        shape.insert(&mut txn, "adjustValuesJson", r#"{"adj1":0.25}"#);
    }
    let restored =
        DeckSession::open_from_update_with_source(&session.encode_state_as_update_v1(), &source, 8)
            .unwrap();
    assert_eq!(parts(&restored.save().unwrap()), parts(&source));
}

#[test]
fn an_unedited_deck_numbered_from_ten_saves_part_identical() {
    let session = DeckSession::open(NUMBERED_FIXTURE, 7).unwrap();
    assert_eq!(session.package().presentation.first_slide_num, 10);
    assert_eq!(parts(&session.save().unwrap()), parts(NUMBERED_FIXTURE));
    let restored = DeckSession::open_from_update_with_source(
        &session.encode_state_as_update_v1(),
        NUMBERED_FIXTURE,
        8,
    )
    .unwrap();
    assert_eq!(parts(&restored.save().unwrap()), parts(NUMBERED_FIXTURE));
}

#[test]
fn a_moved_shape_survives_reopen_and_other_parts_stay_byte_identical() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    session
        .move_shape(&context(), &slide_id, &shape.id, 1_111_111, 2_222_222)
        .unwrap();

    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 9).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    let moved = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|candidate| candidate.source_id == shape.source_id)
        .unwrap();
    assert_eq!((moved.x, moved.y), (1_111_111, 2_222_222));
    assert_eq!((moved.width, moved.height), (shape.width, shape.height));

    let source_slide_part = snapshot
        .slides
        .iter()
        .find(|slide| slide.shapes.iter().any(|s| s.source_id == shape.source_id))
        .and_then(|slide| slide.source_part_path.clone())
        .unwrap();
    let before = parts(FIXTURE);
    let after = parts(&saved);
    assert_eq!(before.len(), after.len());
    for (path, bytes) in &before {
        if path != &source_slide_part {
            assert_eq!(after.get(path), Some(bytes), "{path} should be untouched");
        }
    }
    assert_ne!(
        after.get(&source_slide_part),
        Some(&before[&source_slide_part])
    );
}

fn deck_of(shapes: &str) -> Vec<u8> {
    let mut entries = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let (_, slide) = entries
        .iter_mut()
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    *slide = format!(
        r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>"#
    )
    .into_bytes();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

#[test]
fn a_turned_connector_keeps_its_flip_its_line_and_its_link() {
    let deck = deck_of(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="Connector"/><p:cNvCxnSpPr><a:stCxn id="3" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm flipH="1"><a:off x="952500" y="952500"/><a:ext cx="1905000" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#,
    );
    let session = DeckSession::open(&deck, 7).unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    session
        .set_shape_rotation(&context(), &slide.id, &slide.shapes[0].id, 30.0)
        .unwrap();
    let saved = session.save().unwrap();
    let xml = String::from_utf8(parts(&saved)["ppt/slides/slide1.xml"].clone()).unwrap();
    assert!(xml.contains(r#" rot="1800000""#), "{xml}");
    assert!(xml.contains(r#"<a:stCxn id="3" idx="1"/>"#), "{xml}");
    let mut turned = DeckSession::open(&saved, 8)
        .unwrap()
        .snapshot()
        .unwrap()
        .slides[0]
        .shapes[0]
        .clone();
    assert_eq!(turned.rotation_deg, 30.0);
    turned.rotation_deg = 0.0;
    turned.id = slide.shapes[0].id.clone();
    assert_eq!(turned, slide.shapes[0]);
}

#[test]
fn a_group_without_a_size_is_not_turned() {
    let deck = deck_of(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="3" name="Child"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp></p:grpSp>"#,
    );
    let session = DeckSession::open(&deck, 7).unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    let group = &slide.shapes[0].id;
    assert!(matches!(
        session.set_shape_rotation(&context(), &slide.id, group, 30.0),
        Err(EditError::InvalidGeometry(_))
    ));
    let request: EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": session.version(),
        "steps": [{
            "op": "setShapeRotation",
            "target": {"slideId": slide.id, "shapeId": group},
            "degrees": 30
        }]
    }))
    .unwrap();
    assert_eq!(
        session
            .apply_edits(&request)
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::Unsupported
    );
    assert_eq!(parts(&session.save().unwrap()), parts(&deck));
}

#[test]
fn a_turn_changes_only_the_rotation_attribute() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    let part = snapshot
        .slides
        .iter()
        .find(|slide| slide.id == slide_id)
        .and_then(|slide| slide.source_part_path.clone())
        .unwrap();
    let slide_xml = |bytes: &[u8]| String::from_utf8(parts(bytes).remove(&part).unwrap()).unwrap();
    session
        .set_shape_rotation(&context(), &slide_id, &shape.id, -45.0)
        .unwrap();
    let turned = session.save().unwrap();
    let turned_xml = slide_xml(&turned);
    assert_eq!(turned_xml.matches(" rot=\"18900000\"").count(), 1);
    assert_eq!(
        turned_xml.replace(" rot=\"18900000\"", ""),
        slide_xml(FIXTURE)
    );

    session
        .set_shape_rotation(&context(), &slide_id, &shape.id, 0.0)
        .unwrap();
    assert_eq!(parts(&session.save().unwrap()), parts(FIXTURE));

    let reopened = DeckSession::open(&turned, 9).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    assert_eq!(shape.rotation_deg, 315.0);
    reopened
        .set_shape_rotation(&context(), &slide_id, &shape.id, 0.0)
        .unwrap();
    assert!(!slide_xml(&reopened.save().unwrap()).contains(" rot="));
}

#[test]
fn inserted_text_survives_reopen() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    let before = session.story(&story_id).unwrap().plain_text();
    session
        .insert_text(&context(), &story_id, 0, "Hello ", &TextStyle::default())
        .unwrap();

    let reopened = reopen(&session);
    let text = story_text(&reopened.snapshot().unwrap(), &story_id);
    assert_eq!(text, format!("Hello {before}"));
}

#[test]
fn a_formatted_range_survives_reopen() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    session
        .format_text(
            &context(),
            &story_id,
            0,
            3,
            &TextStylePatch {
                bold: Some(true),
                color: Some("#FF00AA".to_owned()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();

    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let story = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .flat_map(shape_stories)
        .find(|story| story.id == story_id)
        .unwrap();
    let first_run = &story.paragraphs[0].runs[0];
    assert_eq!(first_run.style.bold, Some(true));
    assert_eq!(first_run.style.color.as_deref(), Some("#FF00AA"));
}

#[test]
fn a_paragraph_alignment_survives_reopen() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    session
        .set_paragraph_alignment(&context(), &story_id, 0, 0, Some("ctr"))
        .unwrap();

    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let story = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .flat_map(shape_stories)
        .find(|story| story.id == story_id)
        .unwrap();
    assert_eq!(story.paragraphs[0].alignment.as_deref(), Some("ctr"));
}

#[test]
fn an_alignment_with_the_caret_at_the_story_end_reaches_the_last_paragraph() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    let length = session.story(&story_id).unwrap().length;
    session
        .set_paragraph_alignment(&context(), &story_id, length, length, Some("r"))
        .unwrap();

    let story = session.story(&story_id).unwrap();
    assert_eq!(
        story.paragraphs.last().unwrap().alignment.as_deref(),
        Some("r")
    );
}

#[test]
fn an_unknown_paragraph_alignment_is_rejected() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    let error = session
        .set_paragraph_alignment(&context(), &story_id, 0, 0, Some("middle"))
        .unwrap_err();
    assert!(matches!(error, EditError::InvalidText(message) if message.contains("middle")));
}

#[test]
fn fill_and_stroke_survive_reopen() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    session
        .set_shape_fill(&context(), &slide_id, &shape.id, Some("#FF0000"))
        .unwrap();
    session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &shape.id,
            &ShapeStroke {
                color: Some("#00FF00".to_owned()),
                width_pt: Some(2.0),
                ..ShapeStroke::default()
            },
        )
        .unwrap();

    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let restyled = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|candidate| candidate.source_id == shape.source_id)
        .unwrap();
    assert_eq!(restyled.resolved_fill_color.as_deref(), Some("#FF0000"));
    assert_eq!(restyled.resolved_outline_color.as_deref(), Some("#00FF00"));
    assert_eq!(restyled.outline.as_ref().unwrap().width, Some(25_400.0));
}

#[test]
fn a_width_only_stroke_edit_keeps_a_gradient_outline() {
    let session = DeckSession::open(GRADIENT_OUTLINE_FIXTURE, 21).unwrap();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = snapshot
        .slides
        .iter()
        .find_map(|slide| {
            slide
                .shapes
                .iter()
                .find(|shape| {
                    shape
                        .outline
                        .as_ref()
                        .is_some_and(|outline| outline.gradient.is_some())
                })
                .map(|shape| (slide.id.clone(), shape.clone()))
        })
        .expect("fixture has a gradient-stroked shape");
    session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &shape.id,
            &ShapeStroke {
                color: None,
                width_pt: Some(3.0),
                ..ShapeStroke::default()
            },
        )
        .unwrap();

    let reopened = reopen(&session);
    let restyled = reopened
        .snapshot()
        .unwrap()
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|candidate| candidate.source_id == shape.source_id)
        .cloned()
        .unwrap();
    let outline = restyled.outline.as_ref().unwrap();

    assert_eq!(outline.width, Some(38_100.0));
    assert_eq!(outline.gradient, shape.outline.as_ref().unwrap().gradient);
    assert!(outline.color.is_none());
}

#[test]
fn a_colour_stroke_edit_replaces_a_gradient_outline() {
    let session = DeckSession::open(GRADIENT_OUTLINE_FIXTURE, 22).unwrap();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = snapshot
        .slides
        .iter()
        .find_map(|slide| {
            slide
                .shapes
                .iter()
                .find(|shape| {
                    shape
                        .outline
                        .as_ref()
                        .is_some_and(|outline| outline.gradient.is_some())
                })
                .map(|shape| (slide.id.clone(), shape.clone()))
        })
        .expect("fixture has a gradient-stroked shape");
    session
        .set_shape_stroke(
            &context(),
            &slide_id,
            &shape.id,
            &ShapeStroke {
                color: Some("#00FF00".to_owned()),
                width_pt: None,
                ..ShapeStroke::default()
            },
        )
        .unwrap();

    assert!(
        session.snapshot().unwrap().slides[0].shapes[0]
            .outline
            .as_ref()
            .unwrap()
            .gradient
            .is_none()
    );

    let reopened = reopen(&session);
    let restyled = reopened
        .snapshot()
        .unwrap()
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|candidate| candidate.source_id == shape.source_id)
        .cloned()
        .unwrap();

    assert_eq!(restyled.resolved_outline_color.as_deref(), Some("#00FF00"));
    assert!(restyled.outline.as_ref().unwrap().gradient.is_none());
}

#[test]
fn added_shapes_survive_reopen() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let slide_id = snapshot.slides[0].id.clone();
    let shape_count = snapshot.slides[0].shapes.len();
    session
        .add_text_box(
            &context(),
            &slide_id,
            &ShapeDraft {
                name: "Note".to_owned(),
                rect: ShapeRect {
                    x: 100_000,
                    y: 200_000,
                    width: 3_000_000,
                    height: 500_000,
                },
                text: "Saved note".to_owned(),
                style: TextStyle {
                    bold: Some(true),
                    font_size_pt: Some(20.0),
                    color: Some("#112233".to_owned()),
                    ..TextStyle::default()
                },
                text_anchor: None,
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();
    let mut adjustments = BTreeMap::new();
    adjustments.insert("adj".to_owned(), 0.3);
    let ellipse = session
        .add_shape(
            &context(),
            &slide_id,
            &PresetShapeDraft {
                name: "Badge".to_owned(),
                geometry: "roundRect".to_owned(),
                rect: ShapeRect {
                    x: 400_000,
                    y: 400_000,
                    width: 1_000_000,
                    height: 1_000_000,
                },
                fill: Some("#00AAFF".to_owned()),
                text: None,
                style: None,
                text_anchor: None,
            },
        )
        .unwrap();
    session
        .set_shape_adjust(&context(), &slide_id, &ellipse.shape_id, &adjustments)
        .unwrap();

    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let shapes = &snapshot.slides[0].shapes;
    assert_eq!(shapes.len(), shape_count + 2);
    let note = &shapes[shape_count];
    assert_eq!(note.name, "Note");
    assert_eq!((note.x, note.y), (100_000, 200_000));
    assert_eq!(note.text_stories[0].plain_text(), "Saved note");
    let run = &note.text_stories[0].paragraphs[0].runs[0];
    assert_eq!(run.style.bold, Some(true));
    assert_eq!(run.style.font_size_pt, Some(20.0));
    assert_eq!(run.style.color.as_deref(), Some("#112233"));
    let badge = &shapes[shape_count + 1];
    assert_eq!(badge.geometry, "roundRect");
    assert_eq!(badge.resolved_fill_color.as_deref(), Some("#00AAFF"));
    assert_eq!(badge.adjust_values.get("adj"), Some(&0.3));
}

#[test]
fn a_removed_shape_stays_removed_after_reopen() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    let slide_part = snapshot
        .slides
        .iter()
        .find(|slide| slide.id == slide_id)
        .and_then(|slide| slide.source_part_path.clone())
        .unwrap();
    let shape_count = snapshot
        .slides
        .iter()
        .find(|slide| slide.id == slide_id)
        .unwrap()
        .shapes
        .len();
    session
        .remove_shape(&context(), &slide_id, &shape.id)
        .unwrap();

    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let slide = snapshot
        .slides
        .iter()
        .find(|slide| slide.source_part_path.as_deref() == Some(slide_part.as_str()))
        .unwrap();
    assert_eq!(slide.shapes.len(), shape_count - 1);
    assert!(
        slide
            .shapes
            .iter()
            .all(|candidate| candidate.source_id != shape.source_id)
    );
}

#[test]
fn slide_insert_delete_and_move_survive_reopen() {
    let session = open_fixture();
    let baseline: Vec<String> = session
        .snapshot()
        .unwrap()
        .slides
        .iter()
        .map(|slide| slide.source_part_path.clone().unwrap())
        .collect();
    assert_eq!(baseline.len(), 3);

    let inserted = session.insert_slide(&context(), 1, None).unwrap();
    session
        .add_text_box(
            &context(),
            &inserted.slide_id,
            &ShapeDraft {
                name: "Fresh".to_owned(),
                rect: ShapeRect {
                    x: 0,
                    y: 0,
                    width: 2_000_000,
                    height: 1_000_000,
                },
                text: "Inserted slide".to_owned(),
                style: TextStyle::default(),
                text_anchor: None,
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();
    let reopened = reopen(&session);
    let package = reopened.package();
    assert_eq!(package.presentation.slides.len(), 4);
    assert_eq!(
        package.slides[1].layout_part_path.as_deref(),
        package
            .layouts
            .first()
            .map(|layout| layout.part_path.as_str())
    );
    let snapshot = reopened.snapshot().unwrap();
    assert_eq!(snapshot.slides.len(), 4);
    assert_eq!(
        snapshot.slides[1].shapes[0].text_stories[0].plain_text(),
        "Inserted slide"
    );

    let session = open_fixture();
    let first = session.snapshot().unwrap().slides[0].id.clone();
    session.delete_slide(&context(), &first).unwrap();
    let reopened = reopen(&session);
    let remaining: Vec<String> = reopened
        .snapshot()
        .unwrap()
        .slides
        .iter()
        .map(|slide| slide.source_part_path.clone().unwrap())
        .collect();
    assert_eq!(remaining, baseline[1..]);
    assert!(!parts(&session.save().unwrap()).contains_key(&baseline[0]));

    let session = open_fixture();
    let first = session.snapshot().unwrap().slides[0].id.clone();
    session.move_slide(&context(), &first, 2).unwrap();
    let reopened = reopen(&session);
    let order: Vec<String> = reopened
        .snapshot()
        .unwrap()
        .slides
        .iter()
        .map(|slide| slide.source_part_path.clone().unwrap())
        .collect();
    assert_eq!(
        order,
        [
            baseline[1].clone(),
            baseline[2].clone(),
            baseline[0].clone()
        ]
    );
}

#[test]
fn a_table_cell_edit_survives_reopen() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let story_id = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .flat_map(shape_stories)
        .map(|story| story.id.clone())
        .find(|id| id.contains(":table:"))
        .expect("fixture has a table story");
    let before = session.story(&story_id).unwrap().plain_text();
    session
        .insert_text(&context(), &story_id, 0, "Cell: ", &TextStyle::default())
        .unwrap();

    let reopened = reopen(&session);
    let text = story_text(&reopened.snapshot().unwrap(), &story_id);
    assert_eq!(text, format!("Cell: {before}"));
}

#[test]
fn a_paragraph_break_survives_reopen() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    let before = session.story(&story_id).unwrap();
    session
        .insert_paragraph_break(&context(), &story_id, 1)
        .unwrap();

    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let story = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .flat_map(shape_stories)
        .find(|story| story.id == story_id)
        .unwrap();
    assert_eq!(story.paragraphs.len(), before.paragraphs.len() + 1);
    assert_eq!(
        story.plain_text().replace('\n', ""),
        before.plain_text().replace('\n', "")
    );
}

#[test]
fn deleting_a_paragraph_break_merges_and_survives_reopen() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    let before = session.story(&story_id).unwrap();
    session
        .insert_paragraph_break(&context(), &story_id, 1)
        .unwrap();
    let split = session.story(&story_id).unwrap();
    session.add_undo_barrier();
    let receipt = session
        .delete_paragraph_break(&context(), &story_id, 1)
        .unwrap();
    assert_eq!(
        (receipt.start, receipt.end, receipt.text.as_str()),
        (1, 2, "\n")
    );
    let joined = session.story(&story_id).unwrap();
    assert_eq!(joined.plain_text(), before.plain_text());
    assert_eq!(joined.length, before.length);
    assert_eq!(joined.paragraphs[0].id, split.paragraphs[0].id);
    assert_eq!(
        joined.paragraphs[0].alignment,
        split.paragraphs[0].alignment
    );
    assert_eq!(joined.paragraphs[0].level, split.paragraphs[0].level);
    assert_eq!(
        joined.paragraphs[0].bullet_json,
        split.paragraphs[0].bullet_json
    );
    assert_eq!(joined.paragraphs[0].runs, before.paragraphs[0].runs);
    assert!(session.undo());
    assert_eq!(session.story(&story_id).unwrap(), split);
    assert!(session.redo());
    assert_eq!(session.story(&story_id).unwrap(), joined);

    let reopened = reopen(&session);
    let restored = reopened.story(&story_id).unwrap();
    assert_eq!(restored.plain_text(), joined.plain_text());
    assert_eq!(
        restored.paragraphs[0].alignment,
        joined.paragraphs[0].alignment
    );
    assert_eq!(restored.paragraphs[0].level, joined.paragraphs[0].level);
    assert_eq!(
        restored.paragraphs[0].bullet_json,
        joined.paragraphs[0].bullet_json
    );
    assert_eq!(restored.paragraphs[0].runs, joined.paragraphs[0].runs);
}

#[test]
fn deleting_a_paragraph_break_rejects_text_and_the_final_pilcrow() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    let story = session.story(&story_id).unwrap();
    let error = session
        .delete_paragraph_break(&context(), &story_id, 0)
        .unwrap_err();
    assert!(matches!(
        error,
        EditError::ParagraphBoundary { start: 0, end: 1 }
    ));
    let final_pilcrow = story.length - 1;
    let error = session
        .delete_paragraph_break(&context(), &story_id, final_pilcrow)
        .unwrap_err();
    assert!(matches!(
        error,
        EditError::OutOfBounds { index, length }
            if index == final_pilcrow && length == final_pilcrow
    ));
    assert_eq!(session.story(&story_id).unwrap(), story);
}

#[test]
fn an_edited_save_reaches_a_part_fixed_point() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    session
        .move_shape(&context(), &slide_id, &shape.id, 999_999, 888_888)
        .unwrap();
    let (_, _, story_id) = first_story(&snapshot);
    session
        .insert_text(&context(), &story_id, 0, "Twice ", &TextStyle::default())
        .unwrap();
    session.insert_slide(&context(), 3, None).unwrap();

    let first = session.save().unwrap();
    let second = DeckSession::open(&first, 9).unwrap().save().unwrap();
    assert_eq!(parts(&first), parts(&second));
}

#[test]
fn undo_restores_a_part_identical_save() {
    let session = open_fixture();
    let snapshot = session.snapshot().unwrap();
    let (slide_id, shape) = first_shape_of_kind(&snapshot, ShapeKind::Shape);
    session
        .move_shape(&context(), &slide_id, &shape.id, 555_555, 666_666)
        .unwrap();
    assert!(session.undo());
    assert_eq!(parts(&session.save().unwrap()), parts(FIXTURE));
}

#[test]
fn a_comment_added_to_the_demo_deck_survives_a_reopen() {
    let session = open_fixture();
    let slide = session.snapshot().unwrap().slides[1].id.clone();
    session
        .add_comment(
            &context(),
            &slide,
            "Ada Lovelace",
            "AL",
            "Tighten this claim.",
            "2026-09-01T10:00:00.000",
            1_828_800,
            914_400,
        )
        .unwrap();

    let saved = session.save().unwrap();
    let written = parts(&saved);
    assert!(written.contains_key("ppt/comments/comment2.xml"));
    assert!(written.contains_key("ppt/commentAuthors.xml"));

    let reopened = DeckSession::open(&saved, 12).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    assert_eq!(snapshot.comments.len(), 1);
    assert_eq!(snapshot.comments[0].text, "Tighten this claim.");
    assert_eq!(snapshot.comments[0].author, "Ada Lovelace");
    assert_eq!(snapshot.comments[0].slide_id, snapshot.slides[1].id);
    assert_eq!(snapshot.comments[0].x_emu, 1_828_800);
    assert_eq!(snapshot.comments[0].y_emu, 914_400);
}

#[test]
fn a_deck_with_no_comment_edits_keeps_every_part_untouched() {
    let source = include_bytes!("fixtures/modern-comments.pptx");
    let session = DeckSession::open(source, 719).unwrap();
    assert_eq!(parts(&session.save().unwrap()), parts(source));
}

#[test]
fn two_authors_on_one_slide_each_get_their_own_index_run() {
    let session = open_fixture();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    for (author, initials, text, created) in [
        (
            "Ada Lovelace",
            "AL",
            "First from Ada.",
            "2026-09-01T10:00:00.000",
        ),
        (
            "Grace Hopper",
            "GH",
            "First from Grace.",
            "2026-09-01T10:01:00.000",
        ),
        (
            "Ada Lovelace",
            "AL",
            "Second from Ada.",
            "2026-09-01T10:02:00.000",
        ),
    ] {
        session
            .add_comment(&context(), &slide, author, initials, text, created, 0, 0)
            .unwrap();
    }

    let saved = parts(&session.save().unwrap());
    let authors = String::from_utf8(saved["ppt/commentAuthors.xml"].clone()).unwrap();
    assert!(authors.contains(r#"id="0" initials="AL" lastIdx="2" name="Ada Lovelace""#));
    assert!(authors.contains(r#"id="1" initials="GH" lastIdx="1" name="Grace Hopper""#));

    let comments = String::from_utf8(saved["ppt/comments/comment1.xml"].clone()).unwrap();
    assert_eq!(comments.matches(r#"authorId="0""#).count(), 2);
    assert_eq!(comments.matches(r#"authorId="1""#).count(), 1);
    assert!(
        comments.contains(r#"idx="2""#),
        "Ada's second comment takes index 2"
    );
}

#[test]
fn an_empty_comment_is_rejected_at_the_edit() {
    let session = open_fixture();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    assert!(matches!(
        session.add_comment(
            &context(),
            &slide,
            "Ada",
            "AL",
            "",
            "2026-09-01T10:00:00.000",
            0,
            0
        ),
        Err(EditError::InvalidComment(_))
    ));
}

#[test]
fn a_comment_on_an_unknown_slide_is_rejected() {
    let session = open_fixture();
    assert!(matches!(
        session.add_comment(
            &context(),
            "slide:404:404",
            "Ada",
            "AL",
            "Nowhere.",
            "2026-09-01T10:00:00.000",
            0,
            0
        ),
        Err(EditError::SlideNotFound(_))
    ));
}

#[test]
fn removing_a_thread_root_removes_its_replies() {
    let session = open_fixture();
    session
        .set_comment_flavor(&context(), CommentFlavor::Modern)
        .unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    let root = session
        .add_comment(
            &context(),
            &slide,
            "Ada",
            "AL",
            "Root.",
            "2026-09-01T10:00:00.000",
            0,
            0,
        )
        .unwrap();
    session
        .reply_to_comment(
            &context(),
            &root.comment_id,
            "Grace",
            "GH",
            "Reply.",
            "2026-09-01T10:01:00.000",
        )
        .unwrap();
    assert_eq!(session.comments().unwrap().len(), 2);

    session
        .remove_comment(&context(), &root.comment_id)
        .unwrap();
    assert!(session.comments().unwrap().is_empty());
}

#[test]
fn an_unknown_comment_is_reported_not_ignored() {
    let session = open_fixture();
    assert!(matches!(
        session.remove_comment(&context(), "comment:0:0"),
        Err(EditError::CommentNotFound(_))
    ));
}

#[test]
fn a_comment_on_a_newly_inserted_slide_survives_the_save() {
    let session = open_fixture();
    let slide = session.insert_slide(&context(), 1, None).unwrap();
    session
        .add_comment(
            &context(),
            &slide.slide_id,
            "Ada Lovelace",
            "AL",
            "Fresh slide, fresh comment.",
            "2026-09-02T10:00:00.000",
            914_400,
            457_200,
        )
        .unwrap();

    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 13).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    assert_eq!(snapshot.slides.len(), 4);
    assert_eq!(
        snapshot.comments.len(),
        1,
        "a comment anchored to a minted slide must reach the saved deck"
    );
    assert_eq!(snapshot.comments[0].text, "Fresh slide, fresh comment.");
    assert_eq!(snapshot.comments[0].slide_id, snapshot.slides[1].id);
}

#[test]
fn width_edits_preserve_authored_gradient_geometry() {
    let mut parts = ooxml_opc::unzip_parts(GRADIENT_OUTLINE_FIXTURE).unwrap();
    let (_, slide) = parts
        .iter_mut()
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    *slide = String::from_utf8(slide.clone())
        .unwrap()
        .replace(
            "<a:gradFill>",
            "<a:gradFill flip=\"xy\" rotWithShape=\"0\">",
        )
        .replace("scaled=\"1\"", "scaled=\"0\"")
        .replace(
            "</a:gradFill>",
            "<a:tileRect l=\"10000\" t=\"20000\" r=\"30000\" b=\"40000\"/></a:gradFill>",
        )
        .into_bytes();
    let source = ooxml_opc::rezip_parts(&parts).unwrap();
    let session = DeckSession::open(&source, 32208).unwrap();
    let snapshot = session.snapshot().unwrap();
    session
        .set_shape_stroke(
            &EditCtx::local("test"),
            &snapshot.slides[0].id,
            &snapshot.slides[0].shapes[0].id,
            &ShapeStroke {
                color: None,
                width_pt: Some(3.0),
                ..ShapeStroke::default()
            },
        )
        .unwrap();
    let saved = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let xml = String::from_utf8(
        saved
            .iter()
            .find(|(path, _)| path == "ppt/slides/slide1.xml")
            .unwrap()
            .1
            .clone(),
    )
    .unwrap();
    assert_eq!(xml.matches("flip=\"xy\"").count(), 2);
    assert_eq!(xml.matches("scaled=\"0\"").count(), 2);
    assert_eq!(xml.matches("<a:tileRect").count(), 2);
    assert_eq!(xml.matches("rotWithShape=\"0\"").count(), 2);
}

#[test]
fn instantiated_rotated_flipped_placeholder_round_trips_on_save() {
    let mut archive_parts = ooxml_opc::unzip_parts(PROPOSAL_SLIDE_PROPS_FIXTURE).unwrap();
    let (_, layout_xml) = archive_parts
        .iter_mut()
        .find(|(path, _)| path == "ppt/slideLayouts/slideLayout1.xml")
        .unwrap();
    let patched = String::from_utf8(layout_xml.clone()).unwrap().replace(
        "<p:spPr/>",
        "<p:spPr><a:xfrm rot=\"1800000\" flipH=\"1\" flipV=\"1\"><a:off x=\"457200\" y=\"274638\"/><a:ext cx=\"8229600\" cy=\"1143000\"/></a:xfrm></p:spPr>",
    );
    assert!(patched.contains("rot=\"1800000\""));
    *layout_xml = patched.into_bytes();
    let source = ooxml_opc::rezip_parts(&archive_parts).unwrap();

    let session = DeckSession::open(&source, 32209).unwrap();
    session
        .insert_slide_with_placeholders(&context(), 1, Some("ppt/slideLayouts/slideLayout1.xml"))
        .unwrap();
    let live = session.snapshot().unwrap().slides[1].shapes[0].clone();
    assert!((live.rotation_deg - 30.0).abs() < 1e-6);
    assert!(live.flip_h);
    assert!(live.flip_v);

    let reopened = reopen(&session);
    let saved_shape = &reopened.snapshot().unwrap().slides[1].shapes[0];
    let (rotation, flip_h, flip_v) = saved_shape.inherited.map_or(
        (
            saved_shape.rotation_deg,
            saved_shape.flip_h,
            saved_shape.flip_v,
        ),
        |transform| (transform.rotation_deg, transform.flip_h, transform.flip_v),
    );
    assert!(
        (rotation - 30.0).abs() < 0.01,
        "expected rotation 30.0 after reopen, got {rotation}"
    );
    assert!(flip_h, "expected flip_h preserved after reopen");
    assert!(flip_v, "expected flip_v preserved after reopen");
    assert_eq!(
        saved_shape
            .placeholder
            .as_ref()
            .and_then(|ph| ph.placeholder_type.as_deref()),
        Some("title")
    );
}

fn text_box(session: &DeckSession, text: &str) -> (String, String) {
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let receipt = session
        .add_text_box(
            &context(),
            &slide_id,
            &ShapeDraft {
                name: "List".to_owned(),
                rect: ShapeRect {
                    x: 914_400,
                    y: 914_400,
                    width: 4_572_000,
                    height: 1_828_800,
                },
                text: text.replace('\n', ""),
                style: TextStyle::default(),
                text_anchor: None,
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();
    let story_id = session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.id == receipt.shape_id)
        .unwrap()
        .text_stories[0]
        .id
        .clone();
    for (index, _) in text.match_indices('\n') {
        session
            .insert_paragraph_break(&context(), &story_id, index as u32)
            .unwrap();
    }
    (slide_id, story_id)
}

fn numbers(start_at: u32) -> Bullet {
    Bullet::AutoNumber {
        scheme: "arabicPeriod".to_owned(),
        start_at,
        restart: false,
    }
}

fn first_slide_xml(session: &DeckSession) -> String {
    String::from_utf8(parts(&session.save().unwrap())["ppt/slides/slide1.xml"].clone()).unwrap()
}

#[test]
fn a_numbered_list_gets_room_for_its_markers_and_survives_reopen() {
    let session = open_fixture();
    let (_, story_id) = text_box(&session, "One\nTwo\nThree");
    session
        .set_paragraph_bullet(&context(), &story_id, 0, 5, Some(&numbers(1)))
        .unwrap();

    let story = session.story(&story_id).unwrap();
    assert!(story.paragraphs[0].bullet_json.is_some());
    assert!(story.paragraphs[1].bullet_json.is_some());
    assert_eq!(story.paragraphs[2].bullet_json, None);
    let room = story.paragraphs[0].margin_left.unwrap();
    assert!(room > 0);
    assert_eq!(story.paragraphs[0].indent, Some(-room));

    let xml = first_slide_xml(&session);
    let properties = format!(
        "indent=\"-{room}\" marL=\"{room}\"><a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"arabicPeriod\"/></a:pPr>"
    );
    assert_eq!(xml.matches(&properties).count(), 2, "{xml}");
    let reopened = reopen(&session);
    let snapshot = reopened.snapshot().unwrap();
    let story = snapshot.slides[0]
        .shapes
        .iter()
        .flat_map(shape_stories)
        .find(|story| story_text(&snapshot, &story.id).starts_with("One"))
        .unwrap();
    assert!(
        story.paragraphs[1]
            .bullet_json
            .as_deref()
            .unwrap()
            .contains("arabicPeriod")
    );
}

#[test]
fn enter_continues_a_list_and_undo_takes_it_away() {
    let session = open_fixture();
    let (_, story_id) = text_box(&session, "One");
    let before = session.story(&story_id).unwrap();
    session.add_undo_barrier();
    session
        .set_paragraph_bullet(&context(), &story_id, 0, 0, Some(&numbers(3)))
        .unwrap();
    session.add_undo_barrier();
    session
        .insert_paragraph_break(&context(), &story_id, 3)
        .unwrap();
    let story = session.story(&story_id).unwrap();
    assert_eq!(
        story.paragraphs[0].bullet_json,
        story.paragraphs[1].bullet_json
    );
    assert_eq!(
        story.paragraphs[0].margin_left,
        story.paragraphs[1].margin_left
    );
    let xml = first_slide_xml(&session);
    assert_eq!(
        xml.matches("<a:buAutoNum startAt=\"3\" type=\"arabicPeriod\"/>")
            .count(),
        2,
        "{}",
        &xml[xml.find("name=\"List\"").unwrap()..]
    );

    assert!(session.undo());
    assert!(session.undo());
    assert_eq!(session.story(&story_id).unwrap(), before);
}

#[test]
fn removing_a_list_restores_the_paragraph() {
    let session = open_fixture();
    let (_, story_id) = text_box(&session, "One\nTwo");
    let before = first_slide_xml(&session);
    for bullet in [None, Some(&Bullet::None)] {
        session
            .set_paragraph_bullet(&context(), &story_id, 0, 7, Some(&numbers(1)))
            .unwrap();
        session
            .set_paragraph_bullet(&context(), &story_id, 0, 7, bullet)
            .unwrap();
        let paragraph = &session.story(&story_id).unwrap().paragraphs[0];
        assert_eq!((paragraph.margin_left, paragraph.indent), (None, None));
        let xml = first_slide_xml(&session);
        assert!(!xml.contains("buAutoNum"));
        assert_eq!(bullet.is_none(), xml == before);
    }
}

#[test]
fn a_numbered_line_keeps_the_indent_it_has_in_the_file() {
    let deck = deck_of(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2000"/><a:t>One</a:t></a:r></a:p><a:p><a:pPr marL="342900" indent="-342900"/><a:r><a:rPr sz="2000"/><a:t>Two</a:t></a:r></a:p></p:txBody></p:sp>"#,
    );
    const ROOM: Option<i64> = Some(381_000);
    for added_above in [false, true] {
        let session = DeckSession::open(&deck, 7).unwrap();
        let (_, _, story) = first_story(&session.snapshot().unwrap());
        if added_above {
            session
                .insert_paragraph_break(&context(), &story, 0)
                .unwrap();
        }
        let first = u32::from(added_above);
        session
            .set_paragraph_bullet(&context(), &story, first, first + 7, Some(&numbers(1)))
            .unwrap();
        let lines = session.story(&story).unwrap().paragraphs;
        let margins: Vec<_> = lines[first as usize..]
            .iter()
            .map(|line| (line.margin_left, line.indent))
            .collect();
        assert_eq!(
            margins,
            [(ROOM, ROOM.map(|room| -room)), (None, None)],
            "added above: {added_above}"
        );
    }
}

#[test]
fn a_new_sign_leaves_the_symbol_font_of_the_old_one() {
    let deck = deck_of(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr marL="457200" indent="-457200"><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr><a:r><a:t>Point</a:t></a:r></a:p></p:txBody></p:sp>"#,
    );
    const OLD: &str = r#"<a:buFont typeface="Wingdings"/><a:buChar char="§"/>"#;
    const NEW: &str = r#"<a:buFont typeface="Arial"/><a:buChar char="-"/>"#;
    let sign = |value: &str| Bullet::Character {
        value: value.to_owned(),
    };
    type Edit = fn(&DeckSession, &str, &Bullet);
    let mark: Edit = |session, story, bullet| {
        session
            .set_paragraph_bullet(&context(), story, 0, 0, Some(bullet))
            .unwrap();
    };
    let split: Edit = |session, story, _| {
        session
            .insert_paragraph_break(&context(), story, 5)
            .unwrap();
    };
    let center: Edit = |session, story, _| {
        session
            .set_paragraph_alignment(&context(), story, 0, 0, Some("ctr"))
            .unwrap();
    };
    for (edits, bullet, expected) in [
        (&[center][..], "-", (1, 0)),
        (&[split], "-", (2, 0)),
        (&[mark], "§", (1, 0)),
        (&[mark], "-", (0, 1)),
        (&[mark, split], "-", (0, 2)),
    ] {
        let session = DeckSession::open(&deck, 7).unwrap();
        let (_, _, story) = first_story(&session.snapshot().unwrap());
        for edit in edits {
            edit(&session, &story, &sign(bullet));
        }
        let xml = first_slide_xml(&session);
        let found = (xml.matches(OLD).count(), xml.matches(NEW).count());
        assert_eq!(found, expected, "{xml}");
        assert_eq!(xml.matches("<a:buFont").count(), found.0 + found.1, "{xml}");
    }
}

#[test]
fn a_marker_never_costs_a_field() {
    for (cached, kept) in [("", false), ("12", true)] {
        let deck = deck_of(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>A</a:t></a:r><a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum"><a:t>{cached}</a:t></a:fld><a:r><a:t>B</a:t></a:r></a:p></p:txBody></p:sp>"#
        ));
        let session = DeckSession::open(&deck, 7).unwrap();
        let (_, _, story) = first_story(&session.snapshot().unwrap());
        let version = session.version();
        let numbered = session.set_paragraph_bullet(&context(), &story, 0, 1, Some(&numbers(1)));
        assert_eq!(numbered.is_ok(), kept, "{numbered:?}");
        assert_eq!(session.version() == version, !kept);
        let xml = first_slide_xml(&session);
        assert_eq!(xml.matches(r#"type="slidenum""#).count(), 1, "{xml}");
        assert_eq!(xml.contains("buAutoNum"), kept, "{xml}");
    }
}

#[test]
fn a_marker_taken_back_takes_its_font_colour_and_size_along() {
    let deck = deck_of(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:buFont typeface="Arial"/><a:buChar char="§"/></a:lvl1pPr></a:lstStyle><a:p><a:pPr indent="-342900" marL="342900"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPct val="150000"/><a:buFont typeface="Wingdings"/><a:buChar char="ü"/></a:pPr><a:r><a:t>One</a:t></a:r></a:p></p:txBody></p:sp>"#,
    );
    for (bullet, expected) in [
        (None, ""),
        (
            Some(Bullet::Character {
                value: "-".to_owned(),
            }),
            r#"<a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPct val="150000"/><a:buFont typeface="Arial"/><a:buChar char="-"/>"#,
        ),
    ] {
        let session = DeckSession::open(&deck, 7).unwrap();
        let (_, _, story) = first_story(&session.snapshot().unwrap());
        session
            .set_paragraph_bullet(&context(), &story, 0, 0, bullet.as_ref())
            .unwrap();
        let xml = first_slide_xml(&session);
        let expected = format!(
            r#"<a:pPr indent="-342900" marL="342900"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>{expected}</a:pPr>"#
        );
        assert!(xml.contains(&expected), "{xml}");
    }
}

#[test]
fn new_text_without_a_marker_gives_the_room_back() {
    let session = open_fixture();
    let (_, story) = text_box(&session, "One\nTwo");
    session
        .set_paragraph_bullet(&context(), &story, 0, 7, Some(&numbers(1)))
        .unwrap();
    let draft = |text: &str, bullet: Option<bool>| {
        serde_json::from_value(serde_json::json!({"runs": [{"text": text}], "bullet": bullet}))
            .unwrap()
    };
    let lines = session
        .set_story_paragraphs(
            &context(),
            &story,
            &[draft("One", Some(false)), draft("Two", Some(true))],
        )
        .unwrap()
        .paragraphs;
    assert_eq!((lines[0].margin_left, lines[0].indent), (None, None));
    let room = lines[1].margin_left.unwrap();
    assert!(room > 0);
    assert_eq!(lines[1].indent, Some(-room));
}

#[test]
fn a_marker_that_changes_nothing_keeps_the_version_and_the_history() {
    let session = open_fixture();
    let (_, _, story) = first_story(&session.snapshot().unwrap());
    session
        .insert_text(&context(), &story, 0, "Typed ", &TextStyle::default())
        .unwrap();
    let version = session.version();
    session
        .set_paragraph_bullet(&context(), &story, 0, 0, None)
        .unwrap();
    assert_eq!(session.version(), version);
    session.set_collaborative().unwrap();
    assert!(session.undo());
}

#[test]
fn an_invalid_bullet_is_rejected() {
    let session = open_fixture();
    let (_, _, story_id) = first_story(&session.snapshot().unwrap());
    for bullet in [
        numbers(0),
        numbers(32_768),
        Bullet::AutoNumber {
            scheme: "stars".to_owned(),
            start_at: 1,
            restart: false,
        },
        Bullet::Character {
            value: " ".to_owned(),
        },
    ] {
        assert!(matches!(
            session.set_paragraph_bullet(&context(), &story_id, 0, 0, Some(&bullet)),
            Err(EditError::InvalidText(_))
        ));
    }
}

#[test]
fn an_empty_last_paragraph_gets_room_for_its_marker() {
    let session = open_fixture();
    let (_, story_id) = text_box(&session, "One\n");
    session
        .set_paragraph_bullet(&context(), &story_id, 4, 4, Some(&numbers(1)))
        .unwrap();
    let story = session.story(&story_id).unwrap();
    assert_eq!(story.paragraphs[0].margin_left, None);
    let room = story.paragraphs[1].margin_left.unwrap();
    assert!(room > 0);
    assert_eq!(story.paragraphs[1].indent, Some(-room));
}

#[test]
fn a_shared_deck_refuses_a_list_marker_and_brings_no_earlier_one_back() {
    for taken_back in [false, true] {
        let session = open_fixture();
        let (slide, shape, story) = first_story(&session.snapshot().unwrap());
        let file = session.story(&story).unwrap();
        session
            .set_paragraph_bullet(&context(), &story, 0, 0, Some(&numbers(1)))
            .unwrap();
        assert!(!taken_back || session.undo());
        let shown = session.story(&story).unwrap();
        assert_eq!(shown == file, taken_back);
        session.set_collaborative().unwrap();
        let refused = EditError::CollaborativeStructureOperation.to_string();
        for bullet in [None, Some(&numbers(1)), Some(&Bullet::None)] {
            let error = session
                .set_paragraph_bullet(&context(), &story, 0, 0, bullet)
                .unwrap_err();
            assert_eq!(error.to_string(), refused);
        }
        let steps = serde_json::json!([{
            "op": "setParagraphBullet",
            "target": {
                "kind": "range", "slideId": slide, "shapeId": shape,
                "storyId": story, "start": 0, "end": 0,
            },
            "bullet": null,
        }]);
        let request = serde_json::json!({"expectVersion": session.version(), "steps": steps});
        let request: EditRequest = serde_json::from_value(request).unwrap();
        for refusal in [
            session.validate_edits(&request).unwrap().unwrap_err(),
            session.apply_edits(&request).unwrap().unwrap_err(),
        ] {
            assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
            assert_eq!(refusal.failure.message, refused);
        }
        assert!(!session.undo());
        assert!(!session.redo());
        assert_eq!(session.story(&story).unwrap(), shown);
    }
}

#[test]
fn only_a_deck_with_a_new_list_marker_asks_for_this_release() {
    let session = open_fixture();
    let (_, _, story) = first_story(&session.snapshot().unwrap());
    let set = |bullet: Option<&Bullet>, end: u32| {
        session.set_paragraph_bullet(&context(), &story, 0, end, bullet)
    };
    set(None, 0).unwrap();
    set(Some(&numbers(0)), 0).unwrap_err();
    set(Some(&numbers(1)), u32::MAX).unwrap_err();
    assert_eq!(stored_version(&session), 2.5);
    set(Some(&numbers(1)), 0).unwrap();
    assert_eq!(stored_version(&session), 2.6);
    assert!(session.undo());
    assert_eq!(stored_version(&session), 2.6);
    assert_eq!(stored_version(&reopen(&session)), 2.5);
}

const PRESENTATION: &str = "ppt/presentation.xml";
const STANDARD: SlideSize = SlideSize {
    width: 9_144_000,
    height: 6_858_000,
};

fn presentation_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes)[PRESENTATION].clone()).unwrap()
}

fn with_presentation(edit: impl Fn(&str) -> String) -> Vec<u8> {
    let mut entries = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let (_, xml) = entries
        .iter_mut()
        .find(|(path, _)| path == PRESENTATION)
        .unwrap();
    *xml = edit(std::str::from_utf8(xml).unwrap()).into_bytes();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

#[test]
fn a_new_slide_size_changes_only_the_size_element() {
    let source = with_presentation(|xml| {
        xml.replace(
            r#"<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>"#,
            "<!-- size -->\n  <p:sldSz  cy='6858000' cx='12192000' type='custom' />",
        )
    });
    for (size, expected) in [
        (
            (9_144_000, 6_858_000),
            "cy='6858000' cx='9144000' type='screen4x3' />",
        ),
        (
            (6_858_000, 9_906_000),
            "cy='9906000' cx='6858000' type='A4' />",
        ),
        ((914_400, 51_206_400), "cy='51206400' cx='914400' />"),
    ] {
        let session = DeckSession::open(&source, 7).unwrap();
        let size = SlideSize {
            width: size.0,
            height: size.1,
        };
        let before = session.snapshot().unwrap();
        let receipt = session.set_slide_size(&context(), size).unwrap();
        assert_eq!(receipt.before.width, 12_192_000);
        assert_eq!(receipt.after, size);
        let saved = session.save().unwrap();
        let mut wanted = parts(&source);
        let xml = presentation_xml(&source)
            .replace("cy='6858000' cx='12192000' type='custom' />", expected);
        wanted.insert(PRESENTATION.to_owned(), xml.into_bytes());
        assert_eq!(parts(&saved), wanted);
        let reopened = DeckSession::open(&saved, 8).unwrap();
        assert_eq!(reopened.slide_size().unwrap(), size);
        assert_eq!(reopened.snapshot().unwrap().slides, before.slides);
    }
}

#[test]
fn a_missing_slide_size_is_added_in_schema_order() {
    let source = with_presentation(|xml| {
        xml.replace(
            r#"<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>"#,
            "",
        )
    });
    let session = DeckSession::open(&source, 7).unwrap();
    session.set_slide_size(&context(), STANDARD).unwrap();
    let xml = presentation_xml(&session.save().unwrap());
    assert!(xml.contains("</p:sldIdLst><p:sldSz "));
    assert_eq!(xml.matches("sldSz").count(), 1);
    assert_eq!(reopen(&session).slide_size().unwrap(), STANDARD);
}

#[test]
fn a_slide_size_undoes_syncs_and_saves_with_new_slides() {
    let session = open_fixture();
    let before = session.snapshot().unwrap();
    session.set_slide_size(&context(), STANDARD).unwrap();
    let epoch = session.version();
    session.set_slide_size(&context(), STANDARD).unwrap();
    assert_eq!(session.version(), epoch);
    let changed = session.snapshot().unwrap();
    assert!(session.undo());
    assert!(!session.can_undo());
    assert_eq!(session.snapshot().unwrap(), before);
    assert_eq!(parts(&session.save().unwrap()), parts(FIXTURE));
    assert!(session.redo());
    assert_eq!(session.snapshot().unwrap(), changed);

    let replica =
        DeckSession::open_from_update_with_source(&session.encode_state_as_update_v1(), FIXTURE, 9)
            .unwrap();
    assert_eq!(replica.slide_size().unwrap(), STANDARD);
    assert_eq!(
        parts(&replica.save().unwrap()),
        parts(&session.save().unwrap())
    );

    session.insert_slide(&context(), 1, None).unwrap();
    let reopened = reopen(&session);
    assert_eq!(reopened.slide_size().unwrap(), STANDARD);
    assert_eq!(
        reopened.snapshot().unwrap().slides.len(),
        before.slides.len() + 1
    );
}

#[test]
fn a_shared_deck_refuses_a_slide_size_and_brings_no_earlier_one_back() {
    for taken_back in [false, true] {
        let session = open_fixture();
        let file = session.slide_size().unwrap();
        session.set_slide_size(&context(), STANDARD).unwrap();
        assert!(!taken_back || session.undo());
        let size = session.slide_size().unwrap();
        assert_eq!(size == file, taken_back);
        session.set_collaborative().unwrap();
        let refused = EditError::CollaborativeStructureOperation.to_string();
        for other in [file, STANDARD] {
            let error = session.set_slide_size(&context(), other).unwrap_err();
            assert_eq!(error.to_string(), refused);
        }
        let steps = serde_json::json!([{"op": "setSlideSize", "size": STANDARD}]);
        let request = serde_json::json!({"expectVersion": session.version(), "steps": steps});
        let request: EditRequest = serde_json::from_value(request).unwrap();
        for refusal in [
            session.validate_edits(&request).unwrap().unwrap_err(),
            session.apply_edits(&request).unwrap().unwrap_err(),
        ] {
            assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
            assert_eq!(refusal.failure.message, refused);
        }
        assert!(!session.undo());
        assert!(!session.redo());
        assert_eq!(session.slide_size().unwrap(), size);
    }
}

fn stored_version(session: &DeckSession) -> f64 {
    let txn = session.yrs_doc().transact();
    let meta = txn.get_map("pptx:meta").unwrap();
    match meta.get(&txn, "schemaVersion") {
        Some(yrs::Out::Any(yrs::Any::Number(version))) => version,
        other => panic!("{other:?}"),
    }
}

#[test]
fn only_a_deck_with_another_slide_size_asks_for_this_release() {
    for batch in [false, true] {
        let session = open_fixture();
        let file = session.slide_size().unwrap();
        session.set_slide_size(&context(), file).unwrap();
        assert_eq!(stored_version(&session), 2.5);
        if batch {
            let steps = serde_json::json!([{"op": "setSlideSize", "size": STANDARD}]);
            let request = serde_json::json!({"expectVersion": session.version(), "steps": steps});
            let request: EditRequest = serde_json::from_value(request).unwrap();
            session.apply_edits(&request).unwrap().unwrap();
        } else {
            session.set_slide_size(&context(), STANDARD).unwrap();
        }
        assert_eq!(stored_version(&session), 2.6);
        for (step, size) in [
            (DeckSession::undo as fn(&DeckSession) -> bool, file),
            (DeckSession::redo, STANDARD),
        ] {
            assert!(step(&session));
            assert_eq!(session.slide_size().unwrap(), size);
            assert_eq!(stored_version(&session), 2.6);
        }
        assert_eq!(stored_version(&reopen(&session)), 2.5);
    }
}

#[test]
fn a_shared_deck_shows_and_saves_the_slide_size_it_receives() {
    let shared = open_fixture();
    shared.set_collaborative().unwrap();
    let later = DeckSession::open(FIXTURE, 9).unwrap();
    later.set_slide_size(&context(), STANDARD).unwrap();
    let update = later.encode_state_as_update_v1();
    let shown = shared.apply_update_v1(&update).unwrap();
    assert_eq!((shown.width_emu, shown.height_emu), (9_144_000, 6_858_000));
    let (_, _, story) = first_story(&shown);
    shared
        .insert_text(&context(), &story, 0, "Shared ", &TextStyle::default())
        .unwrap();
    assert_eq!(reopen(&shared).slide_size().unwrap(), STANDARD);
    later
        .apply_update_v1(&shared.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(later.snapshot().unwrap(), shared.snapshot().unwrap());
    assert_eq!(
        parts(&later.save().unwrap()),
        parts(&shared.save().unwrap())
    );
}

#[test]
fn slide_sizes_outside_the_schema_range_are_refused() {
    let session = open_fixture();
    for (width, height) in [(914_399, 6_858_000), (9_144_000, 51_206_401), (-1, 0)] {
        assert!(matches!(
            session.set_slide_size(&context(), SlideSize { width, height }),
            Err(EditError::InvalidSlideSize { .. })
        ));
    }
    let peer = open_fixture();
    {
        let mut txn = peer.yrs_doc().transact_mut();
        let meta = txn.get_map("pptx:meta").unwrap();
        meta.insert(&mut txn, "widthEmu", 5_f64);
    }
    let before = session.snapshot().unwrap();
    assert!(
        session
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .is_err()
    );
    assert_eq!(session.snapshot().unwrap(), before);
    assert!(!session.can_undo());
}

#[test]
fn default_placeholders_follow_the_edited_slide_size() {
    let layout = "ppt/slideLayouts/slideLayout1.xml";
    let mut entries = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    for (path, xml) in &mut entries {
        if path == layout {
            *xml = br#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sldLayout>"#.to_vec();
        } else if path.starts_with("ppt/slideMasters/slideMaster") {
            let master = String::from_utf8(xml.clone()).unwrap();
            *xml = master.replace("<p:ph ", "<p:unplaced ").into_bytes();
        }
    }
    let source = ooxml_opc::rezip_parts(&entries).unwrap();
    let session = DeckSession::open(&source, 7).unwrap();
    let title_width = |index: u32| {
        session
            .insert_slide_with_placeholders(&context(), index, Some(layout))
            .unwrap();
        let slides = session.snapshot().unwrap().slides;
        slides[index as usize].shapes[0].width
    };
    let wide = title_width(0);
    session.set_slide_size(&context(), STANDARD).unwrap();
    let standard = title_width(1);
    assert!(standard < STANDARD.width);
    assert_eq!(wide * 9_144, standard * 12_192);
}

fn slide_part(session: &DeckSession, index: usize) -> String {
    session.snapshot().unwrap().slides[index]
        .source_part_path
        .clone()
        .unwrap()
}

fn hidden_slides(session: &DeckSession) -> Vec<Option<bool>> {
    let read = session.read_content(&Default::default()).unwrap().unwrap();
    read.slides.iter().map(|slide| slide.hidden).collect()
}

#[test]
fn hiding_a_slide_changes_only_its_show_attribute() {
    let session = open_fixture();
    let part = slide_part(&session, 0);
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let receipt = session
        .set_slide_hidden(&context(), &slide_id, true)
        .unwrap();
    assert_eq!((receipt.before, receipt.after), (Some(false), true));

    let saved = session.save().unwrap();
    let mut expected = parts(FIXTURE);
    let written = parts(&saved);
    let xml = String::from_utf8(written[&part].clone()).unwrap();
    assert_eq!(xml.matches(" show=\"0\"").count(), 1);
    expected.insert(part.clone(), xml.into_bytes());
    assert_eq!(written, expected);
    let source = String::from_utf8(parts(FIXTURE)[&part].clone()).unwrap();
    let hidden = String::from_utf8(written[&part].clone()).unwrap();
    assert_eq!(hidden.replacen(" show=\"0\"", "", 1), source);

    let reopened = DeckSession::open(&saved, 8).unwrap();
    assert_eq!(hidden_slides(&reopened)[0], Some(true));
    assert!(
        hidden_slides(&reopened)[1..]
            .iter()
            .all(|hidden| *hidden == Some(false))
    );
    let slide_id = reopened.snapshot().unwrap().slides[0].id.clone();
    let receipt = reopened
        .set_slide_hidden(&context(), &slide_id, false)
        .unwrap();
    assert_eq!((receipt.before, receipt.after), (Some(true), false));
    assert_eq!(parts(&reopened.save().unwrap()), parts(FIXTURE));
}

#[test]
fn hiding_and_showing_again_keeps_how_the_file_said_it() {
    let part = slide_part(&open_fixture(), 0);
    for (show, hidden) in [("1", false), ("true", false), ("0", true), ("false", true)] {
        let mut source = parts(FIXTURE);
        let xml = String::from_utf8(source[&part].clone()).unwrap();
        let xml = xml.replacen("<p:sld ", &format!("<p:sld show=\"{show}\" "), 1);
        source.insert(part.clone(), xml.into_bytes());
        let entries: Vec<_> = source.clone().into_iter().collect();
        let session = DeckSession::open(&ooxml_opc::rezip_parts(&entries).unwrap(), 8).unwrap();
        let slide_id = session.snapshot().unwrap().slides[0].id.clone();
        assert_eq!(hidden_slides(&session)[0], Some(hidden));
        session
            .set_slide_hidden(&context(), &slide_id, !hidden)
            .unwrap();
        assert_eq!(hidden_slides(&reopen(&session))[0], Some(!hidden));
        session
            .set_slide_hidden(&context(), &slide_id, hidden)
            .unwrap();
        assert_eq!(parts(&session.save().unwrap()), source, "show={show}");
    }
}

#[test]
fn hiding_a_slide_leaves_its_namespaces_alone() {
    const RELATIONSHIPS: &str =
        r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
    let part = slide_part(&open_fixture(), 0);
    let source = String::from_utf8(parts(FIXTURE)[&part].clone()).unwrap();
    assert_eq!(source.matches(RELATIONSHIPS).count(), 1);
    let below_the_root = source.replacen(RELATIONSHIPS, "", 1).replacen(
        "<p:cSld",
        &format!("<p:cSld{RELATIONSHIPS}"),
        1,
    );
    let strict = source
        .replace(
            "http://schemas.openxmlformats.org/presentationml/2006/main",
            "http://purl.oclc.org/ooxml/presentationml/main",
        )
        .replace(
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://purl.oclc.org/ooxml/drawingml/main",
        )
        .replace(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
        );
    for xml in [below_the_root, strict] {
        assert_ne!(xml, source);
        let mut entries = parts(FIXTURE);
        entries.insert(part.clone(), xml.clone().into_bytes());
        let entries: Vec<_> = entries.into_iter().collect();
        let session = DeckSession::open(&ooxml_opc::rezip_parts(&entries).unwrap(), 8).unwrap();
        let slide_id = session.snapshot().unwrap().slides[0].id.clone();
        session
            .set_slide_hidden(&context(), &slide_id, true)
            .unwrap();
        let hidden = session.save().unwrap();
        let written = String::from_utf8(parts(&hidden)[&part].clone()).unwrap();
        assert_eq!(written.matches(" show=\"0\"").count(), 1);
        assert_eq!(written.replacen(" show=\"0\"", "", 1), xml);
        let reopened = DeckSession::open(&hidden, 9).unwrap();
        reopened
            .set_slide_hidden(&context(), &slide_id, false)
            .unwrap();
        let shown = parts(&reopened.save().unwrap());
        assert_eq!(String::from_utf8(shown[&part].clone()).unwrap(), xml);
    }
}

#[test]
fn hiding_a_slide_undoes_syncs_and_follows_copies() {
    let session = open_fixture();
    let before = session.snapshot().unwrap();
    let slide_id = before.slides[0].id.clone();
    session
        .set_slide_hidden(&context(), &slide_id, true)
        .unwrap();
    session
        .set_slide_hidden(&context(), &slide_id, true)
        .unwrap();
    let hidden = session.snapshot().unwrap();
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
    assert_eq!(parts(&session.save().unwrap()), parts(FIXTURE));
    assert!(session.redo());
    assert_eq!(session.snapshot().unwrap(), hidden);

    let copy = session.duplicate_slide(&context(), &slide_id, 1).unwrap();
    let added = session.insert_slide(&context(), 2, None).unwrap();
    session
        .set_slide_hidden(&context(), &added.slide_id, true)
        .unwrap();
    session
        .set_slide_hidden(&context(), &slide_id, false)
        .unwrap();
    let shown = session.duplicate_slide(&context(), &slide_id, 3).unwrap();
    assert_eq!(
        hidden_slides(&session)[..4],
        [Some(false), Some(true), Some(true), Some(false)]
    );
    let replica = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 9).unwrap();
    assert_eq!(hidden_slides(&replica), hidden_slides(&session));
    assert_eq!(hidden_slides(&reopen(&session)), hidden_slides(&session));

    session
        .set_slide_hidden(&context(), &copy.slide_id, false)
        .unwrap();
    session
        .set_slide_hidden(&context(), &shown.slide_id, true)
        .unwrap();
    assert_eq!(hidden_slides(&reopen(&session)), hidden_slides(&session));
    session
        .set_slide_hidden(&context(), &slide_id, true)
        .unwrap();
    session
        .set_slide_hidden(&context(), &slide_id, false)
        .unwrap();
    assert_eq!(session.snapshot().unwrap().slides[0], before.slides[0]);
    assert!(matches!(
        session.set_slide_hidden(&context(), "missing", true),
        Err(EditError::SlideNotFound(_))
    ));
}

#[test]
fn a_slide_hidden_with_other_edits_keeps_them_all() {
    let session = open_fixture();
    let (slide_id, shape_id, story_id) = first_story(&session.snapshot().unwrap());
    session
        .insert_text(&context(), &story_id, 0, "Hidden ", &TextStyle::default())
        .unwrap();
    session
        .move_shape(&context(), &slide_id, &shape_id, 123_456, 234_567)
        .unwrap();
    session
        .set_slide_hidden(&context(), &slide_id, true)
        .unwrap();
    let reopened = reopen(&session);
    assert!(hidden_slides(&reopened).contains(&Some(true)));
    let reopened = reopened.snapshot().unwrap();
    let slide = reopened
        .slides
        .iter()
        .find(|slide| slide.id == slide_id)
        .unwrap();
    assert!(story_text(&reopened, &story_id).starts_with("Hidden "));
    let shape = slide
        .shapes
        .iter()
        .find(|shape| shape.id == shape_id)
        .unwrap();
    assert_eq!((shape.x, shape.y), (123_456, 234_567));
}

const SLIDE: &str = "ppt/slides/slide1.xml";
const TIMING: &str = "<p:timing><p:tnLst/></p:timing>";

fn slide_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes)[SLIDE].clone()).unwrap()
}

/// The fixture with `markup` between the colour map and the timing of its first slide.
fn with_transition(markup: &str) -> Vec<u8> {
    let mut entries = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    let (_, xml) = entries.iter_mut().find(|(path, _)| path == SLIDE).unwrap();
    let slide = std::str::from_utf8(xml).unwrap();
    let body = slide.split("</p:cSld>").next().unwrap();
    *xml = format!(
        "{body}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{markup}{TIMING}</p:sld>"
    )
    .into_bytes();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

fn first_slide(session: &DeckSession) -> pptx_edit::SlideSnapshot {
    let slides = session.snapshot().unwrap().slides;
    slides
        .into_iter()
        .find(|slide| slide.source_part_path.as_deref() == Some(SLIDE))
        .unwrap()
}

fn transition(effect: TransitionEffect) -> SlideTransition {
    SlideTransition {
        effect,
        speed: None,
        duration_ms: None,
        advance_on_click: true,
        advance_after_ms: None,
    }
}

const VORTEX: &str = r#"
  <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="slow" p14:dur="4400"><p14:vortex dir="r"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>
  "#;

#[test]
fn transitions_write_in_schema_order_and_read_back() {
    let source = with_transition("");
    for (value, written) in [
        (
            transition(TransitionEffect::Fade {
                through_black: true,
            }),
            r#"<p:transition><p:fade thruBlk="1"/></p:transition>"#,
        ),
        (
            SlideTransition {
                speed: Some(TransitionSpeed::Medium),
                ..transition(TransitionEffect::Push {
                    direction: TransitionDirection::Up,
                })
            },
            r#"<p:transition spd="med"><p:push dir="u"/></p:transition>"#,
        ),
        (
            transition(TransitionEffect::Wipe {
                direction: TransitionDirection::Left,
            }),
            "<p:transition><p:wipe/></p:transition>",
        ),
        (
            transition(TransitionEffect::Split {
                orientation: TransitionOrientation::Vertical,
                motion: TransitionMotion::In,
            }),
            r#"<p:transition><p:split dir="in" orient="vert"/></p:transition>"#,
        ),
        (
            SlideTransition {
                advance_on_click: false,
                advance_after_ms: Some(5000),
                ..transition(TransitionEffect::None)
            },
            r#"<p:transition advClick="0" advTm="5000"/>"#,
        ),
        (
            SlideTransition {
                duration_ms: Some(1500),
                ..transition(TransitionEffect::Cut {
                    through_black: false,
                })
            },
            concat!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">"#,
                r#"<mc:Choice Requires="p14" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">"#,
                r#"<p:transition p14:dur="1500" spd="slow"><p:cut/></p:transition></mc:Choice>"#,
                r#"<mc:Fallback><p:transition spd="slow"><p:cut/></p:transition></mc:Fallback></mc:AlternateContent>"#,
            ),
        ),
    ] {
        let session = DeckSession::open(&source, 7).unwrap();
        let slide = first_slide(&session).id;
        let receipt = session
            .set_slide_transition(&context(), &[&slide], Some(&value))
            .unwrap();
        assert_eq!(receipt.changed_slides, [slide.as_str()]);
        let saved = session.save().unwrap();
        let mut expected = parts(&source);
        let xml = slide_xml(&source).replace(TIMING, &format!("{written}{TIMING}"));
        expected.insert(SLIDE.to_owned(), xml.into_bytes());
        assert_eq!(slide_xml(&saved), String::from_utf8_lossy(&expected[SLIDE]));
        assert_eq!(parts(&saved), expected);
        let reopened = DeckSession::open(&saved, 8).unwrap();
        assert_eq!(
            first_slide(&reopened).transition.as_deref(),
            receipt.after.as_ref()
        );
        reopened
            .set_slide_transition::<&str>(&context(), &[&first_slide(&reopened).id], None)
            .unwrap();
        assert_eq!(parts(&reopened.save().unwrap()), parts(&source));
    }
}

#[test]
fn only_a_deck_with_another_transition_asks_for_this_release_and_a_shared_one_refuses_it() {
    let wipe = transition(TransitionEffect::Wipe {
        direction: TransitionDirection::Down,
    });
    for batch in [false, true] {
        let session = open_fixture();
        let slide = session.snapshot().unwrap().slides[0].id.clone();
        let target = serde_json::json!({"slideId": slide});
        let step = |transition: Option<&SlideTransition>| {
            let steps = serde_json::json!([
                {"op": "setSlideTransition", "target": target, "transition": transition}
            ]);
            let request = serde_json::json!({"expectVersion": session.version(), "steps": steps});
            serde_json::from_value::<EditRequest>(request).unwrap()
        };
        session
            .set_slide_transition(&context(), &[&slide], None)
            .unwrap();
        assert_eq!(stored_version(&session), 2.5);
        if batch {
            session.apply_edits(&step(Some(&wipe))).unwrap().unwrap();
        } else {
            session
                .set_slide_transition(&context(), &[&slide], Some(&wipe))
                .unwrap();
        }
        assert_eq!(stored_version(&session), 2.6);
        assert!(session.undo());
        assert_eq!(stored_version(&session), 2.6);
        assert!(session.redo());
        assert_eq!(stored_version(&reopen(&session)), 2.5);

        session.set_collaborative().unwrap();
        let before = session.snapshot().unwrap();
        let refused = EditError::CollaborativeStructureOperation.to_string();
        for other in [None, Some(&wipe)] {
            let error = session.set_slide_transition(&context(), &[&slide], other);
            assert_eq!(error.unwrap_err().to_string(), refused);
            let refusal = session.apply_edits(&step(other)).unwrap().unwrap_err();
            assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
        }
        assert!(!session.undo() && !session.redo());
        assert_eq!(session.snapshot().unwrap(), before);
    }
}

#[test]
fn an_unknown_transition_survives_other_edits_until_it_is_replaced() {
    let source = with_transition(VORTEX);
    let session = DeckSession::open(&source, 7).unwrap();
    let slide = first_slide(&session);
    let vortex = slide.transition.clone().unwrap();
    assert_eq!(
        *vortex,
        SlideTransition {
            speed: Some(TransitionSpeed::Slow),
            duration_ms: Some(4400),
            ..transition(TransitionEffect::Other {
                name: "vortex".into()
            })
        }
    );
    let shape = slide
        .shapes
        .iter()
        .find(|shape| shape.kind == ShapeKind::Shape)
        .unwrap();
    session
        .move_shape(&context(), &slide.id, &shape.id, 123_456, 234_567)
        .unwrap();
    assert!(slide_xml(&session.save().unwrap()).contains(VORTEX));
    session.undo();

    let ids = [slide.id.as_str()];
    let fade = transition(TransitionEffect::Fade {
        through_black: false,
    });
    session
        .set_slide_transition(&context(), &ids, Some(&fade))
        .unwrap();
    let xml = slide_xml(&session.save().unwrap());
    assert!(!xml.contains("AlternateContent"));
    assert!(xml.contains("<p:transition><p:fade/></p:transition>"));
    let kept = session
        .set_slide_transition(&context(), &ids, Some(&vortex))
        .unwrap();
    assert_eq!(kept.changed_slides, ids);
    assert_eq!(parts(&session.save().unwrap()), parts(&source));
    let retimed = SlideTransition {
        advance_after_ms: Some(1000),
        ..*vortex
    };
    let version = session.version();
    assert!(matches!(
        session.set_slide_transition(&context(), &ids, Some(&retimed)),
        Err(EditError::InvalidTransition(_))
    ));
    assert_eq!(session.version(), version);
}

#[test]
fn a_replaced_transition_keeps_its_sound() {
    let sound = r#"<p:sndAc><p:stSnd><p:snd r:embed="rId9" name="chime.wav"/></p:stSnd></p:sndAc>"#;
    let source = with_transition(&format!(
        r#"<p:transition spd="slow"><p:dissolve/>{sound}</p:transition>"#
    ));
    let session = DeckSession::open(&source, 7).unwrap();
    let slide = first_slide(&session);
    let wipe = transition(TransitionEffect::Wipe {
        direction: TransitionDirection::Down,
    });
    session
        .set_slide_transition(&context(), &[slide.id], Some(&wipe))
        .unwrap();
    let xml = slide_xml(&session.save().unwrap());
    assert!(xml.contains(r#"<p:transition><p:wipe dir="d"/><p:sndAc>"#));
    assert_eq!(xml.matches("chime.wav").count(), 1);
}

#[test]
fn animations_in_one_branch_with_the_transition_stay() {
    const SHARED: &str = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition p14:dur="700"><p:dissolve/></p:transition><p:timing><p:tnLst><p:par><p:cTn id="1"/></p:par></p:tnLst></p:timing></mc:Choice><mc:Fallback><p:transition><p:dissolve/></p:transition><p:timing><p:tnLst><p:par><p:cTn id="1"/></p:par></p:tnLst></p:timing></mc:Fallback></mc:AlternateContent>"#;
    let source = {
        let mut entries = ooxml_opc::unzip_parts(&with_transition(SHARED)).unwrap();
        let (_, xml) = entries.iter_mut().find(|(path, _)| path == SLIDE).unwrap();
        *xml = String::from_utf8(xml.clone())
            .unwrap()
            .replace(TIMING, "")
            .into_bytes();
        ooxml_opc::rezip_parts(&entries).unwrap()
    };
    let fade = transition(TransitionEffect::Fade {
        through_black: false,
    });
    for (set, transitions) in [(Some(&fade), 1), (None, 0)] {
        let session = DeckSession::open(&source, 7).unwrap();
        let slide = first_slide(&session);
        session
            .set_slide_transition(&context(), &[slide.id], set)
            .unwrap();
        let xml = slide_xml(&session.save().unwrap());
        assert_eq!(xml.matches("<p:timing>").count(), 2, "{xml}");
        assert_eq!(xml.matches("<p:transition").count(), transitions, "{xml}");
        assert!(!xml.contains("<p:dissolve/>"), "{xml}");
    }
}

#[test]
fn a_replaced_transition_keeps_a_sound_with_its_own_namespaces() {
    const REL: &str =
        r#"xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
    let sound = |own: &str| {
        format!(
            r#"<p:sndAc><p:stSnd><p:snd {own} q:embed="rId9" name="chime.wav"/></p:stSnd></p:sndAc>"#
        )
    };
    let kept = format!("<p:sndAc {REL}>");
    for (old, expected) in [
        (
            format!("<p:transition><p:dissolve/>{}</p:transition>", sound(REL)),
            "<p:sndAc>",
        ),
        (
            format!(
                "<p:transition {REL}><p:dissolve/>{}</p:transition>",
                sound("")
            ),
            kept.as_str(),
        ),
        (
            format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" {REL}><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition p14:dur="900"><p:dissolve/>{0}</p:transition></mc:Choice><mc:Fallback><p:transition><p:dissolve/>{0}</p:transition></mc:Fallback></mc:AlternateContent>"#,
                sound("")
            ),
            kept.as_str(),
        ),
    ] {
        let session = DeckSession::open(&with_transition(&old), 7).unwrap();
        let slide = first_slide(&session);
        let fade = transition(TransitionEffect::Fade {
            through_black: false,
        });
        session
            .set_slide_transition(&context(), &[slide.id], Some(&fade))
            .unwrap();
        let saved = session.save().unwrap();
        let xml = slide_xml(&saved);
        assert!(xml.contains(&format!("<p:fade/>{expected}")), "{xml}");
        assert_eq!(xml.matches("chime.wav").count(), 1);
        DeckSession::open(&saved, 8).unwrap();
    }
}

#[test]
fn one_transition_for_all_slides_is_one_undo_step_and_follows_copies() {
    let session = open_fixture();
    let before = session.snapshot().unwrap();
    let ids: Vec<_> = before.slides.iter().map(|slide| slide.id.clone()).collect();
    let push = SlideTransition {
        duration_ms: Some(600),
        ..transition(TransitionEffect::Push {
            direction: TransitionDirection::Right,
        })
    };
    let receipt = session
        .set_slide_transition(&context(), &ids, Some(&push))
        .unwrap();
    assert_eq!(receipt.changed_slides, ids);
    let after = receipt.after.unwrap();
    assert_eq!(after.speed, Some(TransitionSpeed::Medium));
    let again = session
        .set_slide_transition(&context(), &ids, Some(&push))
        .unwrap();
    assert_eq!(again.changed_slides, ids[..0]);
    let changed = session.snapshot().unwrap();
    assert!(session.undo());
    assert!(!session.can_undo());
    assert_eq!(session.snapshot().unwrap(), before);
    assert_eq!(parts(&session.save().unwrap()), parts(FIXTURE));
    assert!(session.redo());
    assert_eq!(session.snapshot().unwrap(), changed);

    session.duplicate_slide(&context(), &ids[0], 1).unwrap();
    let added = session.insert_slide(&context(), 2, None).unwrap();
    session
        .set_slide_transition(&context(), &[added.slide_id], Some(&push))
        .unwrap();
    let replica = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 9).unwrap();
    assert_eq!(replica.snapshot().unwrap(), session.snapshot().unwrap());
    let reopened = reopen(&session).snapshot().unwrap();
    assert_eq!(reopened.slides.len(), ids.len() + 2);
    for slide in &reopened.slides {
        assert_eq!(slide.transition.as_deref(), Some(&after));
    }

    let version = session.version();
    assert!(matches!(
        session.set_slide_transition(&context(), &[ids[0].as_str(), "missing"], None),
        Err(EditError::SlideNotFound(_))
    ));
    assert_eq!(session.version(), version);
}
