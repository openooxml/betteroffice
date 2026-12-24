//! PowerPoint refuses a deck in which a shape lists only some of its preset's adjustments.

use std::collections::BTreeMap;

use ooxml_drawingml::preset_geometry_adjustment_list;
use pptx_edit::{DeckSession, EditCtx, PresetShapeDraft, ShapeRect};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

/// Presets with several adjustments, or with `hf` and `vf` beside theirs.
const PRESETS: &str = "pentagon hexagon heptagon decagon star5 star6 star7 star10 round2SameRect \
    round2DiagRect snipRoundRect snip2SameRect snip2DiagRect pie blockArc chord arc rightArrow \
    leftArrow upArrow downArrow stripedRightArrow notchedRightArrow bentUpArrow leftRightArrow \
    upDownArrow leftUpArrow leftRightUpArrow quadArrow leftArrowCallout rightArrowCallout \
    upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout \
    bentArrow uturnArrow circularArrow leftCircularArrow leftRightCircularArrow curvedRightArrow \
    curvedLeftArrow curvedUpArrow curvedDownArrow swooshArrow halfFrame corner leftBrace \
    rightBrace bentConnector4 bentConnector5 curvedConnector4 curvedConnector5 callout1 callout2 \
    callout3 accentCallout1 borderCallout2 accentBorderCallout3 wedgeRectCallout \
    wedgeRoundRectCallout wedgeEllipseCallout cloudCallout ribbon ribbon2 ellipseRibbon \
    ellipseRibbon2 leftRightRibbon wave doubleWave gear6 gear9 mathDivide mathEqual mathNotEqual";

const SLIDE: &str = "ppt/slides/slide1.xml";

type Guides = BTreeMap<String, i64>;

fn context() -> EditCtx {
    EditCtx::local("test")
}

fn open(bytes: &[u8]) -> DeckSession {
    DeckSession::open(bytes, 7).unwrap()
}

fn slide_id(session: &DeckSession) -> String {
    session.snapshot().unwrap().slides[0].id.clone()
}

/// Adds a shape named after its preset.
fn add(session: &DeckSession, geometry: &str) -> String {
    let draft = PresetShapeDraft {
        name: geometry.to_owned(),
        geometry: geometry.to_owned(),
        rect: ShapeRect {
            x: 100_000,
            y: 100_000,
            width: 1_000_000,
            height: 900_000,
        },
        fill: None,
        text: None,
        style: None,
        text_anchor: None,
    };
    let receipt = session.add_shape(&context(), &slide_id(session), &draft);
    receipt.unwrap().shape_id
}

/// Sets one adjustment and returns the guide value it got.
fn adjust(session: &DeckSession, shape_id: &str, name: &str, value: f64) -> i64 {
    let values = BTreeMap::from([(name.to_owned(), value)]);
    let receipt = session
        .set_shape_adjust(&context(), &slide_id(session), shape_id, &values)
        .unwrap();
    (receipt.after[name] * 100_000.0).round() as i64
}

fn slide_xml(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let slide = parts.into_iter().find(|(path, _)| path == SLIDE).unwrap();
    String::from_utf8(slide.1).unwrap()
}

/// The guides each preset shape of the first slide is saved with.
fn saved(bytes: &[u8]) -> BTreeMap<String, Guides> {
    let xml = slide_xml(bytes);
    let quoted = |text: &str, key: &str| {
        let (_, value) = text.split_once(&format!("{key}=\"")).unwrap();
        value.split_once('"').unwrap().0.to_owned()
    };
    xml.split("<a:prstGeom ")
        .skip(1)
        .map(|geometry| {
            let list = geometry.split_once("</a:prstGeom>").unwrap().0;
            let names: Vec<_> = list
                .split("<a:gd ")
                .skip(1)
                .map(|guide| {
                    let formula = quoted(guide, "fmla");
                    let value = formula.strip_prefix("val ").unwrap().parse().unwrap();
                    (quoted(guide, "name"), value)
                })
                .collect();
            assert!(names.is_sorted(), "{names:?}");
            (quoted(geometry, "prst"), names.into_iter().collect())
        })
        .collect()
}

fn defaults(geometry: &str) -> Guides {
    preset_geometry_adjustment_list(geometry)
        .into_iter()
        .map(|(name, value)| (name, (value * 100_000.0).round() as i64))
        .collect()
}

#[test]
fn new_stars_and_polygons_save_the_values_of_the_standard() {
    let session = open(DECK);
    let expected: [(&str, &[(&str, i64)]); 8] = [
        (
            "star5",
            &[("adj", 19_098), ("hf", 105_146), ("vf", 110_557)],
        ),
        ("star6", &[("adj", 28_868), ("hf", 115_470)]),
        (
            "star7",
            &[("adj", 34_601), ("hf", 102_572), ("vf", 105_210)],
        ),
        ("star10", &[("adj", 42_533), ("hf", 105_146)]),
        ("hexagon", &[("adj", 25_000), ("vf", 115_470)]),
        ("star8", &[("adj", 37_500)]),
        ("pentagon", &[]),
        ("rect", &[]),
    ];
    for (geometry, _) in expected {
        add(&session, geometry);
    }
    let saved = saved(&session.save().unwrap());
    for (geometry, guides) in expected {
        let guides = guides
            .iter()
            .map(|(name, value)| ((*name).to_owned(), *value));
        assert_eq!(saved[geometry], guides.collect(), "{geometry}");
    }
}

#[test]
fn a_changed_adjustment_is_saved_with_the_others() {
    let session = open(DECK);
    let mut expected = BTreeMap::new();
    for geometry in PRESETS.split_whitespace() {
        let shape_id = add(&session, geometry);
        let mut guides = defaults(geometry);
        assert!(guides.len() > 1 || geometry == "decagon", "{geometry}");
        let Some(name) = guides.keys().rfind(|name| name.starts_with("adj")).cloned() else {
            continue;
        };
        let value = adjust(&session, &shape_id, &name, 0.2);
        guides.insert(name, value);
        expected.insert(geometry.to_owned(), guides);
    }
    let bytes = session.save().unwrap();
    let saved_guides = saved(&bytes);
    for (geometry, guides) in &expected {
        assert_eq!(&saved_guides[geometry], guides, "{geometry}");
    }
    let reopened = open(&bytes);
    assert_eq!(reopened.save().unwrap(), bytes);
}

#[test]
fn adjusting_a_star_of_the_source_adds_what_its_empty_list_lacks() {
    let session = open(DECK);
    add(&session, "star5");
    let listed = r#"<a:gd fmla="val 19098" name="adj"/><a:gd fmla="val 105146" name="hf"/><a:gd fmla="val 110557" name="vf"/>"#;
    let mut parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let slide = parts.iter_mut().find(|(path, _)| path == SLIDE).unwrap();
    let xml = String::from_utf8(slide.1.clone()).unwrap();
    assert!(xml.contains(listed), "{xml}");
    slide.1 = xml.replace(listed, "").into_bytes();
    let source = ooxml_opc::rezip_parts(&parts).unwrap();

    let session = open(&source);
    let snapshot = session.snapshot().unwrap();
    let shapes = &snapshot.slides[0].shapes;
    let star = shapes.iter().find(|shape| shape.name == "star5").unwrap();
    adjust(&session, &star.id, "adj", 0.3);
    let changed = session.save().unwrap();
    let expected = [("adj", 30_000), ("hf", 105_146), ("vf", 110_557)];
    assert_eq!(
        saved(&changed)["star5"],
        expected
            .map(|(name, value)| (name.to_owned(), value))
            .into()
    );
    assert!(session.undo());
    assert!(saved(&session.save().unwrap())["star5"].is_empty());
    assert!(session.redo());
    assert_eq!(saved(&session.save().unwrap()), saved(&changed));
}
