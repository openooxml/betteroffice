//! PowerPoint refuses a deck in which a shape lists only some of its preset's adjustments.

use std::collections::BTreeMap;

use pptx_edit::{DeckSession, EditCtx, PresetShapeDraft, ShapeRect};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

/// The adjustments ECMA-376 defines for presets that have more than one.
const PRESETS: &[(&str, &str)] = &[
    ("adj vf", "hexagon"),
    ("adj hf vf", "star5 star7"),
    ("adj hf", "star6 star10"),
    (
        "adj1 adj2",
        "round2SameRect round2DiagRect snipRoundRect snip2SameRect snip2DiagRect pie chord arc rightArrow leftArrow upArrow downArrow stripedRightArrow notchedRightArrow leftRightArrow upDownArrow swooshArrow halfFrame corner leftBrace rightBrace bentConnector4 curvedConnector4 wedgeRectCallout wedgeEllipseCallout cloudCallout ribbon ribbon2 wave doubleWave gear6 gear9 mathEqual",
    ),
    (
        "adj1 adj2 adj3",
        "blockArc bentUpArrow leftUpArrow leftRightUpArrow quadArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow bentConnector5 curvedConnector5 wedgeRoundRectCallout ellipseRibbon ellipseRibbon2 leftRightRibbon mathDivide mathNotEqual",
    ),
    (
        "adj1 adj2 adj3 adj4",
        "leftArrowCallout rightArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout bentArrow callout1 accentCallout1",
    ),
    (
        "adj1 adj2 adj3 adj4 adj5",
        "uturnArrow circularArrow leftCircularArrow leftRightCircularArrow",
    ),
    ("adj1 adj2 adj3 adj4 adj5 adj6", "callout2 borderCallout2"),
    (
        "adj1 adj2 adj3 adj4 adj5 adj6 adj7 adj8",
        "callout3 accentBorderCallout3",
    ),
];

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
    for change_last in [false, true] {
        let session = open(DECK);
        let mut expected = Vec::new();
        for (names, presets) in PRESETS {
            for geometry in presets.split(' ') {
                let names: Vec<_> = names.split(' ').collect();
                let mut own = names.iter().filter(|name| name.starts_with("adj"));
                let changed = if change_last {
                    own.next_back()
                } else {
                    own.next()
                };
                let changed = *changed.unwrap();
                let shape_id = add(&session, geometry);
                let value = adjust(&session, &shape_id, changed, 0.2);
                expected.push((geometry, names, changed, value));
            }
        }
        let bytes = session.save().unwrap();
        let saved = saved(&bytes);
        for (geometry, names, changed, value) in expected {
            let guides = &saved[geometry];
            assert!(guides.keys().eq(&names), "{geometry} {guides:?}");
            assert_eq!(guides[changed], value, "{geometry}");
        }
        for geometry in [
            "leftRightArrow",
            "upDownArrow",
            "bentConnector4",
            "curvedConnector4",
        ] {
            let other = if change_last { "adj1" } else { "adj2" };
            assert_eq!(saved[geometry][other], 50_000, "{geometry}");
        }
        assert_eq!(open(&bytes).save().unwrap(), bytes);
    }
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

#[test]
fn a_reopened_star_or_hexagon_can_be_adjusted_with_all_its_values() {
    let session = open(DECK);
    for geometry in ["star5", "hexagon"] {
        add(&session, geometry);
    }
    let bytes = session.save().unwrap();
    let mut expected = saved(&bytes);
    let session = open(&bytes);
    for geometry in ["star5", "hexagon"] {
        let snapshot = session.snapshot().unwrap();
        let shapes = &snapshot.slides[0].shapes;
        let shape = shapes.iter().find(|shape| shape.name == geometry).unwrap();
        let mut values = shape.adjust_values.clone();
        assert!(values.contains_key("vf"), "{geometry}");
        values.insert("adj".to_owned(), 0.3);
        let receipt = session
            .set_shape_adjust(&context(), &slide_id(&session), &shape.id, &values)
            .unwrap();
        assert_eq!(receipt.after, values, "{geometry}");
        expected
            .get_mut(geometry)
            .unwrap()
            .insert("adj".to_owned(), 30_000);
    }
    assert_eq!(saved(&session.save().unwrap()), expected);
}
