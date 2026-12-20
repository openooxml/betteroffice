use std::collections::BTreeMap;

use pptx_edit::{DeckSession, EditCtx, PresetShapeDraft, ShapeRect};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

/// The insert menu's presets with the adjust values ECMA-376 gives each.
const MENU: &[(&str, &[&str])] = &[
    ("rect", &[]),
    ("roundRect", &["adj"]),
    ("ellipse", &[]),
    ("triangle", &["adj"]),
    ("rtTriangle", &[]),
    ("diamond", &[]),
    ("parallelogram", &["adj"]),
    ("trapezoid", &["adj"]),
    ("pentagon", &["hf", "vf"]),
    ("hexagon", &["adj", "vf"]),
    ("octagon", &["adj"]),
    ("star5", &["adj", "hf", "vf"]),
    ("rightArrow", &["adj1", "adj2"]),
    ("leftArrow", &["adj1", "adj2"]),
    ("upArrow", &["adj1", "adj2"]),
    ("downArrow", &["adj1", "adj2"]),
    ("chevron", &["adj"]),
];

fn context() -> EditCtx {
    EditCtx::local("test")
}

fn add(session: &DeckSession, slide_id: &str, geometry: &str) -> String {
    session
        .add_shape(
            &context(),
            slide_id,
            &PresetShapeDraft {
                name: format!("Inserted {geometry}"),
                geometry: geometry.to_owned(),
                rect: ShapeRect {
                    x: 100_000,
                    y: 100_000,
                    width: 1_000_000,
                    height: 900_000,
                },
                fill: None,
            },
        )
        .unwrap()
        .shape_id
}

/// The `gd` names of the saved `avLst` of the shape named `name`.
fn saved_guides(bytes: &[u8], name: &str) -> Vec<String> {
    let marker = format!(r#"name="{name}""#);
    let shape = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .filter(|(part, _)| part.starts_with("ppt/slides/slide"))
        .flat_map(|(_, xml)| {
            String::from_utf8(xml)
                .unwrap()
                .split("<p:sp>")
                .map(str::to_owned)
                .collect::<Vec<_>>()
        })
        .find(|shape| shape.contains(&marker))
        .unwrap_or_else(|| panic!("{name} is saved"));
    let geometry = &shape[shape.find("<a:prstGeom").unwrap()..];
    let geometry = &geometry[..geometry.find("</a:prstGeom>").unwrap_or(geometry.len())];
    geometry
        .split("<a:gd ")
        .skip(1)
        .map(|guide| {
            let name = &guide[guide.find(r#"name=""#).unwrap() + 6..];
            name[..name.find('"').unwrap()].to_owned()
        })
        .collect()
}

fn assert_empty_or_complete(guides: &[String], expected: &[&str], geometry: &str) {
    assert!(
        guides.is_empty() || guides == expected,
        "{geometry} saved {guides:?}, expected none or {expected:?}"
    );
}

#[test]
fn inserted_menu_presets_save_an_empty_or_complete_adjust_list() {
    let session = DeckSession::open(FIXTURE, 7).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    for (geometry, _) in MENU {
        add(&session, &slide_id, geometry);
    }
    let saved = session.save().unwrap();
    for (geometry, expected) in MENU {
        let guides = saved_guides(&saved, &format!("Inserted {geometry}"));
        assert_empty_or_complete(&guides, expected, geometry);
    }
    assert!(saved_guides(&saved, "Inserted star5").is_empty());
}

#[test]
fn an_adjusted_star_saves_every_star_guide() {
    let session = DeckSession::open(FIXTURE, 7).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let star = add(&session, &slide_id, "star5");
    let hexagon = add(&session, &slide_id, "hexagon");
    let adjust = BTreeMap::from([("adj".to_owned(), 0.3)]);
    for shape in [&star, &hexagon] {
        session
            .set_shape_adjust(&context(), &slide_id, shape, &adjust)
            .unwrap();
    }
    let saved = session.save().unwrap();
    assert_eq!(saved_guides(&saved, "Inserted star5"), ["adj", "hf", "vf"]);
    assert_eq!(saved_guides(&saved, "Inserted hexagon"), ["adj", "vf"]);
}

#[test]
fn adjusting_a_saved_star_completes_its_adjust_list() {
    let session = DeckSession::open(FIXTURE, 7).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    add(&session, &slide_id, "star5");
    let reopened = DeckSession::open(&session.save().unwrap(), 8).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let star = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "Inserted star5")
        .unwrap();
    reopened
        .set_shape_adjust(
            &context(),
            &slide.id,
            &star.id,
            &BTreeMap::from([("adj".to_owned(), 0.25)]),
        )
        .unwrap();
    let saved = reopened.save().unwrap();
    assert_eq!(saved_guides(&saved, "Inserted star5"), ["adj", "hf", "vf"]);
}
