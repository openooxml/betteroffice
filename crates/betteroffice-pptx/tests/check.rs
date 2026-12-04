#![cfg(feature = "raster")]

use betteroffice_pptx::{
    CheckError, CheckScope, EditCtx, Error, PptxAnchor, Presentation, ProblemKind, ShapeDraft,
    ShapeRect, TextStyle,
};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn deck() -> Presentation {
    deck_of(FIXTURE)
}

fn patched(edit: impl Fn(&str, Vec<u8>) -> Option<Vec<u8>>) -> Presentation {
    let parts = ooxml_opc::unzip_parts(FIXTURE)
        .unwrap()
        .into_iter()
        .filter_map(|(name, bytes)| edit(&name, bytes).map(|bytes| (name, bytes)))
        .collect::<Vec<_>>();
    deck_of(&ooxml_opc::rezip_parts(&parts).unwrap())
}

fn text_edit(
    part: &'static str,
    edit: impl Fn(String) -> String,
) -> impl Fn(&str, Vec<u8>) -> Option<Vec<u8>> {
    move |name, bytes| {
        Some(if name == part {
            edit(String::from_utf8(bytes).unwrap()).into_bytes()
        } else {
            bytes
        })
    }
}

fn shape_named(presentation: &Presentation, slide: usize, name: &str) -> (String, String) {
    let snapshot = presentation.snapshot().unwrap();
    let slide = &snapshot.slides[slide];
    let shape = slide
        .shapes
        .iter()
        .find(|shape| shape.name == name)
        .unwrap();
    (slide.id.clone(), shape.id.clone())
}

fn on(problems: &[betteroffice_pptx::Problem], kind: ProblemKind, shape: &str) -> bool {
    problems.iter().any(|problem| {
        problem.kind == kind
            && matches!(&problem.anchor, PptxAnchor::Shape { shape_id, .. } if shape_id == shape)
    })
}

fn deck_of(bytes: &[u8]) -> Presentation {
    let mut presentation = Presentation::open(bytes).unwrap();
    for family in ["Arial", "Calibri", "Inter"] {
        for bold in [false, true] {
            presentation
                .register_font(family, bold, false, FONT)
                .unwrap();
        }
    }
    presentation
}

fn small_box(presentation: &Presentation, slide: usize, name: &str) -> String {
    let slide_id = presentation.slide_ids().unwrap()[slide].clone();
    presentation
        .add_text_box(
            &EditCtx::local("check"),
            &slide_id,
            &ShapeDraft {
                name: name.to_owned(),
                rect: ShapeRect {
                    x: 914_400,
                    y: 914_400,
                    width: 1_371_600,
                    height: 228_600,
                },
                text: "This sentence is far too long for a box of this small size, so it wraps"
                    .to_owned(),
                style: TextStyle {
                    font_size_pt: Some(24.0),
                    ..TextStyle::default()
                },
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap()
        .shape_id
}

fn overflows(problems: &[betteroffice_pptx::Problem]) -> Vec<&betteroffice_pptx::Problem> {
    problems
        .iter()
        .filter(|problem| problem.kind == ProblemKind::TextOverflow)
        .collect()
}

#[test]
fn a_text_box_too_small_for_its_text_reports_overflow_with_the_needed_height() {
    let presentation = deck();
    let before = presentation.check(CheckScope::All).unwrap();
    let shape_id = small_box(&presentation, 0, "Cramped");
    let slide_id = presentation.slide_ids().unwrap()[0].clone();
    let after = presentation.check(CheckScope::All).unwrap();
    let found = overflows(&after);
    assert_eq!(found.len(), overflows(&before).len() + 1);
    let problem = found
        .iter()
        .find(|problem| {
            problem.anchor
                == PptxAnchor::Shape {
                    slide_id: slide_id.clone(),
                    shape_id: shape_id.clone(),
                }
        })
        .expect("overflow of the new box");
    assert_eq!(problem.page, Some(1));
    assert!(problem.detail.contains("text needs"), "{}", problem.detail);
    assert!(
        problem.detail.contains("box is 18 pt"),
        "{}",
        problem.detail
    );
}

#[test]
fn checking_does_not_change_the_document_or_its_version() {
    let presentation = deck();
    small_box(&presentation, 0, "Cramped");
    let version = presentation.version();
    let saved = presentation.snapshot().unwrap();
    presentation.check(CheckScope::All).unwrap();
    assert_eq!(presentation.version(), version);
    assert_eq!(presentation.snapshot().unwrap(), saved);
}

#[test]
fn a_shape_moved_off_the_slide_is_reported() {
    let presentation = deck();
    let snapshot = presentation.snapshot().unwrap();
    let slide_id = snapshot.slides[0].id.clone();
    let shape_id = snapshot.slides[0].shapes[0].id.clone();
    presentation
        .move_shape(
            &EditCtx::local("check"),
            &slide_id,
            &shape_id,
            20_000_000,
            0,
        )
        .unwrap();
    let problems = presentation
        .check(CheckScope::Anchors(vec![PptxAnchor::Slide {
            slide_id: slide_id.clone(),
        }]))
        .unwrap();
    assert!(problems.iter().any(|problem| {
        problem.kind == ProblemKind::ShapeOffSlide
            && problem.anchor
                == PptxAnchor::Shape {
                    slide_id: slide_id.clone(),
                    shape_id: shape_id.clone(),
                }
    }));
    assert!(
        problems
            .iter()
            .all(|problem| matches!(&problem.anchor, PptxAnchor::Shape { slide_id: id, .. } if *id == slide_id))
    );
}

#[test]
fn changed_since_skips_an_overflow_on_another_slide() {
    let presentation = deck();
    small_box(&presentation, 2, "Old");
    let baseline = presentation.version();
    let existing = presentation.check(CheckScope::All).unwrap();
    assert!(!overflows(&existing).is_empty());

    let shape_id = small_box(&presentation, 0, "New");
    let slides = presentation.slide_ids().unwrap();
    let found = presentation
        .check(CheckScope::ChangedSince(baseline))
        .unwrap();
    assert!(found.iter().all(|problem| problem.page == Some(1)));
    let new = overflows(&found);
    assert!(new.iter().any(|problem| {
        problem.anchor
            == PptxAnchor::Shape {
                slide_id: slides[0].clone(),
                shape_id: shape_id.clone(),
            }
            && !problem.preexisting
    }));
}

#[test]
fn an_unchecked_version_is_refused() {
    let presentation = deck();
    let error = presentation
        .check(CheckScope::ChangedSince("0000000000000000-9".into()))
        .unwrap_err();
    assert!(matches!(
        error,
        Error::Check(CheckError::UnknownVersion { .. })
    ));
}

fn broken_link_deck() -> Presentation {
    patched(|name, bytes| {
        match name {
        "ppt/slides/slide1.xml" => Some(
            String::from_utf8(bytes)
                .unwrap()
                .replacen(
                    "<a:rPr lang=\"en-US\" sz=\"4400\" b=\"1\"><a:solidFill><a:srgbClr val=\"101828\"/></a:solidFill>",
                    "<a:rPr lang=\"en-US\" sz=\"4400\" b=\"1\"><a:solidFill><a:srgbClr val=\"101828\"/></a:solidFill><a:hlinkClick r:id=\"rIdGone\" action=\"ppaction://hlinksldjump\"/>",
                    1,
                )
                .into_bytes(),
        ),
        "ppt/slides/_rels/slide1.xml.rels" => Some(
            String::from_utf8(bytes)
                .unwrap()
                .replace(
                    "</Relationships>",
                    "<Relationship Id=\"rIdGone\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slide99.xml\"/></Relationships>",
                )
                .into_bytes(),
        ),
        _ => Some(bytes),
    }
    })
}

#[test]
fn a_link_to_a_missing_slide_is_reported() {
    let presentation = broken_link_deck();
    let (_, title) = shape_named(&presentation, 0, "Title");
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        on(&problems, ProblemKind::BrokenLink, &title),
        "{problems:?}"
    );
}

#[test]
fn small_text_in_an_opened_deck_is_reported() {
    let presentation = patched(text_edit("ppt/slides/slide1.xml", |xml| {
        let at = xml.find("name=\"Title\"").unwrap();
        let (head, tail) = xml.split_at(at);
        format!(
            "{head}{}",
            tail.replacen(
                "anchor=\"t\"/>",
                "anchor=\"t\"><a:normAutofit fontScale=\"20000\"/></a:bodyPr>",
                1
            )
        )
    }));
    let (_, title) = shape_named(&presentation, 0, "Title");
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        on(
            &problems,
            ProblemKind::TextShrunkBelow { min_pt: 10.0 },
            &title
        ),
        "{problems:?}"
    );
}

#[test]
fn a_picture_whose_media_is_missing_is_reported() {
    let presentation =
        patched(|name, bytes| (name != "ppt/media/betteroffice-mark.png").then_some(bytes));
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        problems
            .iter()
            .any(|problem| problem.kind == ProblemKind::PictureNotDrawn),
        "{problems:?}"
    );
}

#[test]
fn a_range_anchor_selects_the_problems_of_its_shape() {
    let presentation = deck();
    let shape_id = small_box(&presentation, 0, "Cramped");
    let snapshot = presentation.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let story = slide
        .shapes
        .iter()
        .find(|shape| shape.id == shape_id)
        .unwrap()
        .text_stories[0]
        .id
        .clone();
    let range = PptxAnchor::Range(betteroffice_pptx::TextRange {
        slide_id: slide.id.clone(),
        shape_id: shape_id.clone(),
        story_id: story,
        start: 0,
        end: 3,
    });
    let problems = presentation
        .check(CheckScope::Anchors(vec![range]))
        .unwrap();
    assert!(
        on(&problems, ProblemKind::TextOverflow, &shape_id),
        "{problems:?}"
    );
}

#[test]
fn a_rotated_shape_is_tested_by_its_painted_frame() {
    let presentation = patched(text_edit("ppt/slides/slide1.xml", |xml| {
        xml.replacen(
            "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"228600\" cy=\"6858000\"/>",
            "<a:xfrm rot=\"5400000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"228600\" cy=\"6858000\"/>",
            1,
        )
    }));
    let (_, rail) = shape_named(&presentation, 0, "Cobalt rail");
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        on(&problems, ProblemKind::ShapeOffSlide, &rail),
        "{problems:?}"
    );
}

#[test]
fn a_picture_over_the_title_is_reported() {
    let presentation = patched(text_edit("ppt/slides/slide1.xml", |xml| {
        let at = xml.find("name=\"Title\"").unwrap();
        let (head, tail) = xml.split_at(at);
        format!(
            "{head}{}",
            tail.replacen("<p:nvPr/>", "<p:nvPr><p:ph type=\"title\"/></p:nvPr>", 1)
        )
    }));
    let snapshot = presentation.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let picture = slide
        .shapes
        .iter()
        .find(|shape| shape.media_part_path.is_some())
        .unwrap()
        .id
        .clone();
    let title = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "Title")
        .unwrap();
    presentation
        .move_shape(
            &EditCtx::local("check"),
            &slide.id,
            &picture,
            title.x,
            title.y,
        )
        .unwrap();
    presentation
        .resize_shape(
            &EditCtx::local("check"),
            &slide.id,
            &picture,
            1_000_000,
            1_000_000,
        )
        .unwrap();
    presentation
        .bring_shape_to_front(&EditCtx::local("check"), &slide.id, &picture)
        .unwrap();
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        on(&problems, ProblemKind::OverlapsTitle, &picture),
        "{problems:?}"
    );
}

#[test]
fn a_removed_shape_no_longer_reports_its_broken_link() {
    let presentation = broken_link_deck();
    let (slide, title) = shape_named(&presentation, 0, "Title");
    assert!(
        presentation
            .check(CheckScope::All)
            .unwrap()
            .iter()
            .any(|problem| problem.kind == ProblemKind::BrokenLink)
    );
    presentation
        .remove_shape(&EditCtx::local("check"), &slide, &title)
        .unwrap();
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        !problems
            .iter()
            .any(|problem| problem.kind == ProblemKind::BrokenLink),
        "{problems:?}"
    );
}

fn title_story(presentation: &Presentation) -> String {
    let snapshot = presentation.snapshot().unwrap();
    snapshot.slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == "Title")
        .unwrap()
        .text_stories[0]
        .id
        .clone()
}

#[test]
fn deleting_the_linked_text_no_longer_reports_its_broken_link() {
    let presentation = broken_link_deck();
    let (_, title) = shape_named(&presentation, 0, "Title");
    presentation
        .delete_text(
            &EditCtx::local("check"),
            &title_story(&presentation),
            0,
            "Office files,".len() as u32,
        )
        .unwrap();
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        !on(&problems, ProblemKind::BrokenLink, &title),
        "{problems:?}"
    );
    let saved = deck_of(&presentation.save().unwrap());
    let (_, title) = shape_named(&saved, 0, "Title");
    let problems = saved.check(CheckScope::All).unwrap();
    assert!(
        !on(&problems, ProblemKind::BrokenLink, &title),
        "{problems:?}"
    );
}

#[test]
fn trimming_the_linked_text_still_reports_its_broken_link() {
    let presentation = broken_link_deck();
    let (_, title) = shape_named(&presentation, 0, "Title");
    let comma = "Office files".len() as u32;
    presentation
        .delete_text(
            &EditCtx::local("check"),
            &title_story(&presentation),
            comma,
            comma + 1,
        )
        .unwrap();
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        on(&problems, ProblemKind::BrokenLink, &title),
        "{problems:?}"
    );
    let saved = deck_of(&presentation.save().unwrap());
    let (_, title) = shape_named(&saved, 0, "Title");
    let problems = saved.check(CheckScope::All).unwrap();
    assert!(
        on(&problems, ProblemKind::BrokenLink, &title),
        "{problems:?}"
    );
}

#[test]
fn an_unpainted_shape_over_the_title_is_not_reported() {
    let presentation = patched(text_edit("ppt/slides/slide1.xml", |xml| {
        let at = xml.find("name=\"Title\"").unwrap();
        let (head, tail) = xml.split_at(at);
        format!(
            "{head}{}",
            tail.replacen("<p:nvPr/>", "<p:nvPr><p:ph type=\"title\"/></p:nvPr>", 1)
        )
    }));
    let snapshot = presentation.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let title = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "Title")
        .unwrap();
    let frame = presentation
        .add_shape(
            &EditCtx::local("check"),
            &slide.id,
            &betteroffice_pptx::PresetShapeDraft {
                name: "Empty frame".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: title.x,
                    y: title.y,
                    width: 1_000_000,
                    height: 1_000_000,
                },
                fill: None,
            },
        )
        .unwrap()
        .shape_id;
    let problems = presentation.check(CheckScope::All).unwrap();
    assert!(
        !on(&problems, ProblemKind::OverlapsTitle, &frame),
        "{problems:?}"
    );
}
