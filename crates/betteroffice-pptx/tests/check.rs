#![cfg(feature = "raster")]

use betteroffice_pptx::{
    CheckError, CheckScope, EditCtx, Error, PptxAnchor, Presentation, ProblemKind, ShapeDraft,
    ShapeRect, TextStyle,
};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn deck() -> Presentation {
    let mut presentation = Presentation::open(FIXTURE).unwrap();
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
