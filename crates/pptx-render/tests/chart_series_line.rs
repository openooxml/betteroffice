use pptx_edit::DeckSession;
use pptx_render::{Paint, Primitive, SlideRenderer};

const FIXTURE: &[u8] = include_bytes!("fixtures/chart-series-line.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn chart_primitives(
    session: &DeckSession,
    renderer: &mut SlideRenderer,
    index: usize,
) -> Vec<Primitive> {
    let snapshot = session.snapshot().unwrap();
    renderer
        .layout_slide(session.package(), &snapshot, index)
        .unwrap()
        .display_list
        .primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Chart { primitives, .. } => Some(primitives.clone()),
            _ => None,
        })
        .unwrap()
}

/// The width of every segment stroked in `color`.
fn segments(primitives: &[Primitive], color: &str) -> Vec<f32> {
    primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Shape {
                geometry,
                stroke: Some(stroke),
                ..
            } if geometry == "line" && stroke.color == color => Some(stroke.width),
            _ => None,
        })
        .collect()
}

/// The markers and legend key filled in `color`.
fn swatches(primitives: &[Primitive], color: &str) -> usize {
    primitives
        .iter()
        .filter(|primitive| {
            matches!(
                primitive,
                Primitive::Shape {
                    fill: Some(Paint::Solid { color: actual }),
                    ..
                } if actual == color
            )
        })
        .count()
}

fn assert_widths(actual: &[f32], count: usize, expected: f32) {
    assert_eq!(actual.len(), count, "{actual:?}");
    for width in actual {
        assert!((width - expected).abs() < 0.001, "{width} != {expected}");
    }
}

#[test]
fn a_series_is_stroked_at_the_width_its_own_sp_pr_declares() {
    let session = DeckSession::open(FIXTURE, 351).unwrap();
    let mut renderer = SlideRenderer::new();
    for bold in [false, true] {
        renderer.register_font("Arial", bold, false, FONT).unwrap();
    }
    assert_eq!(session.snapshot().unwrap().slides.len(), 3);
    let slides: Vec<_> = (0..3)
        .map(|index| chart_primitives(&session, &mut renderer, index))
        .collect();

    let line = &slides[0];
    assert_widths(&segments(line, "#D64550"), 3, 41275.0 / 9525.0);
    assert_widths(&segments(line, "#1B4F9C"), 3, 2.0);
    assert!(segments(line, "#2F8F5B").is_empty());
    // One marker per point and no legend key: the chart carries no `c:legend`.
    assert_eq!(swatches(line, "#2F8F5B"), 4);

    let scatter = &slides[1];
    assert_widths(&segments(scatter, "#7A3EA1"), 3, 3.0);
    assert!(segments(scatter, "#C77B12").is_empty());
    assert_eq!(swatches(scatter, "#C77B12"), 4);

    let radar = &slides[2];
    assert_widths(&segments(radar, "#0E7C86"), 4, 12700.0 / 9525.0);
    assert_widths(&segments(radar, "#B02E6F"), 4, 2.0);
    assert_widths(&segments(radar, "#666666"), 4, 0.5);
}

#[test]
fn slice_and_bubble_outlines_override_the_series_without_replacing_the_fill() {
    let deck = include_bytes!("fixtures/chart-outlines.pptx");
    let session = DeckSession::open(deck, 352).unwrap();
    let renderer = SlideRenderer::new();
    let slide = renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap();
    let paints: Vec<_> = slide
        .display_list
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Chart { primitives, .. } => Some(primitives),
            _ => None,
        })
        .flatten()
        .filter_map(|primitive| match primitive {
            Primitive::Shape {
                geometry,
                fill: Some(Paint::Solid { color }),
                stroke,
                ..
            } if geometry == "custom" => Some((
                color.as_str(),
                stroke
                    .as_ref()
                    .map(|line| (line.color.as_str(), line.width)),
            )),
            _ => None,
        })
        .collect();
    let white = Some(("#FFFFFF", 1.0));
    let pink = Some(("#C4296A", 4.0));
    assert_eq!(
        paints,
        [
            ("#6254E7", None),
            ("#1FA97A", Some(("#F5B74D", 3.0))),
            ("#E7A954", None),
            ("#6254E7", white),
            ("#1FA97A", white),
            ("#E7A954", white),
            ("#56BFC4", None),
            ("#56BFC4", pink),
            ("#56BFC4", pink),
        ]
    );
}
