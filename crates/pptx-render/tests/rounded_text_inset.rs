#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use std::collections::BTreeMap;

use pptx_edit::{DeckSession, EditCtx};
use pptx_render::{Primitive, SlideRenderer};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const WIDTH: f32 = 400.0;
const HEIGHT: f32 = 200.0;

fn geometry(preset: &str, adj: Option<u32>) -> String {
    let guide = adj
        .map(|value| format!(r#"<a:gd name="adj" fmla="val {value}"/>"#))
        .unwrap_or_default();
    format!(r#"<a:prstGeom prst="{preset}"><a:avLst>{guide}</a:avLst></a:prstGeom>"#)
}

fn shape(geometry: &str, vert: &str, xfrm: &str, anchor: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm {xfrm}><a:off x="0" y="0"/><a:ext cx="3810000" cy="1905000"/></a:xfrm>
{geometry}</p:spPr>
<p:txBody><a:bodyPr vert="{vert}" anchor="{anchor}" lIns="0" tIns="0" rIns="0" bIns="0"/>
<a:lstStyle/>
<a:p><a:pPr algn="l"/><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Left</a:t></a:r></a:p>
<a:p><a:pPr algn="r"/><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Right</a:t></a:r></a:p>
</p:txBody></p:sp>"#
    )
}

fn open_xml(shape: &str, parent: &str) -> DeckSession {
    let bytes = support::deck(&[(shape, false)], "", "", parent, None);
    DeckSession::open(&bytes, 1).unwrap()
}

fn open(preset: &str, adj: Option<u32>, vert: &str) -> DeckSession {
    open_xml(&shape(&geometry(preset, adj), vert, "", "t"), "")
}

fn text_bounds(session: &DeckSession) -> [f32; 4] {
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    let list = renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap()
        .display_list;
    let lines = list
        .primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::TextBox {
                object_id: 2,
                lines,
                ..
            } => Some(lines.as_slice()),
            _ => None,
        })
        .unwrap();
    let [left, right] = lines else {
        panic!("expected one left-aligned line and one right-aligned line");
    };
    let width = right.x + right.width - left.x;
    [left.x, left.y, width, right.y + right.height]
}

#[track_caller]
fn assert_close(actual: f32, expected: f32, side: &str) {
    assert!(
        (actual - expected).abs() < 0.001,
        "{side}: {actual} vs {expected}"
    );
}

#[track_caller]
fn assert_rounded_bounds([x, y, width, _]: [f32; 4], fraction: f32) {
    let inset = WIDTH.min(HEIGHT) * fraction * 0.29289;
    assert_close(x, inset, "left");
    assert_close(y, inset, "top");
    assert_close(width, WIDTH - 2.0 * inset, "wrap width");
}

#[test]
fn stating_the_default_corner_size_leaves_text_in_the_same_place() {
    let default = text_bounds(&open("roundRect", None, "horz"));
    let stated = text_bounds(&open("roundRect", Some(16667), "horz"));
    assert_eq!(stated, default);
    assert_rounded_bounds(default, 0.16667);
}

#[test]
fn text_follows_the_corner_size_up_to_half_the_shorter_side() {
    for (adj, fraction) in [(0, 0.0), (25000, 0.25), (50000, 0.5), (90000, 0.5)] {
        let session = open("roundRect", Some(adj), "horz");
        assert_rounded_bounds(text_bounds(&session), fraction);
    }
}

#[test]
fn a_single_rounded_corner_only_moves_the_right_edge_of_the_text() {
    let [x, y, width, _] = text_bounds(&open("round1Rect", Some(25000), "horz"));
    let inset = WIDTH.min(HEIGHT) * 0.25 * 0.29289;
    assert_close(x, 0.0, "left");
    assert_close(y, 0.0, "top");
    assert_close(x + width, WIDTH - inset, "right-aligned line end");

    let low = shape(&geometry("round1Rect", Some(25000)), "horz", "", "b");
    assert_close(text_bounds(&open_xml(&low, ""))[3], HEIGHT, "bottom");
}

#[test]
fn vertical_text_keeps_clear_of_the_single_rounded_corner() {
    let [x, y, width, _] = text_bounds(&open("round1Rect", Some(25000), "vert"));
    let inset = WIDTH.min(HEIGHT) * 0.25 * 0.29289;
    let offset = (WIDTH - HEIGHT) / 2.0;
    assert_close(x, offset, "layout left");
    assert_close(y, -offset + inset, "shape right becomes layout top");
    assert_close(width, HEIGHT, "wrap width");
}

#[test]
fn flipping_a_box_or_its_group_keeps_text_clear_of_the_rounded_corner() {
    let single = |attrs, adj| shape(&geometry("round1Rect", adj), "horz", attrs, "t");
    let grouped = support::group(&single("", Some(25000))).replace(
        "<p:grpSpPr/>",
        r#"<p:grpSpPr><a:xfrm flipH="1">
<a:off x="0" y="0"/><a:ext cx="3810000" cy="1905000"/>
<a:chOff x="0" y="0"/><a:chExt cx="3810000" cy="1905000"/>
</a:xfrm></p:grpSpPr>"#,
    );
    let inset = HEIGHT * 0.25 * 0.29289;
    let default = HEIGHT * 0.16667 * 0.29289;
    for (xml, left, right) in [
        (single(r#"flipH="1""#, Some(25000)), inset, 0.0),
        (single(r#"flipV="1""#, Some(25000)), inset, 0.0),
        (single(r#"flipH="1" flipV="1""#, Some(25000)), 0.0, inset),
        (grouped, inset, 0.0),
        (single(r#"flipH="1""#, None), default, 0.0),
    ] {
        let [x, y, width, _] = text_bounds(&open_xml(&xml, ""));
        assert_close(x, left, "layout left");
        assert_close(y, 0.0, "layout top");
        assert_close(x + width, WIDTH - right, "layout right");
    }
}

#[test]
fn flipped_vertical_text_ends_at_the_rounded_corner() {
    let offset = (WIDTH - HEIGHT) / 2.0;
    let corner = geometry("round1Rect", Some(25000));
    for (anchor, line, edge) in [
        ("t", 1, -offset),
        ("b", 3, WIDTH - offset - HEIGHT * 0.25 * 0.29289),
    ] {
        let xml = shape(&corner, "vert", r#"flipH="1""#, anchor);
        assert_close(text_bounds(&open_xml(&xml, ""))[line], edge, anchor);
    }
}

#[test]
fn bottom_aligned_text_stops_at_the_rounded_edge() {
    let offset = (WIDTH - HEIGHT) / 2.0;
    for (preset, vert, edge) in [
        ("roundRect", "horz", HEIGHT),
        ("round1Rect", "vert270", WIDTH - offset),
    ] {
        let xml = shape(&geometry(preset, Some(25000)), vert, "", "b");
        let [_, _, _, bottom] = text_bounds(&open_xml(&xml, ""));
        assert_close(bottom, edge - HEIGHT * 0.25 * 0.29289, "layout bottom");
    }
}

#[test]
fn a_placeholder_uses_the_corner_size_it_inherits() {
    let parent = support::placeholder(3, "body", "<a:p/>", false).replace(
        "<p:spPr/>",
        &format!("<p:spPr>{}</p:spPr>", geometry("roundRect", Some(25000))),
    );
    let slide =
        shape("", "horz", "", "t").replace("<p:nvPr/>", r#"<p:nvPr><p:ph type="body"/></p:nvPr>"#);
    assert_rounded_bounds(text_bounds(&open_xml(&slide, &parent)), 0.25);
}

#[test]
fn changing_the_corner_size_places_text_where_it_will_be_after_reopening() {
    let session = open("roundRect", None, "horz");
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    session
        .set_shape_adjust(
            &EditCtx::local("corner"),
            &slide.id,
            &slide.shapes[0].id,
            &BTreeMap::from([("adj".to_owned(), 0.4)]),
        )
        .unwrap();
    let live = text_bounds(&session);
    let reopened = DeckSession::open(&session.save().unwrap(), 2).unwrap();
    assert_eq!(live, text_bounds(&reopened));
    assert_rounded_bounds(live, 0.4);
}

#[test]
fn rectangles_use_the_full_frame_and_ellipses_use_the_inscribed_rectangle() {
    let [x, y, width, _] = text_bounds(&open("rect", None, "horz"));
    assert_close(x, 0.0, "left");
    assert_close(y, 0.0, "top");
    assert_close(width, WIDTH, "wrap width");

    let [x, y, width, _] = text_bounds(&open("ellipse", None, "horz"));
    let curve = 1.0 - std::f32::consts::FRAC_1_SQRT_2;
    assert_close(x, WIDTH * curve / 2.0, "left");
    assert_close(y, HEIGHT * curve / 2.0, "top");
    assert_close(width, WIDTH - WIDTH * curve, "wrap width");

    let [x, y, width, _] = text_bounds(&open("ellipse", None, "vert"));
    let offset = (WIDTH - HEIGHT) / 2.0;
    assert_close(x, offset + HEIGHT * curve / 2.0, "layout left");
    assert_close(y, -offset + WIDTH * curve / 2.0, "layout top");
    assert_close(width, HEIGHT - HEIGHT * curve, "wrap width");
}
