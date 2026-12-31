use pptx_edit::{DeckSession, EditCtx};
use pptx_render::{HitTestResult, Primitive, RenderedSlide, SlideRenderer, Transform};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const NAMESPACES: &str = r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;
const TREE_HEADER: &str =
    r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;

const GROUP_FRAME: [i64; 4] = [952_500, 952_500, 3_810_000, 1_905_000];
const GROUP_CHILD_FRAME: [i64; 4] = [1_905_000, 952_500, 1_905_000, 3_810_000];
const CHILD_FRAME: [i64; 4] = [2_095_500, 1_333_500, 381_000, 762_000];

fn fixture_with_parts(slide_xml: &str, layout_xml: &str) -> Vec<u8> {
    let parts: Vec<_> = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
</Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#,
        ),
        (
            "ppt/presentation.xml",
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#,
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
        ),
        ("ppt/slides/slide1.xml", slide_xml),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>"#,
        ),
        ("ppt/slideLayouts/slideLayout1.xml", layout_xml),
    ]
    .into_iter()
    .map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()))
    .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn group(
    id: u32,
    attributes: &str,
    [x, y, w, h]: [i64; 4],
    [child_x, child_y, child_w, child_h]: [i64; 4],
    children: &str,
) -> String {
    format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm {attributes}>
<a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/>
<a:chOff x="{child_x}" y="{child_y}"/><a:chExt cx="{child_w}" cy="{child_h}"/>
</a:xfrm></p:grpSpPr>
{children}</p:grpSp>"#
    )
}

fn child(attributes: &str, [x, y, w, h]: [i64; 4], text_body: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="4" name="Child"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm {attributes}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>
{text_body}</p:sp>"#
    )
}

fn render_on_slide_and_layout(group: &str) -> [RenderedSlide; 2] {
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    [(group, ""), ("", group)].map(|(slide, layout)| {
        let slide = format!(
            "<p:sld {NAMESPACES}><p:cSld><p:spTree>{TREE_HEADER}{slide}</p:spTree></p:cSld></p:sld>"
        );
        let layout = format!(
            r#"<p:sldLayout {NAMESPACES} type="blank"><p:cSld><p:spTree>{TREE_HEADER}{layout}</p:spTree></p:cSld></p:sldLayout>"#
        );
        let bytes = fixture_with_parts(&slide, &layout);
        let session = DeckSession::open(&bytes, 9_201).unwrap();
        renderer
            .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
            .unwrap()
    })
}

fn child_primitive(rendered: &RenderedSlide) -> &Primitive {
    rendered
        .display_list
        .primitives
        .iter()
        .find(|primitive| matches!(primitive, Primitive::Shape { object_id: 4, .. }))
        .expect("the child shape is drawn")
}

fn assert_close(actual: f32, expected: f32) {
    assert!((actual - expected).abs() < 0.001, "{actual} != {expected}");
}

fn assert_child(rendered: &RenderedSlide, center: [f32; 2], size: [f32; 2], expected: Transform) {
    let Primitive::Shape {
        x,
        y,
        w,
        h,
        transform,
        ..
    } = child_primitive(rendered)
    else {
        unreachable!()
    };
    assert_close(x + w / 2.0, center[0]);
    assert_close(y + h / 2.0, center[1]);
    assert_close(*w, size[0]);
    assert_close(*h, size[1]);
    assert_close(transform.rotation_deg, expected.rotation_deg);
    assert_eq!(transform.flip_h, expected.flip_h);
    assert_eq!(transform.flip_v, expected.flip_v);
}

#[test]
fn a_centered_child_and_its_text_turn_about_the_group_center() {
    let frame = [8_000_000, 2_500_000, 3_000_000, 1_000_000];
    let group = group(
        2,
        r#"rot="16200000""#,
        frame,
        frame,
        &child(
            "",
            [9_000_000, 2_750_000, 1_000_000, 500_000],
            r#"<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Label</a:t></a:r></a:p></p:txBody>"#,
        ),
    );
    let center = [9_500_000.0 / 9525.0, 3_000_000.0 / 9525.0];
    let size = [1_000_000.0 / 9525.0, 500_000.0 / 9525.0];
    let expected = Transform {
        rotation_deg: 270.0,
        ..Transform::default()
    };
    for rendered in render_on_slide_and_layout(&group) {
        assert_child(&rendered, center, size, expected);
        let text = rendered
            .display_list
            .primitives
            .iter()
            .find(|primitive| matches!(primitive, Primitive::TextBox { object_id: 4, .. }))
            .expect("the child text is drawn");
        let Primitive::TextBox {
            x,
            y,
            w,
            h,
            paragraphs,
            lines,
            transform,
            ..
        } = text
        else {
            unreachable!()
        };
        assert_close(x + w / 2.0, center[0]);
        assert_close(y + h / 2.0, center[1]);
        assert_close(transform.rotation_deg, expected.rotation_deg);
        assert!(!transform.flip_h && !transform.flip_v);
        assert_eq!(paragraphs[0].runs[0].text, "Label");
        assert!(
            lines
                .iter()
                .flat_map(|line| &line.runs)
                .any(|run| !run.glyphs.is_empty())
        );
    }
}

#[test]
fn a_flipped_group_mirrors_an_off_center_child() {
    for (attributes, center, flip_h, flip_v) in [
        (r#"flipH="1""#, [420.0, 140.0], true, false),
        (r#"flipV="1""#, [180.0, 260.0], false, true),
        (r#"flipH="1" flipV="1""#, [420.0, 260.0], true, true),
    ] {
        let group = group(
            2,
            attributes,
            GROUP_FRAME,
            GROUP_CHILD_FRAME,
            &child("", CHILD_FRAME, ""),
        );
        for rendered in render_on_slide_and_layout(&group) {
            assert_child(
                &rendered,
                center,
                [80.0, 40.0],
                Transform {
                    rotation_deg: 0.0,
                    flip_h,
                    flip_v,
                },
            );
        }
    }
}

#[test]
fn a_single_group_flip_reverses_the_childs_rotation() {
    let group = group(
        2,
        r#"flipH="1""#,
        GROUP_FRAME,
        GROUP_CHILD_FRAME,
        &child(r#"rot="1800000""#, CHILD_FRAME, ""),
    );
    for rendered in render_on_slide_and_layout(&group) {
        assert_child(
            &rendered,
            [420.0, 140.0],
            [80.0, 40.0],
            Transform {
                rotation_deg: 330.0,
                flip_h: true,
                flip_v: false,
            },
        );
    }
}

#[test]
fn nested_group_rotations_compose_about_their_own_centers() {
    let inner_frame = [2_095_500, 1_333_500, 762_000, 1_524_000];
    for (attributes, center, rotation_deg) in [
        (r#"rot="5400000""#, [380.0, 140.0], 180.0),
        (r#"rot="-5400000""#, [300.0, 100.0], 0.0),
    ] {
        let inner = group(
            3,
            attributes,
            inner_frame,
            inner_frame,
            &child("", CHILD_FRAME, ""),
        );
        let outer = group(
            2,
            r#"rot="5400000""#,
            GROUP_FRAME,
            GROUP_CHILD_FRAME,
            &inner,
        );
        for rendered in render_on_slide_and_layout(&outer) {
            assert_child(
                &rendered,
                center,
                [80.0, 40.0],
                Transform {
                    rotation_deg,
                    ..Transform::default()
                },
            );
        }
    }
}

#[test]
fn hit_testing_follows_the_turned_childs_footprint() {
    let group = group(
        2,
        r#"rot="5400000""#,
        GROUP_FRAME,
        GROUP_CHILD_FRAME,
        &child("", CHILD_FRAME, ""),
    );
    for rendered in render_on_slide_and_layout(&group) {
        let Primitive::Shape {
            shape_id: Some(shape_id),
            ..
        } = child_primitive(&rendered)
        else {
            panic!("the child has a shape ID")
        };
        assert_eq!(
            rendered.hit_test(360.0, 47.0),
            Some(HitTestResult::Shape {
                shape_id: shape_id.clone(),
            })
        );
        assert_eq!(rendered.hit_test(180.0, 140.0), None);
        assert_eq!(rendered.hit_test(395.0, 80.0), None);
    }
}

#[test]
fn an_untransformed_group_keeps_the_exact_offset_and_scale_mapping() {
    let group = group(
        2,
        "",
        GROUP_FRAME,
        GROUP_CHILD_FRAME,
        &child("", CHILD_FRAME, ""),
    );
    for rendered in render_on_slide_and_layout(&group) {
        let Primitive::Shape {
            x,
            y,
            w,
            h,
            transform,
            ..
        } = child_primitive(&rendered)
        else {
            unreachable!()
        };
        assert_eq!([*x, *y, *w, *h], [140.0, 120.0, 80.0, 40.0]);
        assert_eq!(*transform, Transform::default());
    }
}

fn draw(session: &DeckSession) -> Vec<(u32, [f32; 4], Transform)> {
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap()
        .display_list
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Shape {
                object_id,
                x,
                y,
                w,
                h,
                transform,
                ..
            } => Some((*object_id, [*x, *y, *w, *h], *transform)),
            _ => None,
        })
        .collect()
}

fn assert_drawn_alike(
    actual: &[(u32, [f32; 4], Transform)],
    expected: &[(u32, [f32; 4], Transform)],
) {
    assert_eq!(actual.len(), expected.len());
    for ((id, frame, transform), (expected_id, expected_frame, expected_transform)) in
        actual.iter().zip(expected)
    {
        assert_eq!(id, expected_id);
        for (value, expected) in frame.iter().zip(expected_frame) {
            assert_close(*value, *expected);
        }
        assert_close(
            transform.rotation_deg.rem_euclid(360.0),
            expected_transform.rotation_deg.rem_euclid(360.0),
        );
        assert_eq!(transform.flip_h, expected_transform.flip_h);
        assert_eq!(transform.flip_v, expected_transform.flip_v);
    }
}

#[test]
fn ungrouping_and_grouping_leave_every_shape_where_it_was_drawn() {
    let scaled = [1_905_000, 952_500, 1_905_000, 952_500];
    for attributes in [
        "",
        r#"rot="2700000""#,
        r#"rot="19800000" flipH="1""#,
        r#"rot="5400000" flipV="1""#,
        r#"rot="1234567" flipH="1" flipV="1""#,
    ] {
        let children = child(r#"rot="1800000" flipV="1""#, CHILD_FRAME, "")
            + &child("", [2_000_000, 1_000_000, 500_000, 200_000], "")
                .replace(r#"id="4""#, r#"id="5""#);
        let inner = group(3, r#"rot="600000""#, CHILD_FRAME, CHILD_FRAME, &children);
        let slide = format!(
            "<p:sld {NAMESPACES}><p:cSld><p:spTree>{TREE_HEADER}{}{}</p:spTree></p:cSld></p:sld>",
            group(2, attributes, GROUP_FRAME, scaled, &inner),
            child("", CHILD_FRAME, "").replace(r#"id="4""#, r#"id="6""#),
        );
        let layout = format!(
            r#"<p:sldLayout {NAMESPACES} type="blank"><p:cSld><p:spTree>{TREE_HEADER}</p:spTree></p:cSld></p:sldLayout>"#
        );
        let session = DeckSession::open(&fixture_with_parts(&slide, &layout), 9_202).unwrap();
        let context = EditCtx::local("test");
        let slide = session.slide_ids().unwrap()[0].clone();
        let before = draw(&session);
        assert_eq!(before.len(), 3);
        for _ in 0..2 {
            let first = session.snapshot().unwrap().slides[0].shapes[0].id.clone();
            session.ungroup_shapes(&context, &slide, &first).unwrap();
            assert_drawn_alike(&draw(&session), &before);
        }
        let reopened = DeckSession::open(&session.save().unwrap(), 9_203).unwrap();
        assert_drawn_alike(&draw(&reopened), &before);

        let shapes: Vec<String> = session.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .map(|shape| shape.id.clone())
            .collect();
        session.group_shapes(&context, &slide, &shapes).unwrap();
        assert_drawn_alike(&draw(&session), &before);
        let reopened = DeckSession::open(&session.save().unwrap(), 9_204).unwrap();
        assert_drawn_alike(&draw(&reopened), &before);
    }
}
