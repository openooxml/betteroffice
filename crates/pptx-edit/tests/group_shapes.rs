//! Grouping and ungrouping, from the session to the saved slide and back.

use pptx_edit::{
    DeckSession, EditCtx, EditError, EditFailureCode, EditOrigin, EditOutcome, EditRequest,
    EditTarget, PresetShapeDraft, ProposalRequest, ShapeKind, ShapeRect, ShapeSnapshot,
    UndoCaptureMode,
};
use serde_json::{Value, json};
use std::cell::RefCell;
use std::rc::Rc;
use yrs::updates::decoder::Decode;
use yrs::{Map, Transact};

const SLIDE: &str = "ppt/slides/slide1.xml";
const PNG: &[u8] = &[0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a];
const NAMESPACES: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main""#;

const ALPHA: &str = r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Alpha"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Alpha text</a:t></a:r></a:p></p:txBody></p:sp>"#;
const BETA: &str = r#"<p:sp>
  <p:nvSpPr><p:cNvPr id="3" name="Beta"><a:extLst><a:ext uri="{ABC}"><x:mine xmlns:x="urn:mine" keep="yes"/></a:ext></a:extLst></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="2700000"><a:off x="5000000" y="1000000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:sp>"#;
const PICTURE: &str = r#"<p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture" descr="A mark"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="1500000" y="3000000"/><a:ext cx="800000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#;
const GAMMA: &str = r#"<p:sp><p:nvSpPr><p:cNvPr id="5" name="Gamma"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="7000000" y="4000000"/><a:ext cx="1000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>"#;

fn rels(slide: bool) -> String {
    let extra = if slide {
        r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>"#
    } else {
        ""
    };
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{extra}</Relationships>"#
    )
}

fn deck_with(shapes: &str, after: &str) -> Vec<u8> {
    let slide = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld {NAMESPACES}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
{shapes}
</p:spTree></p:cSld>{after}</p:sld>"#
    );
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "ppt/presentation.xml",
            format!(r#"<p:presentation {NAMESPACES}><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>"#.to_owned(),
        ),
        (SLIDE, slide),
        ("ppt/slides/_rels/slide1.xml.rels", rels(true)),
        (
            "ppt/slides/slide2.xml",
            format!(r#"<p:sld {NAMESPACES}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{GAMMA}</p:spTree></p:cSld></p:sld>"#),
        ),
        ("ppt/slides/_rels/slide2.xml.rels", rels(false)),
    ];
    let mut parts: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
    parts.push(("ppt/media/image1.png".to_owned(), PNG.to_vec()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn deck() -> Vec<u8> {
    deck_with(&[ALPHA, BETA, PICTURE, GAMMA].join("\n"), "")
}

fn open(bytes: &[u8]) -> DeckSession {
    DeckSession::open(bytes, 71).unwrap()
}

fn part(bytes: &[u8], path: &str) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts.into_iter().find(|(name, _)| name == path).unwrap();
    String::from_utf8(xml).unwrap()
}

fn slide_id(session: &DeckSession, index: usize) -> String {
    session.slide_ids().unwrap()[index].clone()
}

fn shapes(session: &DeckSession) -> Vec<ShapeSnapshot> {
    session.snapshot().unwrap().slides[0].shapes.clone()
}

fn names(shapes: &[ShapeSnapshot]) -> Vec<&str> {
    shapes.iter().map(|shape| shape.name.as_str()).collect()
}

fn ids(shapes: &[ShapeSnapshot], wanted: &[&str]) -> Vec<String> {
    wanted
        .iter()
        .map(|name| {
            shapes
                .iter()
                .find(|shape| shape.name == *name)
                .unwrap_or_else(|| panic!("no {name}"))
                .id
                .clone()
        })
        .collect()
}

fn ctx() -> EditCtx {
    EditCtx::local("test")
}

fn group(session: &DeckSession, wanted: &[&str]) -> String {
    let ids = ids(&shapes(session), wanted);
    session
        .group_shapes(&ctx(), &slide_id(session, 0), &ids)
        .unwrap()
        .shape_id
}

fn frame(shape: &ShapeSnapshot) -> [i64; 4] {
    [shape.x, shape.y, shape.width, shape.height]
}

fn refusal<T: std::fmt::Debug>(result: Result<T, EditError>) -> String {
    match result.unwrap_err() {
        EditError::InvalidGeometry(message) => message,
        error => panic!("{error:?}"),
    }
}

#[test]
fn a_group_takes_the_topmost_layer_and_keeps_every_byte_of_its_shapes() {
    let source = deck();
    let session = open(&source);
    let slide = slide_id(&session, 0);
    let members = ids(&shapes(&session), &["Picture", "Alpha"]);
    let receipt = session.group_shapes(&ctx(), &slide, &members).unwrap();
    assert_eq!(receipt.index, 1);

    let after = shapes(&session);
    assert_eq!(names(&after), ["Beta", "Group 5", "Gamma"]);
    let made = &after[1];
    assert_eq!(
        (&made.id, &made.kind),
        (&receipt.shape_id, &ShapeKind::Group)
    );
    assert_eq!(names(&made.children), ["Alpha", "Picture"]);
    assert_eq!(made.children[0].id, members[1]);
    assert_eq!(frame(made), [1_000_000, 1_000_000, 2_000_000, 2_600_000]);

    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    let made = xml.split("<p:grpSp>").nth(1).unwrap();
    let made = made.split("</p:grpSp>").next().unwrap();
    assert!(
        made.contains(r#"<p:cNvPr id="6" name="Group 5"/>"#),
        "{xml}"
    );
    assert!(made.contains(r#"<a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="2600000"/><a:chOff x="1000000" y="1000000"/><a:chExt cx="2000000" cy="2600000"/>"#), "{xml}");
    for shape in [ALPHA, PICTURE] {
        assert!(made.contains(shape), "{xml}");
    }
    for shape in [BETA, GAMMA] {
        assert_eq!(xml.matches(shape).count(), 1);
    }
    for path in ["ppt/slides/slide2.xml", "ppt/slides/_rels/slide1.xml.rels"] {
        assert_eq!(part(&saved, path), part(&source, path));
    }

    let reopened = shapes(&open(&saved));
    assert_eq!(names(&reopened), ["Beta", "Group 5", "Gamma"]);
    assert_eq!(names(&reopened[1].children), ["Alpha", "Picture"]);
    assert_eq!(
        frame(&reopened[1]),
        [1_000_000, 1_000_000, 2_000_000, 2_600_000]
    );
}

#[test]
fn a_turned_shape_counts_as_it_is_drawn() {
    let session = open(&deck());
    group(&session, &["Beta", "Gamma"]);
    let shapes = shapes(&session);
    let made = shapes.last().unwrap();
    assert_eq!(frame(made), [4_792_893, 792_893, 3_207_107, 3_707_107]);
}

#[test]
fn grouping_undoes_and_redoes_as_one_step() {
    let source = deck();
    let session = open(&source);
    let before = session.snapshot().unwrap();
    let made = group(&session, &["Alpha", "Beta"]);
    let grouped = session.snapshot().unwrap();
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
    assert!(session.redo());
    assert_eq!(session.snapshot().unwrap(), grouped);
    let receipt = session
        .ungroup_shapes(&ctx(), &slide_id(&session, 0), &made)
        .unwrap();
    assert_eq!(
        receipt.shape_ids,
        ids(&before.slides[0].shapes, &["Alpha", "Beta"])
    );
    assert_eq!(shapes(&session), before.slides[0].shapes);
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), grouped);
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn a_new_group_moves_resizes_and_takes_text_edits() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let made = group(&session, &["Alpha", "Picture"]);
    let story = shapes(&session)[1].children[0].text_stories[0].id.clone();
    session
        .insert_text(&ctx(), &story, 0, "New ", &Default::default())
        .unwrap();
    session
        .set_shape_rect(
            &ctx(),
            &slide,
            &made,
            ShapeRect {
                x: 500_000,
                y: 600_000,
                width: 4_000_000,
                height: 5_200_000,
            },
        )
        .unwrap();
    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    assert!(xml.contains(r#"<a:off x="500000" y="600000"/><a:ext cx="4000000" cy="5200000"/><a:chOff x="1000000" y="1000000"/><a:chExt cx="2000000" cy="2600000"/>"#), "{xml}");
    assert!(xml.contains("New ") && xml.contains("Alpha text"));
    assert!(xml.contains(r#"<a:hlinkClick r:id="rId2"/>"#));

    let reopened = open(&saved);
    let slide = slide_id(&reopened, 0);
    let made = shapes(&reopened)[1].id.clone();
    reopened.ungroup_shapes(&ctx(), &slide, &made).unwrap();
    let after = shapes(&reopened);
    assert_eq!(names(&after), ["Beta", "Alpha", "Picture", "Gamma"]);
    assert_eq!(frame(&after[1]), [500_000, 600_000, 4_000_000, 2_000_000]);
    assert_eq!(
        frame(&after[2]),
        [1_500_000, 4_600_000, 1_600_000, 1_200_000]
    );
    let xml = part(&reopened.save().unwrap(), SLIDE);
    assert!(!xml.contains("grpSp>"), "{xml}");
    assert!(xml.contains(BETA) && xml.contains(GAMMA));
    assert!(xml.contains(r#"<a:off x="500000" y="600000"/><a:ext cx="4000000" cy="2000000"/>"#));
}

#[test]
fn groups_nest_and_come_apart_one_level_at_a_time() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let before = shapes(&session);
    group(&session, &["Alpha", "Beta"]);
    let outer = group(&session, &["Group 5", "Gamma"]);
    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    assert_eq!(xml.matches("<p:grpSp>").count(), 2);
    assert!(xml.contains(r#"id="6""#) && xml.contains(r#"id="7""#));
    for shape in [ALPHA, BETA, PICTURE, GAMMA] {
        assert!(xml.contains(shape));
    }
    let nested = shapes(&open(&saved));
    assert_eq!(names(&nested), ["Picture", "Group 6"]);
    assert_eq!(names(&nested[1].children), ["Group 5", "Gamma"]);

    let inner = session.ungroup_shapes(&ctx(), &slide, &outer).unwrap();
    assert_eq!(names(&shapes(&session)), ["Picture", "Group 5", "Gamma"]);
    session
        .ungroup_shapes(&ctx(), &slide, &inner.shape_ids[0])
        .unwrap();
    let after = shapes(&session);
    assert_eq!(names(&after), ["Picture", "Alpha", "Beta", "Gamma"]);
    for shape in &after {
        assert!(before.contains(shape));
    }
}

#[test]
fn a_second_session_sees_the_group_and_keeps_editing() {
    let source = deck();
    let session = open(&source);
    let peer = DeckSession::open(&source, 72).unwrap();
    let made = group(&session, &["Alpha", "Beta"]);
    peer.apply_update_v1(&session.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(peer.snapshot().unwrap(), session.snapshot().unwrap());
    peer.ungroup_shapes(&ctx(), &slide_id(&peer, 0), &made)
        .unwrap();
    session
        .apply_update_v1(&peer.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(peer.snapshot().unwrap(), session.snapshot().unwrap());
    assert_eq!(session.save().unwrap(), peer.save().unwrap());
}

fn sync(a: &DeckSession, b: &DeckSession) {
    let (from_a, from_b) = (a.encode_state_as_update_v1(), b.encode_state_as_update_v1());
    a.apply_update_v1(&from_b).unwrap();
    b.apply_update_v1(&from_a).unwrap();
    assert_eq!(a.snapshot().unwrap(), b.snapshot().unwrap());
}

fn count(shapes: &[ShapeSnapshot], name: &str) -> usize {
    shapes
        .iter()
        .map(|shape| usize::from(shape.name == name) + count(&shape.children, name))
        .sum()
}

#[test]
fn a_shape_grouped_twice_at_once_ends_up_in_one_group() {
    let source = deck();
    let session = open(&source);
    let peer = DeckSession::open(&source, 72).unwrap();
    group(&session, &["Alpha", "Beta"]);
    group(&peer, &["Beta", "Gamma"]);
    sync(&session, &peer);
    let merged = shapes(&session);
    for name in ["Alpha", "Beta", "Picture", "Gamma"] {
        assert_eq!(count(&merged, name), 1, "{name} in {merged:#?}");
    }
    let saved = session.save().unwrap();
    assert_eq!(saved, peer.save().unwrap());
    assert_eq!(shapes(&open(&saved)).len(), merged.len());
}

#[test]
fn ungrouping_while_a_peer_edits_or_ungroups_keeps_every_shape_once() {
    let source = open(&deck());
    group(&source, &["Alpha", "Beta"]);
    let source = source.save().unwrap();
    let session = open(&source);
    let peer = DeckSession::open(&source, 72).unwrap();
    let made = ids(&shapes(&session), &["Group 5"]).remove(0);
    let alpha = shapes(&session)[0].children[0].clone();
    let slide = slide_id(&session, 0);
    session.ungroup_shapes(&ctx(), &slide, &made).unwrap();
    peer.insert_text(
        &ctx(),
        &alpha.text_stories[0].id,
        0,
        "New ",
        &Default::default(),
    )
    .unwrap();
    peer.ungroup_shapes(&ctx(), &slide, &made).unwrap();
    sync(&session, &peer);
    let merged = shapes(&session);
    for name in ["Alpha", "Beta", "Picture", "Gamma"] {
        assert_eq!(count(&merged, name), 1, "{name}");
    }
    assert_eq!(count(&merged, "Group 5"), 0);
    let kept = merged.iter().find(|shape| shape.id == alpha.id).unwrap();
    assert_eq!(
        kept.text_stories[0].paragraphs[0].runs[0].text,
        "New Alpha text"
    );
}

#[test]
fn a_copied_slide_has_its_own_group() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let made = group(&session, &["Alpha", "Picture"]);
    let copy = session.duplicate_slide(&ctx(), &slide, 1).unwrap().slide_id;
    let copied = session.snapshot().unwrap().slides[1].clone();
    assert_eq!(copied.id, copy);
    assert_eq!(names(&copied.shapes), ["Beta", "Group 5", "Gamma"]);
    assert_eq!(names(&copied.shapes[1].children), ["Alpha", "Picture"]);
    session
        .ungroup_shapes(&ctx(), &copy, &copied.shapes[1].id)
        .unwrap();
    assert_eq!(names(&shapes(&session)), ["Beta", "Group 5", "Gamma"]);
    let saved = session.save().unwrap();
    let decks = open(&saved).snapshot().unwrap();
    assert_eq!(names(&decks.slides[0].shapes), ["Beta", "Group 5", "Gamma"]);
    assert_eq!(
        names(&decks.slides[1].shapes),
        ["Beta", "Alpha", "Picture", "Gamma"]
    );
    session.ungroup_shapes(&ctx(), &slide, &made).unwrap();
}

#[test]
fn new_shapes_and_new_slides_can_be_grouped() {
    let session = open(&deck());
    let slide = session.insert_slide(&ctx(), 1, None).unwrap().slide_id;
    let draft = |name: &str, x: i64| PresetShapeDraft {
        name: name.to_owned(),
        geometry: "rect".to_owned(),
        rect: ShapeRect {
            x,
            y: 0,
            width: 100_000,
            height: 100_000,
        },
        fill: None,
        text: None,
        style: None,
        text_anchor: None,
    };
    let made: Vec<String> = [("One", 0), ("Two", 300_000)]
        .into_iter()
        .map(|(name, x)| {
            session
                .add_shape(&ctx(), &slide, &draft(name, x))
                .unwrap()
                .shape_id
        })
        .collect();
    session.group_shapes(&ctx(), &slide, &made).unwrap();
    let reopened = open(&session.save().unwrap()).snapshot().unwrap();
    let group = reopened.slides[1].shapes.last().unwrap();
    assert_eq!(names(&group.children), ["One", "Two"]);
    assert_eq!(frame(group), [0, 0, 400_000, 100_000]);
}

fn existing_group(transform: &str, properties: &str, children: &str) -> String {
    format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Old group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>{transform}{properties}</p:grpSpPr>{children}</p:grpSp>"#
    )
}

fn ungroup_old(bytes: &[u8]) -> Result<(DeckSession, Vec<ShapeSnapshot>), EditError> {
    let session = open(bytes);
    let slide = slide_id(&session, 0);
    let group = ids(&shapes(&session), &["Old group"]).remove(0);
    session.ungroup_shapes(&ctx(), &slide, &group)?;
    let after = shapes(&session);
    Ok((session, after))
}

#[test]
fn a_turned_flipped_and_scaled_group_leaves_its_shapes_in_place() {
    let transform = r#"<a:xfrm rot="5400000" flipH="1"><a:off x="2000000" y="1000000"/><a:ext cx="4000000" cy="2000000"/><a:chOff x="1000000" y="1000000"/><a:chExt cx="2000000" cy="1000000"/></a:xfrm>"#;
    let child = ALPHA.replace(
        r#"<a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/>"#,
        r#"<a:off x="1000000" y="1000000"/><a:ext cx="500000" cy="250000"/>"#,
    );
    let bytes = deck_with(&existing_group(transform, "", &child), "");
    let (session, after) = ungroup_old(&bytes).unwrap();
    // Centre (-1500000, -750000) from the group's; mirrored, then turned a quarter.
    assert_eq!(frame(&after[0]), [4_250_000, 3_250_000, 1_000_000, 500_000]);
    assert_eq!(
        (after[0].rotation_deg, after[0].flip_h, after[0].flip_v),
        (90.0, true, false)
    );
    let saved = session.save().unwrap();
    assert!(part(&saved, SLIDE).contains(r#"<a:xfrm flipH="1" rot="5400000"><a:off x="4250000" y="3250000"/><a:ext cx="1000000" cy="500000"/></a:xfrm>"#), "{}", part(&saved, SLIDE));
    let reopened = shapes(&open(&saved));
    assert_eq!(frame(&reopened[0]), frame(&after[0]));
    assert_eq!(reopened[0].rotation_deg, 90.0);
}

const PLAIN: &str = r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="12000000" cy="6000000"/><a:chOff x="0" y="0"/><a:chExt cx="12000000" cy="6000000"/></a:xfrm>"#;

#[test]
fn an_ungrouped_shape_takes_the_namespaces_and_fill_it_had_from_the_group() {
    let child = GAMMA.replace(
        "</a:prstGeom></p:spPr>",
        r#"</a:prstGeom><a:grpFill/></p:spPr><p:extLst><p:ext uri="{X}"><q:own/></p:ext></p:extLst>"#,
    );
    let group = existing_group(
        PLAIN,
        r#"<a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill>"#,
        &child,
    )
    .replacen("<p:grpSp>", r#"<p:grpSp xmlns:q="urn:q">"#, 1);
    let (session, after) = ungroup_old(&deck_with(&group, "")).unwrap();
    assert_eq!(names(&after), ["Gamma"]);
    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    assert!(
        xml.contains(r#"xmlns:q="urn:q""#) && xml.contains("<q:own/>"),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill>"#));
    assert!(!xml.contains("grpFill") && !xml.contains("grpSp>"), "{xml}");
    assert_eq!(
        shapes(&open(&saved))[0].resolved_fill_color.as_deref(),
        Some("#ABCDEF")
    );
}

#[test]
fn what_cannot_be_grouped_is_refused_and_changes_nothing() {
    let title = ALPHA
        .replace(r#"id="2" name="Alpha""#, r#"id="7" name="Title""#)
        .replace("<p:nvPr/>", r#"<p:nvPr><p:ph type="title"/></p:nvPr>"#);
    let table = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="8" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1000"/></a:tblGrid><a:tr h="1000"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#;
    let object = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"/></a:graphic></p:graphicFrame>"#;
    let locked = GAMMA
        .replace(r#"id="5" name="Gamma""#, r#"id="11" name="Locked""#)
        .replace(
            "<p:cNvSpPr/>",
            r#"<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>"#,
        );
    let old = existing_group(PLAIN, "", BETA);
    let source = deck_with(&[ALPHA, &title, table, object, &locked, &old].concat(), "");
    let session = open(&source);
    let slide = slide_id(&session, 0);
    let all = shapes(&session);
    let before = session.snapshot().unwrap();
    let attempt = |ids: &[String]| refusal(session.group_shapes(&ctx(), &slide, ids));
    for (name, reason) in [
        ("Title", "placeholder"),
        ("Table", "table"),
        ("Object", "embedded object"),
        ("Locked", "locked"),
    ] {
        let message = attempt(&ids(&all, &["Alpha", name]));
        assert!(message.contains(reason), "{message}");
    }
    let alpha = ids(&all, &["Alpha"]).remove(0);
    assert!(attempt(std::slice::from_ref(&alpha)).contains("at least two"));
    assert!(attempt(&[alpha.clone(), alpha.clone()]).contains("twice"));
    let nested = all.last().unwrap().children[0].id.clone();
    assert!(attempt(&[alpha.clone(), nested]).contains("inside a group"));
    let elsewhere = session.snapshot().unwrap().slides[1].shapes[0].id.clone();
    assert!(matches!(
        session.group_shapes(&ctx(), &slide, &[alpha.clone(), elsewhere]),
        Err(EditError::ShapeNotFound(_))
    ));
    assert!(refusal(session.ungroup_shapes(&ctx(), &slide, &alpha)).contains("not a group"));
    assert_eq!(session.snapshot().unwrap(), before);
    assert!(!session.can_undo());
}

const INK: &str = r#"<p:contentPart r:id="rId3"/>"#;

#[test]
fn what_cannot_be_ungrouped_without_a_visible_change_is_refused() {
    let stretched = PLAIN.replacen("cy=\"6000000\"", "cy=\"3000000\"", 1);
    let cases = [
        (existing_group(&stretched, "", BETA), "stretched"),
        (
            existing_group(
                PLAIN,
                r#"<a:effectLst><a:glow rad="1"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>"#,
                ALPHA,
            ),
            "effect",
        ),
        (
            existing_group(
                PLAIN,
                r#"<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill>"#,
                &GAMMA.replace("</a:prstGeom>", "</a:prstGeom><a:grpFill/>"),
            ),
            "one fill",
        ),
        (
            existing_group(PLAIN, "", ALPHA).replace(
                "<p:cNvGrpSpPr/>",
                r#"<p:cNvGrpSpPr><a:grpSpLocks noUngrp="1"/></p:cNvGrpSpPr>"#,
            ),
            "locked",
        ),
        (
            existing_group(PLAIN, "", ALPHA)
                .replace(r#"name="Old group""#, r#"name="Old group" hidden="1""#),
            "hidden",
        ),
        (
            existing_group(PLAIN, "", &format!("{ALPHA}{INK}")),
            "would be lost",
        ),
        (
            existing_group(
                PLAIN,
                "",
                &format!(
                    r#"{ALPHA}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">{INK}</mc:Choice></mc:AlternateContent>"#
                ),
            ),
            "would be lost",
        ),
    ];
    for (group, reason) in cases {
        let source = deck_with(&group, "");
        let message = refusal(ungroup_old(&source).map(|_| ()));
        assert!(message.contains(reason), "{message}");
    }
}

/// Gamma as the newer and as the older version of one shape.
fn versions() -> String {
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">{GAMMA}</mc:Choice><mc:Fallback>{GAMMA}</mc:Fallback></mc:AlternateContent>"#
    )
}

#[test]
fn a_moved_group_with_two_versions_of_a_shape_is_not_ungrouped() {
    let children = versions() + ALPHA;
    let still = deck_with(&existing_group(PLAIN, "", &children), "");
    let changes = [
        ("<a:off x=\"0\"", "<a:off x=\"500000\""),
        (
            "cx=\"12000000\" cy=\"6000000\"",
            "cx=\"6000000\" cy=\"3000000\"",
        ),
        ("<a:xfrm>", "<a:xfrm rot=\"5400000\">"),
        ("<a:xfrm>", "<a:xfrm flipH=\"1\">"),
    ];
    for (from, to) in changes {
        let transform = PLAIN.replacen(from, to, 1);
        assert_ne!(transform, PLAIN);
        let source = deck_with(&existing_group(&transform, "", &children), "");
        let message = refusal(ungroup_old(&source).map(|_| ()));
        assert!(message.contains("second version"), "{to}: {message}");
    }

    let session = open(&still);
    let slide = slide_id(&session, 0);
    let old = ids(&shapes(&session), &["Old group"]).remove(0);
    let moved = ShapeRect {
        x: 500_000,
        y: 0,
        width: 12_000_000,
        height: 6_000_000,
    };
    session.set_shape_rect(&ctx(), &slide, &old, moved).unwrap();
    let before = session.snapshot().unwrap();
    let message = refusal(session.ungroup_shapes(&ctx(), &slide, &old));
    assert!(message.contains("second version"), "{message}");
    assert_eq!(session.snapshot().unwrap(), before);
    assert!(session.undo());
    session.ungroup_shapes(&ctx(), &slide, &old).unwrap();
    assert_eq!(names(&shapes(&session)), ["Gamma", "Alpha"]);
    assert!(part(&session.save().unwrap(), SLIDE).contains(&versions()));
}

#[test]
fn a_stretched_group_is_kept_when_only_the_other_version_would_change() {
    let place = r#"<a:off x="7000000" y="4000000"/><a:ext cx="1000000" cy="500000"/>"#;
    let at = |width: u32| {
        let there = format!(r#"<a:off x="0" y="0"/><a:ext cx="{width}" cy="500000"/>"#);
        let shape = GAMMA.replace(place, &there);
        assert_ne!(shape, GAMMA);
        shape
    };
    let (line, wide) = (
        at(0).replace(r#"prst="rect""#, r#"prst="line""#),
        at(100_000),
    );
    let both = versions()
        .replacen(GAMMA, &wide, 1)
        .replacen(GAMMA, &line, 1);
    let twice = PLAIN.replace(r#"<a:chExt cx="12000000""#, r#"<a:chExt cx="6000000""#);
    assert_ne!(twice, PLAIN);
    let source = deck_with(&existing_group(&twice, "", &(both.clone() + ALPHA)), "");
    let message = refusal(ungroup_old(&source).map(|_| ()));
    assert!(message.contains("second version"), "{message}");
    let still = deck_with(&existing_group(PLAIN, "", &(both.clone() + ALPHA)), "");
    let (session, _) = ungroup_old(&still).unwrap();
    assert!(part(&session.save().unwrap(), SLIDE).contains(&both));
}

#[test]
fn a_moved_group_made_here_is_asked_for_second_versions_too() {
    let bytes = deck_with(&(versions() + ALPHA + BETA), "");
    let move_and_ungroup = |session: &DeckSession, index: usize, wanted: &[&str]| {
        let slide = session.snapshot().unwrap().slides[index].clone();
        let made = session
            .group_shapes(&ctx(), &slide.id, &ids(&slide.shapes, wanted))
            .unwrap()
            .shape_id;
        session.move_shape(&ctx(), &slide.id, &made, 0, 0).unwrap();
        session.ungroup_shapes(&ctx(), &slide.id, &made)
    };
    let session = open(&bytes);
    let slide = slide_id(&session, 0);
    session.duplicate_slide(&ctx(), &slide, 1).unwrap();
    let message = refusal(move_and_ungroup(&session, 1, &["Gamma", "Alpha"]));
    assert!(message.contains("second version"), "{message}");
    move_and_ungroup(&session, 0, &["Alpha", "Beta"]).unwrap();

    let state = open(&bytes).encode_state_as_update_v1();
    let session = DeckSession::open_from_update(&state, 72).unwrap();
    let message = refusal(move_and_ungroup(&session, 0, &["Alpha", "Beta"]));
    assert!(message.contains("not open here"), "{message}");
}

#[test]
fn a_group_in_a_moved_group_keeps_both_versions_of_its_shape() {
    let inner = existing_group(PLAIN, "", &versions())
        .replace(r#"id="9" name="Old group""#, r#"id="40" name="Inner""#);
    let moved = PLAIN.replacen("<a:off x=\"0\"", "<a:off x=\"500000\"", 1);
    let bytes = deck_with(&existing_group(&moved, "", &(inner + ALPHA)), "");
    let (session, after) = ungroup_old(&bytes).unwrap();
    assert_eq!(names(&after), ["Inner", "Alpha"]);
    assert_eq!(frame(&after[0]), [500_000, 0, 12_000_000, 6_000_000]);
    let saved = session.save().unwrap();
    let place = r#"<a:off x="7000000" y="4000000"/><a:ext cx="1000000" cy="500000"/>"#;
    assert_eq!(part(&saved, SLIDE).matches(place).count(), 2);
    let reopened = shapes(&open(&saved));
    assert_eq!(frame(&reopened[0]), frame(&after[0]));
    assert_eq!(
        frame(&reopened[0].children[0]),
        frame(&after[0].children[0])
    );
}

fn effect(node: &str, target: u32, id: u32) -> String {
    format!(
        r#"<p:par><p:cTn id="{id}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="{}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>"#,
        id + 1
    )
}

fn click(effects: &str, id: u32) -> String {
    format!(
        r#"<p:par><p:cTn id="{id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"#,
        id + 1
    )
}

fn timing(clicks: &str, more: &str, builds: &str) -> String {
    format!(
        r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{clicks}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>{more}</p:childTnLst></p:cTn></p:par></p:tnLst>{builds}</p:timing>"#
    )
}

#[test]
fn grouping_drops_the_animations_of_its_shapes_and_keeps_the_others() {
    let gamma = click(&effect("clickEffect", 5, 30), 28);
    let shared = click(
        &(effect("clickEffect", 2, 12) + &effect("withEffect", 5, 14)),
        10,
    );
    let builds = r#"<p:bldLst><p:bldP spid="2" grpId="0" animBg="1"/><p:bldP spid="5" grpId="0" animBg="1"/></p:bldLst>"#;
    let source = deck_with(
        &[ALPHA, BETA, PICTURE, GAMMA].concat(),
        &timing(
            &(click(&effect("clickEffect", 3, 5), 3) + &shared + &gamma),
            "",
            builds,
        ),
    );
    let session = open(&source);
    let slide = slide_id(&session, 0);
    let made = group(&session, &["Alpha", "Beta"]);
    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    assert!(
        !xml.contains(r#"spid="2""#) && !xml.contains(r#"spid="3""#),
        "{xml}"
    );
    assert_eq!(xml.matches(r#"<p:spTgt spid="5"/>"#).count(), 2);
    // "With previous" stays, so with no click before it the effect starts with the slide.
    assert_eq!(xml.matches(r#"nodeType="withEffect""#).count(), 1);
    assert_eq!(xml.matches(r#"nodeType="clickEffect""#).count(), 1);
    assert_eq!(xml.matches(r#"evt="onBegin""#).count(), 1);
    assert!(xml.contains(&gamma));
    assert!(xml.contains(r#"<p:bldLst><p:bldP spid="5" grpId="0" animBg="1"/></p:bldLst>"#));

    session.ungroup_shapes(&ctx(), &slide, &made).unwrap();
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));

    let only = deck_with(
        &[ALPHA, BETA].concat(),
        &timing(&click(&effect("clickEffect", 2, 5), 3), "", ""),
    );
    let session = open(&only);
    group(&session, &["Alpha", "Beta"]);
    assert!(!part(&session.save().unwrap(), SLIDE).contains("timing"));
}

/// A sequence that a click on `trigger` starts, with one effect on Gamma.
fn started_by(trigger: u32) -> String {
    format!(
        r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="40" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{trigger}"/></p:tgtEl></p:cond></p:stCondLst><p:childTnLst>{}</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{trigger}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"#,
        click(&effect("clickEffect", 5, 44), 41)
    )
}

fn assert_released(xml: &str, kept: &str) {
    assert!(
        !xml.contains("interactiveSeq") && !xml.contains("onClick"),
        "{xml}"
    );
    let main = xml.split(r#"nodeType="mainSeq""#).nth(1).unwrap();
    assert!(main.contains(kept), "{xml}");
    assert_eq!(main.matches(r#"nodeType="clickEffect""#).count(), 2);
    assert_eq!(main.matches(r#"<p:spTgt spid="5"/>"#).count(), 2);
}

#[test]
fn what_a_grouped_shape_started_goes_to_the_main_sequence() {
    let kept = click(&effect("clickEffect", 5, 30), 28);
    let source = deck_with(
        &[ALPHA, BETA, GAMMA].concat(),
        &timing(&kept, &started_by(2), ""),
    );
    let session = open(&source);
    group(&session, &["Alpha", "Beta"]);
    let xml = part(&session.save().unwrap(), SLIDE);
    assert_released(&xml, &kept);
    assert!(session.undo());
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
}

#[test]
fn ungrouping_ends_the_groups_animation_and_keeps_what_it_started() {
    let kept = click(&effect("clickEffect", 5, 30), 28);
    let source = deck_with(
        &(existing_group(PLAIN, "", ALPHA) + GAMMA),
        &timing(
            &(click(&effect("clickEffect", 9, 5), 3) + &kept),
            &started_by(9),
            "",
        ),
    );
    let (session, _) = ungroup_old(&source).unwrap();
    let xml = part(&session.save().unwrap(), SLIDE);
    assert!(!xml.contains(r#"spid="9""#), "{xml}");
    assert_released(&xml, &kept);
    assert!(xml.contains(ALPHA) && xml.contains(GAMMA));
}

fn batch(session: &DeckSession, steps: Value) -> EditOutcome {
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": session.version(),
        "steps": steps,
    }))
    .unwrap();
    session.apply_edits(&request).unwrap()
}

#[test]
fn a_batch_groups_and_ungroups_or_changes_nothing() {
    let session = open(&deck_with(
        &(existing_group(PLAIN, "", ALPHA) + BETA + GAMMA),
        "",
    ));
    let slide = slide_id(&session, 0);
    let before = session.snapshot().unwrap();
    let all = shapes(&session);
    let old = &all[0].id;
    let story = &all[0].children[0].text_stories[0].id;
    let pair = ids(&all, &["Beta", "Gamma"]);
    let regroup = json!({ "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": pair });
    let split = json!({ "op": "ungroupShapes", "target": { "slideId": slide, "shapeId": old } });

    for (steps, code) in [
        (
            json!([regroup, { "op": "setShapeFill", "target": { "slideId": slide, "shapeId": pair[0] }, "color": "#112233" }]),
            EditFailureCode::OverlappingSteps,
        ),
        (json!([split, split]), EditFailureCode::OverlappingSteps),
        (
            json!([{ "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": [pair[0], "nope"] }]),
            EditFailureCode::MissingTarget,
        ),
        (
            json!([split, { "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": [pair[0]] }]),
            EditFailureCode::Unsupported,
        ),
    ] {
        let Err(refused) = batch(&session, steps) else {
            panic!("expected {code:?}");
        };
        assert_eq!(refused.failure.code, code);
    }
    assert_eq!(session.snapshot().unwrap(), before);

    let steps = json!([
        regroup,
        split,
        { "op": "insertText", "target": { "kind": "range", "slideId": slide, "shapeId": all[0].children[0].id, "storyId": story, "start": 0, "end": 0 }, "at": "start", "text": "New " },
    ]);
    let Ok(applied) = batch(&session, steps) else {
        panic!("the batch applies");
    };
    let after = shapes(&session);
    assert_eq!(names(&after), ["Alpha", "Group 5"]);
    let EditTarget::Shape(target) = &applied.receipts[0].target else {
        panic!("{:?}", applied.receipts[0]);
    };
    assert_eq!(target.shape_id, after[1].id);
    assert!(
        after[0].text_stories[0].paragraphs[0].runs[0]
            .text
            .starts_with("New ")
    );
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn a_shared_session_refuses_to_group_and_to_ungroup() {
    let session = open(&deck_with(
        &(existing_group(PLAIN, "", ALPHA) + BETA + GAMMA),
        "",
    ));
    session.set_collaborative().unwrap();
    let slide = slide_id(&session, 0);
    let before = session.snapshot().unwrap();
    let all = shapes(&session);
    let old = all[0].id.clone();
    let pair = ids(&all, &["Beta", "Gamma"]);
    let refused = EditError::CollaborativeStructureOperation.to_string();
    let grouped = session.group_shapes(&ctx(), &slide, &pair).unwrap_err();
    assert_eq!(grouped.to_string(), refused);
    let apart = session.ungroup_shapes(&ctx(), &slide, &old).unwrap_err();
    assert_eq!(apart.to_string(), refused);
    for step in [
        json!({ "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": pair }),
        json!({ "op": "ungroupShapes", "target": { "slideId": slide, "shapeId": old } }),
    ] {
        let Err(refusal) = batch(&session, json!([step])) else {
            panic!("expected a refusal");
        };
        assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
        assert_eq!(refusal.failure.message, refused);
    }
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn undo_does_not_take_a_group_apart_once_the_deck_is_shared() {
    for way in ["direct", "batch", "proposal"] {
        let session = open(&deck());
        let slide = slide_id(&session, 0);
        let pair = ids(&shapes(&session), &["Alpha", "Beta"]);
        match way {
            "direct" => drop(session.group_shapes(&ctx(), &slide, &pair).unwrap()),
            "batch" => drop(batch(
                &session,
                json!([{ "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": pair }]),
            )),
            _ => {
                let id = propose(
                    &session,
                    json!([{ "type": "groupShapes", "slideId": slide, "shapeIds": pair }]),
                );
                session.accept_proposal(&id, false).unwrap();
            }
        }
        assert!(session.can_undo(), "{way}");
        let grouped = session.snapshot().unwrap();
        assert_eq!(names(&grouped.slides[0].shapes).len(), 3, "{way}");
        session.set_collaborative().unwrap();
        assert!(!session.undo() && !session.redo(), "{way}");
        assert_eq!(session.snapshot().unwrap(), grouped, "{way}");
    }
}

#[test]
fn a_group_outlives_a_new_shape_whose_addition_is_undone() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let alpha = ids(&shapes(&session), &["Alpha"]).remove(0);
    let draft: PresetShapeDraft = serde_json::from_value(json!({
        "name": "New", "geometry": "rect", "rect": { "x": 0, "y": 0, "width": 100, "height": 100 }
    }))
    .unwrap();
    let new = session.add_shape(&ctx(), &slide, &draft).unwrap().shape_id;
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": session.version(),
        "history": "none",
        "steps": [{ "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": [alpha, new] }],
    }))
    .unwrap();
    assert!(session.apply_edits(&request).unwrap().is_ok());
    assert!(session.undo());
    let group = shapes(&session).pop().unwrap();
    assert_eq!(names(&group.children), ["Alpha"]);
    let reopened = shapes(&open(&session.save().unwrap()));
    assert_eq!(names(&reopened.last().unwrap().children), ["Alpha"]);
}

#[test]
fn a_group_of_a_file_that_is_not_open_here_stays_together() {
    let bytes = deck_with(&existing_group(PLAIN, "", &format!("{ALPHA}{INK}")), "");
    let state = open(&bytes).encode_state_as_update_v1();
    let session = DeckSession::open_from_update(&state, 72).unwrap();
    let slide = slide_id(&session, 0);
    let group = ids(&shapes(&session), &["Old group"]).remove(0);
    let message = refusal(session.ungroup_shapes(&ctx(), &slide, &group));
    assert!(message.contains("not open here"), "{message}");
}

fn stored_version(session: &DeckSession) -> f64 {
    let doc = yrs::Doc::new();
    let update = yrs::Update::decode_v1(&session.encode_state_as_update_v1()).unwrap();
    doc.transact_mut().apply_update(update).unwrap();
    let meta = doc.get_or_insert_map("pptx:meta");
    match meta.get(&doc.transact(), "schemaVersion") {
        Some(yrs::Out::Any(yrs::Any::Number(version))) => version,
        other => panic!("{other:?}"),
    }
}

#[test]
fn only_a_deck_with_regrouped_shapes_asks_for_this_release() {
    let bytes = deck_with(&(existing_group(PLAIN, "", ALPHA) + BETA + GAMMA), "");
    let session = open(&bytes);
    let slide = slide_id(&session, 0);
    let all = shapes(&session);
    assert_eq!(stored_version(&session), 2.5);
    session
        .group_shapes(&ctx(), &slide, &ids(&all, &["Beta", "Gamma"]))
        .unwrap();
    assert_eq!(stored_version(&session), 2.6);
    session
        .ungroup_shapes(&ctx(), &slide, &ids(&all, &["Old group"]).remove(0))
        .unwrap();
    let state = session.encode_state_as_update_v1();
    let again = DeckSession::open_from_update_with_source(&state, &bytes, 73).unwrap();
    assert_eq!(again.snapshot().unwrap(), session.snapshot().unwrap());
    assert_eq!(again.save().unwrap(), session.save().unwrap());

    for step in [DeckSession::undo, DeckSession::undo, DeckSession::redo] {
        assert!(step(&session));
        assert_eq!(stored_version(&session), 2.6);
    }
    let saved = open(&session.save().unwrap());
    assert_eq!(stored_version(&saved), 2.5);
}

#[test]
fn the_update_that_brings_a_grouping_brings_its_version() {
    let has_group =
        |session: &DeckSession| shapes(session).iter().any(|s| s.kind == ShapeKind::Group);
    for accepted in [false, true] {
        let bytes = deck();
        let session = open(&bytes);
        let state = session.encode_state_as_update_v1();
        let peer = DeckSession::open_from_update_with_source(&state, &bytes, 74).unwrap();
        let updates = Rc::new(RefCell::new(Vec::new()));
        let sent = updates.clone();
        let _watch = session
            .observe_update_v1(move |event| sent.borrow_mut().push(event.update))
            .unwrap();
        let slide = slide_id(&session, 0);
        let shape_ids = ids(&shapes(&session), &["Alpha", "Gamma"]);
        if accepted {
            let edit = json!({ "type": "groupShapes", "slideId": slide, "shapeIds": shape_ids });
            let proposal = propose(&session, json!([edit]));
            session.accept_proposal(&proposal, false).unwrap();
        } else {
            let step = json!({
                "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": shape_ids,
            });
            assert!(batch(&session, json!([step])).unwrap().applied);
        }
        for update in updates.borrow().iter() {
            peer.apply_update_v1(update).unwrap();
            assert!(!has_group(&peer) || stored_version(&peer) == 2.6);
        }
        assert!(has_group(&peer));
        assert_eq!(peer.snapshot().unwrap(), session.snapshot().unwrap());
        for grouped in [false, true] {
            assert!(if grouped {
                session.redo()
            } else {
                session.undo()
            });
            assert_eq!(has_group(&session), grouped);
            assert_eq!(stored_version(&session), 2.6);
        }
    }
}

#[test]
fn a_deck_with_a_slide_hidden_here_asks_for_this_release_too() {
    for batched in [false, true] {
        let bytes = deck();
        let session = open(&bytes);
        let state = session.encode_state_as_update_v1();
        let peer = DeckSession::open_from_update_with_source(&state, &bytes, 74).unwrap();
        let updates = Rc::new(RefCell::new(Vec::new()));
        let sent = updates.clone();
        let _watch = session
            .observe_update_v1(move |event| sent.borrow_mut().push(event.update))
            .unwrap();
        let slide = slide_id(&session, 0);
        if batched {
            let step =
                json!({ "op": "setSlideHidden", "target": { "slideId": slide }, "hidden": true });
            assert!(batch(&session, json!([step])).unwrap().applied);
        } else {
            session.set_slide_hidden(&ctx(), &slide, true).unwrap();
        }
        for update in updates.borrow().iter() {
            let shown = peer.apply_update_v1(update).unwrap().slides[0]
                .hidden
                .is_none();
            assert!(shown || stored_version(&peer) == 2.6);
        }
        assert_eq!(peer.snapshot().unwrap(), session.snapshot().unwrap());
        assert_eq!(stored_version(&session), 2.6);
        let saved = open(&session.save().unwrap());
        assert_eq!(saved.snapshot().unwrap().slides[0].hidden, Some(true));
        assert_eq!(stored_version(&saved), 2.5);
        assert!(session.undo());
        assert_eq!(stored_version(&session), 2.6);
        assert_eq!(session.save().unwrap(), open(&bytes).save().unwrap());
    }
}

#[test]
fn a_visibility_that_does_not_change_asks_for_nothing() {
    for file in [None, Some(false), Some(true)] {
        let mut parts = ooxml_opc::unzip_parts(&deck()).unwrap();
        let (_, xml) = parts.iter_mut().find(|(path, _)| path == SLIDE).unwrap();
        if let Some(hidden) = file {
            let marked = format!(r#"<p:sld show="{}" "#, u8::from(!hidden));
            let source = String::from_utf8(xml.clone()).unwrap();
            assert!(source.contains("<p:sld "));
            *xml = source.replacen("<p:sld ", &marked, 1).into_bytes();
        }
        let session = open(&ooxml_opc::rezip_parts(&parts).unwrap());
        let slide = slide_id(&session, 0);
        let hidden = file == Some(true);
        assert_eq!(
            session.snapshot().unwrap().slides[0].hidden == Some(true),
            hidden
        );
        session.set_slide_hidden(&ctx(), &slide, hidden).unwrap();
        let step =
            json!({ "op": "setSlideHidden", "target": { "slideId": slide }, "hidden": hidden });
        assert!(!batch(&session, json!([step])).unwrap().applied);
        assert_eq!(stored_version(&session), 2.5, "{file:?}");
        session.set_slide_hidden(&ctx(), &slide, !hidden).unwrap();
        assert_eq!(stored_version(&session), 2.6, "{file:?}");
    }
}

fn untracked(session: &DeckSession, step: Value) {
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": session.version(), "history": "none", "steps": [step],
    }))
    .unwrap();
    assert!(session.apply_edits(&request).unwrap().is_ok());
}

/// One step outside the undo history that groups the shapes of these names.
fn group_untracked(session: &DeckSession, wanted: &[&str]) {
    let shape_ids = ids(&shapes(session), wanted);
    untracked(
        session,
        json!({
            "op": "groupShapes", "target": { "slideId": slide_id(session, 0) }, "shapeIds": shape_ids,
        }),
    );
}

#[test]
fn a_copy_of_a_regrouped_shape_keeps_the_version_after_the_undo() {
    let bytes = deck_with(&(existing_group(PLAIN, "", ALPHA) + BETA + GAMMA), "");
    let session = open(&bytes);
    let slide = slide_id(&session, 0);
    let old = ids(&shapes(&session), &["Old group"]).remove(0);
    session.ungroup_shapes(&ctx(), &slide, &old).unwrap();
    let agent = EditCtx {
        origin: EditOrigin::Agent,
        author: "agent".to_owned(),
    };
    session.duplicate_slide(&agent, &slide, 1).unwrap();
    assert!(session.undo());
    assert_eq!(names(&shapes(&session))[0], "Old group");
    assert_eq!(stored_version(&session), 2.6);
    let state = session.encode_state_as_update_v1();
    let again = DeckSession::open_from_update_with_source(&state, &bytes, 73).unwrap();
    assert_eq!(again.snapshot().unwrap(), session.snapshot().unwrap());
}

#[test]
fn the_undo_of_one_of_two_groupings_made_at_once_leaves_a_readable_deck() {
    let source = deck();
    for first in [false, true] {
        let session = open(&source);
        let peer = DeckSession::open(&source, 72).unwrap();
        group(&session, &["Alpha", "Beta"]);
        group(&peer, &["Picture", "Gamma"]);
        sync(&session, &peer);
        let undoing = if first { &session } else { &peer };
        assert!(undoing.undo());
        sync(&session, &peer);
        for one in [&session, &peer] {
            assert_eq!(stored_version(one), 2.6);
            let state = one.encode_state_as_update_v1();
            let again = DeckSession::open_from_update_with_source(&state, &source, 73).unwrap();
            assert_eq!(again.save().unwrap(), one.save().unwrap());
        }
    }
}

#[test]
fn a_regrouping_outside_the_history_is_not_undone_in_part() {
    let far = r#"<a:xfrm><a:off x="1000000" y="0"/><a:ext cx="4000000" cy="4000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="4000000"/></a:xfrm>"#;
    let bytes = deck_with(
        &(existing_group(far, "", &format!("{ALPHA}{BETA}")) + GAMMA),
        "",
    );
    let session = open(&bytes);
    let slide = slide_id(&session, 0);
    let gamma = ids(&shapes(&session), &["Gamma"]).remove(0);
    session
        .set_shape_rotation(&ctx(), &slide, &gamma, 30.0)
        .unwrap();
    let old = ids(&shapes(&session), &["Old group"]).remove(0);
    session.ungroup_shapes(&ctx(), &slide, &old).unwrap();
    group_untracked(&session, &["Alpha", "Gamma"]);
    let grouped = shapes(&session);
    let saved = session.save().unwrap();
    assert!(session.undo());
    let place = |shapes: &[ShapeSnapshot]| {
        let group = shapes.iter().find(|shape| !shape.children.is_empty());
        let children = &group.unwrap().children;
        children.iter().map(frame).collect::<Vec<_>>()
    };
    assert_eq!(place(&shapes(&session)), place(&grouped));
    assert_eq!(names(&shapes(&session)), names(&grouped));
    assert!(!session.undo());
    assert!(session.redo());
    assert_eq!(session.save().unwrap(), saved);
}

/// A deck whose group is drawn 1,000,000 to the right of where its shapes say.
fn moved_group() -> Vec<u8> {
    let far = r#"<a:xfrm><a:off x="1000000" y="0"/><a:ext cx="4000000" cy="4000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="4000000"/></a:xfrm>"#;
    let group = existing_group(far, "", &format!("{ALPHA}{BETA}"));
    deck_with(&(group + GAMMA), "")
}

#[test]
fn a_regrouping_outside_the_history_drops_every_regrouping_before_it() {
    let bytes = moved_group();
    let agent = EditCtx {
        origin: EditOrigin::Agent,
        author: "agent".to_owned(),
    };
    for (batch, again, forked) in [
        (false, false, false),
        (true, false, false),
        (true, true, false),
        (false, false, true),
    ] {
        let session = open(&bytes);
        let slide = slide_id(&session, 0);
        let gamma = ids(&shapes(&session), &["Gamma"]).remove(0);
        session
            .set_shape_rotation(&ctx(), &slide, &gamma, 30.0)
            .unwrap();
        let old = ids(&shapes(&session), &["Old group"]).remove(0);
        session.ungroup_shapes(&ctx(), &slide, &old).unwrap();
        let made = group(&session, &["Alpha", "Beta"]);
        if again {
            assert!(session.undo() && session.undo());
            assert!(session.redo() && session.redo());
        }
        let session = if forked {
            session.fork().unwrap()
        } else {
            session
        };
        if batch {
            let target = json!({ "slideId": slide, "shapeId": made });
            untracked(&session, json!({ "op": "ungroupShapes", "target": target }));
        } else {
            session.ungroup_shapes(&agent, &slide, &made).unwrap();
        }
        let after = shapes(&session);
        assert_eq!(names(&after), ["Alpha", "Beta", "Gamma"]);
        assert!(session.undo());
        assert_eq!(
            shapes(&session)[2].rotation_deg,
            0.0,
            "the step on another shape is undone"
        );
        assert_eq!(shapes(&session)[..2], after[..2]);
        assert!(!session.undo());
        let saved = part(&session.save().unwrap(), SLIDE);
        for name in ["Alpha", "Beta", "Gamma"] {
            let shape = format!(r#"name="{name}""#);
            assert_eq!(saved.matches(&shape).count(), 1, "{name}: {saved}");
        }
        assert!(!saved.contains("Old group"), "{saved}");
        assert!(session.redo());
        assert_eq!(shapes(&session), after);
        assert!(!session.redo());
    }
}

#[test]
fn what_is_no_part_of_the_regrouping_is_still_undone() {
    // a shape of an ungrouped group, deleted after undo and redo, comes back
    let session = open(&moved_group());
    let slide = slide_id(&session, 0);
    let old = ids(&shapes(&session), &["Old group"]).remove(0);
    session.ungroup_shapes(&ctx(), &slide, &old).unwrap();
    assert!(session.undo() && session.redo());
    let alpha = shapes(&session)[0].clone();
    assert_eq!(alpha.name, "Alpha");
    session.remove_shape(&ctx(), &slide, &alpha.id).unwrap();
    group_untracked(&session, &["Beta", "Gamma"]);
    assert_eq!(shapes(&session).len(), 1);
    assert!(session.undo());
    let after = shapes(&session);
    let back = after.iter().find(|shape| shape.name == "Alpha").unwrap();
    assert_eq!(frame(back), frame(&alpha));
    assert!(!session.undo());

    // a grouping that was undone and given up has no say any more
    let session = open(&deck());
    group(&session, &["Alpha", "Beta"]);
    assert!(session.undo());
    group(&session, &["Alpha", "Picture"]);
    group_untracked(&session, &["Beta", "Gamma"]);
    assert_eq!(shapes(&session).len(), 2);
    assert!(session.undo());
    let after = shapes(&session);
    let single = after.iter().filter(|shape| shape.children.is_empty());
    assert_eq!(
        single.map(|shape| shape.name.as_str()).collect::<Vec<_>>(),
        ["Alpha", "Picture"]
    );
    assert_eq!(after.len(), 3);
    assert!(!session.undo());
}

#[test]
fn a_grouping_on_other_shapes_is_still_undone() {
    let alone = |session: &DeckSession| -> Vec<String> {
        let shapes = shapes(session);
        let single = shapes.iter().filter(|shape| shape.children.is_empty());
        single.map(|shape| shape.name.clone()).collect()
    };
    // made after the ungrouping that falls, on a shape it had let out
    let far = PLAIN.replacen("<a:off x=\"0\"", "<a:off x=\"1000000\"", 1);
    let old = existing_group(&far, "", &format!("{ALPHA}{BETA}"));
    let session = open(&deck_with(&(old + PICTURE + GAMMA), ""));
    let slide = slide_id(&session, 0);
    let old = ids(&shapes(&session), &["Old group"]).remove(0);
    session.ungroup_shapes(&ctx(), &slide, &old).unwrap();
    group(&session, &["Beta", "Gamma"]);
    group_untracked(&session, &["Alpha", "Picture"]);
    assert!(alone(&session).is_empty());
    assert!(session.undo());
    assert_eq!(alone(&session), ["Beta", "Gamma"]);
    assert!(!session.undo());

    // made before a grouping that was undone and falls
    let session = open(&deck());
    let first = group(&session, &["Alpha", "Beta"]);
    let picture = ids(&shapes(&session), &["Picture"]).remove(0);
    session
        .group_shapes(&ctx(), &slide_id(&session, 0), &[first, picture])
        .unwrap();
    assert!(session.undo());
    group_untracked(&session, &["Picture", "Gamma"]);
    assert!(alone(&session).is_empty());
    assert!(session.undo());
    assert_eq!(alone(&session), ["Alpha", "Beta"]);
    assert!(!session.undo());
}

#[test]
fn an_undone_ungrouping_is_not_redone_once_its_group_is_in_another() {
    let session = open(&moved_group());
    let slide = slide_id(&session, 0);
    let gamma = ids(&shapes(&session), &["Gamma"]).remove(0);
    let old = shapes(&session)[0].clone();
    let alpha = old.children[0].id.clone();
    let turn = |angle: f64| session.set_shape_rotation(&ctx(), &slide, &gamma, angle);
    turn(10.0).unwrap();
    session.ungroup_shapes(&ctx(), &slide, &old.id).unwrap();
    session
        .move_shape(&ctx(), &slide, &alpha, 9_000, 9_000)
        .unwrap();
    assert!(session.undo() && session.undo() && session.undo());
    group_untracked(&session, &["Old group", "Gamma"]);
    let grouped = |session: &DeckSession| shapes(session)[0].children.clone();
    let before = grouped(&session);
    // the turn came before the ungrouping and is redone, the move came after it and is not
    assert!(session.redo());
    assert!(!session.redo());
    let after = grouped(&session);
    assert_eq!(names(&after), ["Old group", "Gamma"]);
    assert_eq!(after[0], before[0]);
    assert_eq!(after[1].rotation_deg, 10.0);
}

#[test]
fn a_host_keeps_a_grouping_and_other_edits_in_one_undo_step() {
    let session = open(&deck());
    session.set_undo_capture_mode(UndoCaptureMode::Manual);
    let before = shapes(&session);
    let slide = slide_id(&session, 0);
    session.add_undo_barrier();
    let made = group(&session, &["Alpha", "Beta"]);
    session.move_shape(&ctx(), &slide, &made, 7, 7).unwrap();
    session.add_undo_barrier();
    assert!(session.undo());
    assert_eq!(shapes(&session), before);
    assert!(!session.undo());
    assert!(session.redo());
    group_untracked(&session, &["Picture", "Gamma"]);
    assert!(session.undo());
    let names = shapes(&session);
    assert!(names.iter().any(|shape| shape.name == "Alpha"));
}

#[test]
fn a_grouping_that_joins_a_step_of_the_host_is_noted_in_it() {
    let session = open(&deck());
    session.set_undo_capture_mode(UndoCaptureMode::Manual);
    let slide = slide_id(&session, 0);
    let gamma = ids(&shapes(&session), &["Gamma"]).remove(0);
    session.move_shape(&ctx(), &slide, &gamma, 7, 7).unwrap();
    let made = group(&session, &["Alpha", "Beta"]);
    let picture = ids(&shapes(&session), &["Picture"]).remove(0);
    let target = json!({ "slideId": slide });
    let step = json!({ "op": "groupShapes", "target": target, "shapeIds": [made, picture] });
    untracked(&session, step);
    let before = session.snapshot().unwrap();
    assert!(!session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn a_group_put_into_another_outside_the_history_stays_there() {
    let session = open(&deck());
    let made = group(&session, &["Alpha", "Beta"]);
    let slide = slide_id(&session, 0);
    let shape_ids = [made, ids(&shapes(&session), &["Gamma"]).remove(0)];
    untracked(
        &session,
        json!({ "op": "groupShapes", "target": { "slideId": slide }, "shapeIds": shape_ids }),
    );
    let before = session.snapshot().unwrap();
    assert!(!session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

fn propose(session: &DeckSession, edits: Value) -> String {
    let edits = serde_json::from_value(edits).unwrap();
    session
        .propose(ProposalRequest {
            agent_id: "agent".to_owned(),
            note: None,
            edits,
        })
        .unwrap()
        .id
}

#[test]
fn a_proposal_groups_new_and_old_shapes_once_accepted() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let before = session.snapshot().unwrap();
    let alpha = ids(&shapes(&session), &["Alpha"]).remove(0);
    let rect = json!({ "x": 0, "y": 0, "width": 100, "height": 100 });
    let id = propose(
        &session,
        json!([
            { "type": "addShape", "ref": "new", "slideId": slide, "draft": { "name": "New", "geometry": "rect", "rect": rect } },
            { "type": "groupShapes", "ref": "group", "slideId": slide, "shapeIds": [alpha, "@new"] },
            { "type": "setShapeRect", "slideId": slide, "shapeId": "@group", "rect": { "x": 0, "y": 0, "width": 6000000, "height": 4000000 } },
        ]),
    );
    assert_eq!(session.snapshot().unwrap(), before);
    let preview = session.preview_proposal(&id).unwrap();
    assert_eq!(
        preview.snapshot.slides[0]
            .shapes
            .last()
            .unwrap()
            .children
            .len(),
        2
    );
    session.preview_proposal_diff(&id).unwrap();
    session.accept_proposal(&id, false).unwrap();
    let made = shapes(&session).pop().unwrap();
    assert_eq!(names(&made.children), ["Alpha", "New"]);
    assert_eq!(frame(&made), [0, 0, 6_000_000, 4_000_000]);

    let id = propose(
        &session,
        json!([{ "type": "ungroupShapes", "slideId": slide, "shapeId": made.id }]),
    );
    let diff = session.preview_proposal_diff(&id).unwrap();
    assert!(
        diff.proposal
            .changes
            .iter()
            .any(|change| change.shape_id.as_ref() == Some(&alpha))
    );
    session.accept_proposal(&id, false).unwrap();
    assert_eq!(
        names(&shapes(&session)),
        ["Beta", "Picture", "Gamma", "Alpha", "New"]
    );
}

#[test]
fn a_proposal_is_stale_once_a_shape_it_groups_changed() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let pair = ids(&shapes(&session), &["Alpha", "Gamma"]);
    let id = propose(
        &session,
        json!([{ "type": "groupShapes", "slideId": slide, "shapeIds": pair }]),
    );
    session
        .set_shape_fill(&ctx(), &slide, &pair[1], Some("#123456"))
        .unwrap();
    assert!(session.accept_proposal(&id, false).is_err());
    assert_eq!(count(&shapes(&session), "Group 5"), 0);
}

#[test]
fn a_shape_with_a_version_for_older_programs_keeps_both() {
    let one = GAMMA.replace(r#"id="5" name="Gamma""#, r#"id="20" name="One""#);
    let two = GAMMA.replace(r#"id="5" name="Gamma""#, r#"id="21" name="Two""#);
    let wrapped = |choice: &str, fallback: &str| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let both = [one.as_str(), &two].concat();
    let source = deck_with(&(ALPHA.to_owned() + &wrapped(&both, &both)), "");
    let session = open(&source);
    let before = session.snapshot().unwrap();
    assert_eq!(names(&before.slides[0].shapes), ["Alpha", "One", "Two"]);
    group(&session, &["Alpha", "Two"]);
    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    let made = xml.split("<p:grpSp>").nth(1).unwrap();
    for branch in ["mc:Choice", "mc:Fallback"] {
        let branch = made.split(&format!("<{branch}")).nth(1).unwrap();
        assert!(branch.split_once('>').unwrap().1.starts_with(&two), "{xml}");
    }
    assert_eq!(xml.matches(&two).count(), 2);
    assert!(xml.contains(&wrapped(&one, &one)), "{xml}");
    assert_eq!(xml.matches(&one).count(), 2);
    let reopened = shapes(&open(&saved));
    assert_eq!(names(&reopened), ["One", "Group 4"]);
    assert_eq!(names(&reopened[1].children), ["Alpha", "Two"]);
    assert!(session.undo());
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
}

#[test]
fn an_ungrouped_shape_keeps_the_namespace_its_versions_require() {
    let p14 = r#"xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main""#;
    let one = GAMMA.replace(r#"id="5" name="Gamma""#, r#"id="20" name="One""#);
    let versions = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p14">{one}</mc:Choice><mc:Fallback>{one}</mc:Fallback></mc:AlternateContent>"#
    );
    let grouped = format!(
        r#"<p:grpSp {p14}><p:nvGrpSpPr><p:cNvPr id="30" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000000" cy="6000000"/><a:chOff x="0" y="0"/><a:chExt cx="9000000" cy="6000000"/></a:xfrm></p:grpSpPr>{versions}{ALPHA}</p:grpSp>"#
    );
    let session = open(&deck_with(&grouped, ""));
    let slide = slide_id(&session, 0);
    let outer = shapes(&session)[0].id.clone();
    session.ungroup_shapes(&ctx(), &slide, &outer).unwrap();
    let saved = session.save().unwrap();
    let xml = part(&saved, SLIDE);
    let wrapper = xml
        .split("<mc:AlternateContent")
        .nth(1)
        .and_then(|rest| rest.split_once("<mc:Fallback"))
        .unwrap()
        .0;
    assert!(wrapper.contains(p14), "{xml}");
    assert_eq!(xml.matches("xmlns:p14").count(), 1, "{xml}");
    assert_eq!(names(&shapes(&open(&saved))), ["One", "Alpha"]);
}

#[test]
fn turned_shapes_and_groups_keep_their_angle_through_grouping_and_ungrouping() {
    let source = deck();
    let session = open(&source);
    let slide = slide_id(&session, 0);
    let gamma = ids(&shapes(&session), &["Gamma"]).remove(0);
    session
        .set_shape_rotation(&ctx(), &slide, &gamma, 30.0)
        .unwrap();
    let made = group(&session, &["Alpha", "Gamma"]);
    session
        .set_shape_rotation(&ctx(), &slide, &made, 90.0)
        .unwrap();
    let find = |shapes: &[ShapeSnapshot], name: &str| {
        let shape = shapes.iter().find(|shape| shape.name == name).unwrap();
        (shape.rotation_deg, frame(shape))
    };
    let turned = shapes(&open(&session.save().unwrap()));
    let outer = turned
        .iter()
        .find(|shape| shape.kind == ShapeKind::Group)
        .unwrap();
    assert_eq!(outer.rotation_deg, 90.0);
    assert_eq!(find(&outer.children, "Alpha").0, 0.0);
    assert_eq!(find(&outer.children, "Gamma").0, 30.0);

    session.ungroup_shapes(&ctx(), &slide, &made).unwrap();
    let apart = shapes(&session);
    assert_eq!(find(&apart, "Alpha").0, 90.0);
    assert_eq!(find(&apart, "Gamma").0, 120.0);
    let reopened = shapes(&open(&session.save().unwrap()));
    for name in ["Alpha", "Gamma", "Beta"] {
        assert_eq!(find(&reopened, name), find(&apart, name), "{name}");
    }
    while session.undo() {}
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
}

#[test]
fn a_line_split_in_a_grouped_shape_is_saved_as_in_one_that_stands_alone() {
    let split = |session: &DeckSession, shape: &ShapeSnapshot| {
        let story = &shape.text_stories[0].id;
        session.insert_paragraph_break(&ctx(), story, 5).unwrap();
    };
    let text = |session: &DeckSession| {
        let xml = part(&session.save().unwrap(), SLIDE);
        let shape = xml.split(r#"name="Alpha""#).nth(1).unwrap();
        let body = shape.split("<p:txBody>").nth(1).unwrap();
        body.split("</p:txBody>").next().unwrap().to_owned()
    };
    let alone = open(&deck());
    split(&alone, &shapes(&alone)[0]);
    let lines = text(&alone);
    assert_eq!(lines.matches("<a:p>").count(), 2, "{lines}");
    assert!(lines.contains(r#"lang="en-US""#), "{lines}");

    let session = open(&deck());
    let id = group(&session, &["Alpha", "Beta"]);
    let shapes = shapes(&session);
    let group = shapes.iter().find(|shape| shape.id == id).unwrap();
    let alpha = group.children.iter().find(|shape| shape.name == "Alpha");
    split(&session, alpha.unwrap());
    assert_eq!(text(&session), lines);
    session
        .ungroup_shapes(&ctx(), &slide_id(&session, 0), &id)
        .unwrap();
    assert_eq!(text(&session), lines);
}

#[test]
fn one_edit_of_a_proposal_groups_and_ungroups_on_its_own() {
    let session = open(&deck());
    let before = shapes(&session);
    let slide = slide_id(&session, 0);
    let apply = |edit: Value| {
        let edit = serde_json::from_value(edit).unwrap();
        session.apply_proposal_edit(&edit).unwrap();
    };
    let shape_ids = ids(&before, &["Alpha", "Beta"]);
    apply(json!({ "type": "groupShapes", "slideId": slide, "shapeIds": shape_ids }));
    let grouped = shapes(&session);
    let made = grouped.iter().find(|shape| !shape.children.is_empty());
    let made = made.unwrap();
    assert_eq!(names(&made.children), ["Alpha", "Beta"]);
    apply(json!({ "type": "ungroupShapes", "slideId": slide, "shapeId": made.id }));
    let after = shapes(&session);
    assert_eq!(after.len(), before.len());
    for shape in &before {
        let same = after.iter().find(|one| one.id == shape.id).unwrap();
        assert_eq!(frame(same), frame(shape));
    }
}

#[test]
fn a_shape_of_a_group_shrunk_to_nothing_keeps_a_side() {
    let session = open(&deck());
    let slide = slide_id(&session, 0);
    let made = group(&session, &["Alpha", "Gamma"]);
    let thin = ShapeRect {
        x: 1_000_000,
        y: 1_000_000,
        width: 1,
        height: 3_500_000,
    };
    session.set_shape_rect(&ctx(), &slide, &made, thin).unwrap();
    session.ungroup_shapes(&ctx(), &slide, &made).unwrap();
    let after = shapes(&session);
    for name in ["Alpha", "Gamma"] {
        let shape = after.iter().find(|shape| shape.name == name).unwrap();
        assert_eq!(shape.width, 1, "{name}");
        assert!(shape.height > 1, "{name}");
    }
    let reopened = shapes(&open(&session.save().unwrap()));
    let frames = |shapes: &[ShapeSnapshot]| shapes.iter().map(frame).collect::<Vec<_>>();
    assert_eq!(frames(&reopened), frames(&after));
}
