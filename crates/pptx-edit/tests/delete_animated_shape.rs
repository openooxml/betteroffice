//! Deleting an animated shape, from the session to the saved `p:timing`.

use pptx_edit::{DeckSession, EditCtx};

const SOURCE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const SLIDE: &str = "ppt/slides/slide1.xml";
const COPY: &str = "ppt/slides/slide4.xml";

fn shape(id: u32) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="S{id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{id}00000" y="0"/><a:ext cx="90000" cy="90000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>"#
    )
}

fn group(id: u32, children: &str) -> String {
    format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="S{id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="90000"/><a:chOff x="0" y="0"/><a:chExt cx="900000" cy="90000"/></a:xfrm></p:grpSpPr>{children}</p:grpSp>"#
    )
}

fn effect(start: &str, target: u32, length: u32) -> String {
    format!(
        r#"<p:par><p:cTn id="{target}1" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{start}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="{target}2" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{target}3" dur="{length}"/><p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>"#
    )
}

fn on_click(target: u32) -> String {
    effect("clickEffect", target, 500)
}

fn with(target: u32) -> String {
    effect("withEffect", target, 500)
}

fn after(target: u32) -> String {
    effect("afterEffect", target, 500)
}

const INDEFINITE: &str = r#"<p:cond delay="indefinite"/>"#;
const AT_ONCE: &str = r#"<p:cond delay="0"/>"#;
const WITH_SLIDE: &str =
    r#"<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>"#;

/// Steps with their start, in ms after the click.
fn turn(id: u32, start: &str, steps: &[(u32, u32, String)]) -> String {
    let steps: String = steps
        .iter()
        .map(|(id, delay, effects)| format!(r#"<p:par><p:cTn id="{id}" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par>"#))
        .collect();
    format!(
        r#"<p:par><p:cTn id="{id}" fill="hold"><p:stCondLst>{start}</p:stCondLst><p:childTnLst>{steps}</p:childTnLst></p:cTn></p:par>"#
    )
}

fn main_sequence(turns: &str) -> String {
    format!(
        r#"<p:seq concurrent="1" nextAc="seek"><p:cTn dur="indefinite" id="2" nodeType="mainSeq"><p:childTnLst>{turns}</p:childTnLst></p:cTn><p:prevCondLst><p:cond delay="0" evt="onPrev"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond delay="0" evt="onNext"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"#
    )
}

fn triggered(id: u32, trigger: u32, turns: &str) -> String {
    let click = format!(
        r#"<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{trigger}"/></p:tgtEl></p:cond>"#
    );
    format!(
        r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="{id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst>{click}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>{turns}</p:childTnLst></p:cTn><p:nextCondLst>{click}</p:nextCondLst></p:seq>"#
    )
}

fn timing(sequences: &str, animated: &[u32]) -> String {
    let builds: String = animated
        .iter()
        .map(|id| format!(r#"<p:bldP spid="{id}" grpId="0" animBg="1"/>"#))
        .collect();
    format!(
        r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>{sequences}</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{builds}</p:bldLst></p:timing>"#
    )
}

fn part(bytes: &[u8], path: &str) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts.into_iter().find(|(name, _)| name == path).unwrap();
    String::from_utf8(xml).unwrap()
}

fn deck(shapes: &str, timing: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(SOURCE).unwrap();
    let slide = parts.iter_mut().find(|(name, _)| name == SLIDE).unwrap();
    slide.1 = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{timing}</p:sld>"#
    )
    .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(bytes: &[u8]) -> DeckSession {
    DeckSession::open(bytes, 71).unwrap()
}

fn delete(session: &DeckSession, slide: usize, id: u32) {
    let slide = session.snapshot().unwrap().slides.swap_remove(slide);
    let shape = slide.shapes.iter().find(|shape| shape.source_id == id);
    session
        .remove_shape(&EditCtx::local("test"), &slide.id, &shape.unwrap().id)
        .unwrap();
}

fn timing_of(xml: &str) -> &str {
    let start = xml.find("</p:clrMapOvr>").unwrap() + "</p:clrMapOvr>".len();
    xml[start..].strip_suffix("</p:sld>").unwrap()
}

/// The tags of `xml` with their attributes sorted.
fn tags(xml: &str) -> Vec<String> {
    let tag = |tag: &str| {
        let mut words: Vec<&str> = tag.trim_end_matches('/').split(' ').collect();
        words.sort_unstable();
        words.join(" ")
    };
    xml.split(['<', '>']).map(tag).collect()
}

/// Deletes `gone` from a slide with the shapes 3 to 7 and compares its timing.
fn check(gone: &[u32], before: &str, expected: &str) {
    let shapes: String = (3..8).map(shape).collect();
    let source = deck(&shapes, before);
    let session = open(&source);
    for id in gone {
        delete(&session, 0, *id);
    }
    let xml = part(&session.save().unwrap(), SLIDE);
    assert_eq!(tags(timing_of(&xml)), tags(expected));
    if before == expected {
        assert_eq!(timing_of(&xml), expected);
    }
    assert!(session.undo());
    while session.undo() {}
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
}

#[test]
fn a_parallel_container_keeps_the_other_effect() {
    let parallel = |effects: String, animated: &[u32]| {
        let nested = format!(
            r#"<p:par><p:cTn id="22"><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par>"#
        );
        let own = turn(20, INDEFINITE, &[(21, 100, nested)]);
        timing(&main_sequence(&own), animated)
    };
    let source = parallel(on_click(4) + &with(3), &[3, 4]);
    check(&[3], &source, &parallel(on_click(4), &[4]));
}

#[test]
fn a_build_list_without_time_nodes_keeps_the_other_builds() {
    let builds = |items: &str| format!("<p:timing><p:bldLst>{items}</p:bldLst></p:timing>");
    let gone = r#"<p:bldP spid="3" grpId="0"/>"#;
    let kept = r#"<p:bldP spid="4" grpId="0"/>"#;
    check(&[3], &builds(&format!("{gone}{kept}")), &builds(kept));
}

#[test]
fn many_deleted_clicks_join_the_same_group_in_order() {
    let mut steps = vec![(21, 0, on_click(5))];
    let mut turns = turn(20, INDEFINITE, &steps);
    for i in 1..=300 {
        let id = 100 + 3 * i;
        turns += &turn(
            id,
            INDEFINITE,
            &[(id + 1, 0, on_click(3)), (id + 2, 500, after(4))],
        );
        steps.push((id + 2, 500 * i, after(4)));
    }
    let source = timing(&main_sequence(&turns), &[3, 4, 5]);
    let expected = timing(&main_sequence(&turn(20, INDEFINITE, &steps)), &[4, 5]);
    check(&[3], &source, &expected);
}

#[test]
fn effects_after_a_deleted_one_join_the_click_before() {
    let first = |more: &str| on_click(3) + more;
    let source = timing(
        &main_sequence(
            &(turn(20, INDEFINITE, &[(21, 0, first(""))])
                + &turn(
                    22,
                    INDEFINITE,
                    &[
                        (23, 0, on_click(4) + &with(5)),
                        (24, 500, after(6)),
                        (25, 1000, after(7)),
                    ],
                )),
        ),
        &[3, 4, 5, 6, 7],
    );
    let expected = timing(
        &main_sequence(&turn(
            20,
            INDEFINITE,
            &[
                (21, 0, first(&with(5))),
                (24, 500, after(6)),
                (25, 1000, after(7)),
            ],
        )),
        &[3, 5, 6, 7],
    );
    check(&[4], &source, &expected);
}

#[test]
fn effects_after_the_first_click_start_with_the_slide() {
    let next = turn(24, INDEFINITE, &[(25, 0, on_click(6))]);
    let source = timing(
        &main_sequence(
            &(turn(
                20,
                INDEFINITE,
                &[(21, 0, on_click(3) + &with(4)), (22, 500, after(5))],
            ) + &next),
        ),
        &[3, 4, 5, 6],
    );
    let both = turn(20, WITH_SLIDE, &[(21, 0, with(4)), (22, 500, after(5))]);
    check(
        &[3],
        &source,
        &timing(&main_sequence(&(both + &next)), &[4, 5, 6]),
    );
    let one = turn(20, WITH_SLIDE, &[(22, 0, after(5))]);
    check(
        &[3, 4],
        &source,
        &timing(&main_sequence(&(one + &next)), &[5, 6]),
    );
}

#[test]
fn later_steps_do_not_wait_for_a_deleted_effect() {
    let slow = |start: &str, id: u32| effect(start, id, 2000);
    let source = timing(
        &main_sequence(&turn(
            20,
            INDEFINITE,
            &[
                (21, 0, on_click(3)),
                (22, 500, slow("afterEffect", 4) + &with(5)),
                (23, 2500, after(6)),
            ],
        )),
        &[3, 4, 5, 6],
    );
    let expected = timing(
        &main_sequence(&turn(
            20,
            INDEFINITE,
            &[(21, 0, on_click(3) + &with(5)), (23, 500, after(6))],
        )),
        &[3, 5, 6],
    );
    check(&[4], &source, &expected);
}

#[test]
fn effects_of_a_deleted_trigger_move_to_the_main_sequence() {
    let own = turn(20, INDEFINITE, &[(21, 0, on_click(4))]);
    let moved = |start: &str| {
        turn(
            31,
            start,
            &[(32, 0, on_click(5) + &with(6)), (33, 500, after(7))],
        )
    };
    let source = timing(
        &(main_sequence(&own) + &triggered(30, 3, &moved(AT_ONCE))),
        &[4, 5, 6, 7],
    );
    let expected = timing(&main_sequence(&(own + &moved(INDEFINITE))), &[4, 5, 6, 7]);
    check(&[3], &source, &expected);

    let alone = timing(&triggered(2, 3, &moved(AT_ONCE)), &[5, 6, 7]);
    let expected = timing(&main_sequence(&moved(INDEFINITE)), &[5, 6, 7]);
    check(&[3], &alone, &expected);
}

#[test]
fn a_deleted_trigger_leaves_its_local_prefix_bound() {
    let local = |xml: String| {
        let ns = r#"xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/main""#;
        xml.replace("p:", "q:").replacen('>', &format!(" {ns}>"), 1)
    };
    let own = turn(20, AT_ONCE, &[(21, 0, on_click(3) + &with(4))]);
    let source = timing(&local(triggered(2, 3, &own)), &[3, 4]);
    let moved = local(turn(20, WITH_SLIDE, &[(21, 0, with(4))]));
    check(&[3], &source, &timing(&main_sequence(&moved), &[4]));
}

#[test]
fn a_formatted_trigger_moves_its_effects_too() {
    let spaced = |xml: String| xml.replace("<p:par><p:cTn id=\"3", "\n  <p:par><p:cTn id=\"3");
    let turns = |start: &str| {
        turn(31, start, &[(32, 0, on_click(5))])
            + &turn(33, INDEFINITE, &[(34, 0, on_click(6) + &with(7))])
    };
    let source = spaced(timing(&triggered(2, 3, &turns(AT_ONCE)), &[5, 6, 7]));
    let session = open(&deck(&(3..8).map(shape).collect::<String>(), &source));
    delete(&session, 0, 3);
    let xml = part(&session.save().unwrap(), SLIDE);
    let written = timing_of(&xml).replace("\n  ", "");
    let expected = timing(&main_sequence(&turns(INDEFINITE)), &[5, 6, 7]);
    assert_eq!(tags(&written), tags(&expected));
}

/// As PowerPoint does it: a step keeps its wait while the effect that opens it stays and
/// nothing joins it.
#[test]
fn the_first_step_waits_while_its_starting_effect_survives() {
    let own = |start: u32, effects: String, more: &[(u32, u32, String)]| {
        let mut steps = vec![(21, start, effects)];
        steps.extend_from_slice(more);
        turn(20, INDEFINITE, &steps)
    };
    let main = |turns: &str, left: &[u32]| timing(&main_sequence(turns), left);
    let next = |start: u32| {
        turn(
            22,
            INDEFINITE,
            &[
                (23, start, on_click(5) + &with(6)),
                (24, start + 500, after(7)),
            ],
        )
    };
    let first = |start: u32| own(start, on_click(3) + &with(4), &[]);
    let source = main(&(first(1000) + &next(1000)), &[3, 4, 5, 6, 7]);
    check(
        &[4],
        &source,
        &main(&(own(1000, on_click(3), &[]) + &next(1000)), &[3, 5, 6, 7]),
    );
    check(
        &[7],
        &source,
        &main(
            &(first(1000) + &turn(22, INDEFINITE, &[(23, 1000, on_click(5) + &with(6))])),
            &[3, 4, 5, 6],
        ),
    );
    let opened = turn(20, WITH_SLIDE, &[(21, 0, with(4))]);
    check(&[3], &source, &main(&(opened + &next(1000)), &[4, 5, 6, 7]));
    let joined = on_click(3) + &with(4) + &with(6);
    check(
        &[5],
        &source,
        &main(&own(0, joined, &[(24, 500, after(7))]), &[3, 4, 6, 7]),
    );
    check(
        &[5, 6],
        &source,
        &main(
            &own(1000, on_click(3) + &with(4), &[(24, 1500, after(7))]),
            &[3, 4, 7],
        ),
    );
}

#[test]
fn effects_that_start_another_way_do_not_wait() {
    let turns = |first: &str, one: u32, two: u32| {
        turn(
            31,
            first,
            &[(32, one, on_click(4)), (33, one + 500, after(5))],
        ) + &turn(34, INDEFINITE, &[(35, two, on_click(6))])
    };
    let source = timing(&triggered(2, 3, &turns(AT_ONCE, 1000, 1500)), &[4, 5, 6]);
    let moved = timing(&main_sequence(&turns(INDEFINITE, 0, 0)), &[4, 5, 6]);
    check(&[3], &source, &moved);
    let left = turn(34, AT_ONCE, &[(35, 0, on_click(6))]);
    check(&[4, 5], &source, &timing(&triggered(2, 3, &left), &[6]));
}

#[test]
fn a_trigger_keeps_starting_what_is_left() {
    let source = timing(
        &triggered(
            30,
            3,
            &(turn(31, AT_ONCE, &[(32, 0, on_click(4))])
                + &turn(33, INDEFINITE, &[(34, 0, on_click(5))])),
        ),
        &[4, 5],
    );
    let left = turn(33, AT_ONCE, &[(34, 0, on_click(5))]);
    check(&[4], &source, &timing(&triggered(30, 3, &left), &[5]));
    check(&[4, 5], &source, "");
}

#[test]
fn a_group_takes_its_animations_with_it() {
    let kept = turn(22, INDEFINITE, &[(23, 0, on_click(6))]);
    let source = deck(
        &(group(3, &(shape(4) + &shape(5))) + &shape(6)),
        &timing(
            &main_sequence(&(turn(20, INDEFINITE, &[(21, 0, on_click(3) + &with(4))]) + &kept)),
            &[4, 6],
        ),
    );
    let session = open(&source);
    delete(&session, 0, 3);
    let xml = part(&session.save().unwrap(), SLIDE);
    assert_eq!(timing_of(&xml), timing(&main_sequence(&kept), &[6]));
}

#[test]
fn a_duplicated_slide_has_its_own_animations() {
    let kept = turn(22, INDEFINITE, &[(23, 0, on_click(4))]);
    let source = deck(
        &(shape(3) + &shape(4)),
        &timing(
            &main_sequence(&(turn(20, INDEFINITE, &[(21, 0, on_click(3))]) + &kept)),
            &[3, 4],
        ),
    );
    let left = timing(&main_sequence(&kept), &[4]);
    for (deleted_from, original_changes) in [(0, true), (1, false)] {
        let session = open(&source);
        let slide = session.snapshot().unwrap().slides.swap_remove(0);
        session
            .duplicate_slide(&EditCtx::local("test"), &slide.id, 1)
            .unwrap();
        delete(&session, deleted_from, 3);
        let saved = session.save().unwrap();
        let (changed, other) = if original_changes {
            (SLIDE, COPY)
        } else {
            (COPY, SLIDE)
        };
        let same = |xml: &str| xml.matches("spid=").count();
        assert_eq!(same(&part(&saved, changed)), same(&left));
        assert!(!part(&saved, changed).contains(r#"spid="3""#));
        assert_eq!(same(&part(&saved, other)), same(&part(&source, SLIDE)));
        if !original_changes {
            assert_eq!(part(&saved, SLIDE), part(&source, SLIDE));
        }
    }
}

#[test]
fn deleting_a_still_shape_leaves_the_timing_alone() {
    let old = r#"<p:timing>
  <p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst/></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>
</p:timing>"#;
    check(&[3], old, old);
    let animated = timing(
        &main_sequence(&turn(20, INDEFINITE, &[(21, 0, on_click(4))])),
        &[4],
    );
    check(&[3], &animated, &animated);
}

#[test]
fn timing_nested_another_way_only_loses_the_shape() {
    let loose = |effects: &str| {
        format!(
            r#"<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:excl><p:cTn id="2"><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:excl></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"#
        )
    };
    check(&[3], &loose(&(on_click(3) + &after(4))), &loose(&after(4)));
    check(&[3], &loose(&on_click(3)), "");
}

#[test]
fn an_animated_shape_with_a_line_loses_both_and_undo_restores_them() {
    let line = |start: &str| {
        format!(
            r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="S5"/><p:cNvCxnSpPr>{start}<a:endCxn id="4" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="390000" y="45000"/><a:ext cx="10000" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#
        )
    };
    let kept = turn(20, INDEFINITE, &[(21, 0, on_click(4) + &with(5))]);
    let gone = turn(22, INDEFINITE, &[(23, 0, on_click(3))]);
    let before = timing(&main_sequence(&(kept.clone() + &gone)), &[3, 4]);
    let shapes = shape(3) + &shape(4) + &line(r#"<a:stCxn id="3" idx="3"/>"#);
    let source = deck(&shapes, &before);
    let session = open(&source);
    delete(&session, 0, 3);
    let xml = part(&session.save().unwrap(), SLIDE);
    assert!(xml.contains(&(shape(4) + &line(""))));
    let expected = timing(&main_sequence(&kept), &[4]);
    assert_eq!(tags(timing_of(&xml)), tags(&expected));
    assert!(session.undo());
    assert_eq!(part(&session.save().unwrap(), SLIDE), part(&source, SLIDE));
}
