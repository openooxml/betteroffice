use betteroffice_agents::pptx::{Proposal, ProposalEdit, ProposalStatus, ProposeRequest};
use betteroffice_agents::{PptxAgentPresentation, open_pptx};
use betteroffice_pptx::EditCtx;
use serde_json::json;

fn deck() -> PptxAgentPresentation {
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let ns = format!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{rel}""#
    );
    let slide = format!(
        r#"<p:sld {ns}><p:cSld><p:spTree>
        <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
        <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="800000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old</a:t></a:r></a:p></p:txBody></p:sp>
        </p:spTree></p:cSld></p:sld>"#
    );
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#
            ),
        ),
        (
            "ppt/presentation.xml",
            format!(
                r#"<p:presentation {ns}><p:sldIdLst><p:sldId id="256" r:id="a"/><p:sldId id="257" r:id="b"/></p:sldIdLst><p:sldSz cx="6096000" cy="3429000"/></p:presentation>"#
            ),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="a" Type="{rel}/slide" Target="slides/slide1.xml"/><Relationship Id="b" Type="{rel}/slide" Target="slides/slide2.xml"/></Relationships>"#
            ),
        ),
        ("ppt/slides/slide1.xml", slide.clone()),
        ("ppt/slides/slide2.xml", slide),
    ]
    .into_iter()
    .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
    .collect::<Vec<_>>();
    open_pptx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn parts(bytes: &[u8]) -> Vec<String> {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    parts.into_iter().map(|(path, _)| path).collect()
}

fn story(deck: &PptxAgentPresentation, index: usize) -> String {
    let snapshot = deck.presentation().snapshot().unwrap();
    snapshot.slides[index].shapes[0].text_stories[0].id.clone()
}

fn replace(story_id: String) -> ProposeRequest {
    ProposeRequest {
        author: "Agent".into(),
        note: None,
        edits: vec![ProposalEdit::ReplaceText {
            story_id,
            start: 0,
            end: 3,
            text: "New".into(),
            style: None,
        }],
    }
}

fn insert(deck: &PptxAgentPresentation, index: usize) {
    deck.presentation()
        .insert_text(
            &EditCtx::local("Editor"),
            &story(deck, index),
            0,
            "!",
            &Default::default(),
        )
        .unwrap();
}

#[test]
fn export_is_the_accepted_file_and_leaves_history_and_proposals_intact() {
    let mut deck = deck();
    let target = story(&deck, 0);
    let request = replace(target.clone());
    let wire = json!({
        "author": "Agent", "edits": [{
            "type": "replaceText", "storyId": target, "start": 0, "end": 3,
            "text": "New", "style": null
        }]
    });
    assert_eq!(serde_json::to_value(&request).unwrap(), wire);
    let before = deck.export(None).unwrap();
    let version = deck.presentation().version().to_string();
    let p = deck.propose(serde_json::from_value(wire).unwrap()).unwrap();
    assert_eq!(deck.export(None).unwrap(), before);
    let wire = json!({
        "id": "proposal1", "author": "Agent", "note": "", "status": "pending",
        "version": version, "stale": false, "staleRefs": [], "changes": [{
            "ref": "slide:0:256:shape:0", "slide": 1, "slideId": "slide:0:256",
            "oldText": "Old", "newText": "New", "story": "", "start": 0
        }]
    });
    assert_eq!(serde_json::to_value(&p).unwrap(), wire);
    assert_eq!(serde_json::from_value::<Proposal>(wire).unwrap(), p);
    insert(&deck, 1);
    let other = deck.propose(replace(story(&deck, 1))).unwrap();
    let current = deck.export(None).unwrap();
    let pending = deck.presentation().proposals().unwrap();
    let bytes = deck.export(Some(&p.id)).unwrap();
    assert_eq!(deck.export(None).unwrap(), current);
    assert_eq!(deck.presentation().proposals().unwrap(), pending);
    assert!(deck.presentation().can_undo());
    assert!(!deck.presentation().can_redo());
    assert_eq!(deck.review(&p.id).unwrap(), p);
    let accepted = deck.accept(&p.id).unwrap();
    assert_eq!(
        serde_json::to_value(&accepted).unwrap(),
        json!({
            "id": "proposal1", "status": "accepted", "changes": 1, "receipt": {
                "applied": true, "changedSlides": 1,
                "version": deck.presentation().version().to_string()
            }
        })
    );
    assert_eq!(deck.export(None).unwrap(), bytes);
    assert_eq!(deck.review(&p.id).unwrap().status, ProposalStatus::Accepted);
    assert_eq!(deck.reject(&p.id).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(deck.review(&other.id).unwrap(), other);
}

#[test]
fn a_new_shape_and_slide_export_as_accepted() {
    let mut deck = deck();
    let request = json!({ "author": "Agent", "edits": [
        { "type": "addTextBox", "slideId": "slide:0:256", "draft": {
            "name": "Note", "text": "Hi", "style": {},
            "rect": { "x": 0, "y": 0, "width": 1_000_000, "height": 500_000 }
        } },
        { "type": "duplicateSlide", "slideId": "slide:1:257" }
    ] });
    let request = serde_json::from_value(request).unwrap();
    let id = deck.propose(request).unwrap().id;
    let bytes = deck.export(Some(&id)).unwrap();
    deck.accept(&id).unwrap();
    let snapshot = deck.presentation().snapshot().unwrap();
    assert_eq!(snapshot.slides.len(), 3);
    assert_eq!(snapshot.slides[0].shapes.len(), 2);
    assert_eq!(deck.export(None).unwrap(), bytes);
}

#[test]
fn a_new_picture_exports_with_the_media_of_an_opened_file() {
    let source = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
    let mut deck = open_pptx(source).unwrap();
    let slide = deck.presentation().slide_ids().unwrap().remove(0);
    let picture = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";
    let request = json!({ "author": "Agent", "edits": [{
        "type": "addPicture", "slideId": slide, "draft": {
            "name": "Dot", "contentType": "image/png", "mediaBase64": picture,
            "rect": { "x": 0, "y": 0, "width": 500_000, "height": 500_000 }
        }
    }] });
    let before = parts(&deck.export(None).unwrap());
    let request = serde_json::from_value(request).unwrap();
    let id = deck.propose(request).unwrap().id;
    let bytes = deck.export(Some(&id)).unwrap();
    let after = parts(&bytes);
    assert!(before.iter().all(|path| after.contains(path)));
    assert_eq!(after.len(), before.len() + 1);
    deck.accept(&id).unwrap();
    assert_eq!(deck.export(None).unwrap(), bytes);
}

#[test]
fn a_review_names_the_shape_that_accepting_creates() {
    let mut deck = deck();
    let mut add = |name: &str| {
        let request = json!({ "author": "Agent", "edits": [{
            "type": "addTextBox", "slideId": "slide:0:256", "draft": {
                "name": name, "text": name, "style": {},
                "rect": { "x": 0, "y": 0, "width": 1_000_000, "height": 500_000 }
            }
        }] });
        let request = serde_json::from_value(request).unwrap();
        deck.propose(request).unwrap().id
    };
    let (first, second) = (add("A"), add("B"));
    deck.accept(&first).unwrap();
    let reviewed = deck.review(&second).unwrap().changes;
    deck.accept(&second).unwrap();
    assert_eq!(deck.review(&second).unwrap().changes, reviewed);
    let snapshot = deck.presentation().snapshot().unwrap();
    let shapes = &snapshot.slides[0].shapes;
    let created = shapes
        .iter()
        .find(|shape| shape.id == reviewed[0].reference);
    assert_eq!(created.unwrap().name, "B");
}

#[test]
fn an_outcome_nobody_saw_is_refused_once() {
    let mut deck = deck();
    let request = json!({ "author": "Agent", "edits": [
        { "type": "moveSlide", "slideId": "slide:1:257", "afterSlideId": "slide:0:256" }
    ] });
    let request = serde_json::from_value(request).unwrap();
    let id = deck.propose(request).unwrap().id;
    let moved = ["slide:1:257", "slide:0:256"];
    deck.presentation()
        .move_slide(&EditCtx::local("Editor"), moved[0], 0)
        .unwrap();
    assert_eq!(deck.accept(&id).unwrap_err().code, "STALE_TARGET");
    assert_eq!(deck.presentation().slide_ids().unwrap(), moved);
    assert!(!deck.review(&id).unwrap().changes.is_empty());
    deck.accept(&id).unwrap();
    assert_ne!(deck.presentation().slide_ids().unwrap(), moved);
}

#[test]
fn hiding_a_slide_is_accepted_after_an_edit_of_its_notes() {
    let mut deck = deck();
    let slide = deck.presentation().snapshot().unwrap().slides[0].id.clone();
    let hide = ProposalEdit::SetSlideHidden {
        slide_id: slide.clone(),
        hidden: true,
    };
    let id = deck
        .propose(ProposeRequest {
            author: "reviewer".into(),
            note: None,
            edits: vec![hide],
        })
        .unwrap()
        .id;
    deck.presentation()
        .set_slide_notes(&EditCtx::local("test"), &slide, "Typed meanwhile")
        .unwrap();
    deck.accept(&id).unwrap();
    let hidden = &deck.presentation().snapshot().unwrap().slides[0];
    assert_eq!(
        (hidden.hidden, hidden.notes.as_str()),
        (Some(true), "Typed meanwhile")
    );
}

#[test]
fn moving_another_slide_than_shown_is_refused_once() {
    let mut deck = deck();
    let copy = json!({ "type": "duplicateSlide", "slideId": "slide:0:256" });
    let request = json!({ "author": "Agent", "edits": [copy, copy] });
    let id = deck
        .propose(serde_json::from_value(request).unwrap())
        .unwrap()
        .id;
    deck.accept(&id).unwrap();
    let ids = deck.presentation().slide_ids().unwrap();
    let request = json!({ "author": "Agent", "edits": [
        { "type": "moveSlide", "slideId": ids[0], "afterSlideId": null },
        { "type": "moveSlide", "slideId": ids[2], "afterSlideId": ids[0] }
    ] });
    let id = deck
        .propose(serde_json::from_value(request).unwrap())
        .unwrap()
        .id;
    for (slide, to) in [(3, 0), (2, 1), (1, 2)] {
        deck.presentation()
            .move_slide(&EditCtx::local("Editor"), &ids[slide], to)
            .unwrap();
    }
    let live = [&ids[3], &ids[2], &ids[1], &ids[0]].map(Clone::clone);
    assert_eq!(deck.presentation().slide_ids().unwrap(), live);
    assert_eq!(deck.accept(&id).unwrap_err().code, "STALE_TARGET");
    assert_eq!(deck.presentation().slide_ids().unwrap(), live);
    deck.accept(&id).unwrap();
}

#[test]
fn a_change_of_the_whole_slide_names_its_slide() {
    let mut deck = deck();
    let request = json!({ "author": "Agent", "edits": [
        { "type": "setSlideNotes", "slideId": "slide:1:257", "text": "Say hello" }
    ] });
    let proposal = deck
        .propose(serde_json::from_value(request).unwrap())
        .unwrap();
    assert_eq!(proposal.changes[0].slide_id, "slide:1:257");
    assert_eq!(proposal.changes[0].slide, 2);
}

#[test]
fn a_replaced_presentation_does_not_hand_its_proposals_to_older_ids() {
    let mut deck = deck();
    let old = deck.propose(replace(story(&deck, 0))).unwrap().id;
    let bytes = deck.export(None).unwrap();
    *deck.presentation_mut() = betteroffice_pptx::Presentation::open(&bytes).unwrap();
    let new = deck.propose(replace(story(&deck, 1))).unwrap();
    assert_eq!(deck.presentation().proposals().unwrap().len(), 1);
    assert_eq!(deck.review(&old).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(deck.accept(&old).unwrap_err().code, "PROPOSAL_CLOSED");
    deck.discard(&old).unwrap();
    assert_eq!(deck.review(&new.id).unwrap(), new);
    deck.accept(&new.id).unwrap();
}

#[test]
fn a_deleted_slide_keeps_its_place_in_the_current_deck() {
    let mut deck = deck();
    let request = ProposeRequest {
        author: "Agent".into(),
        note: Some("Shorten".into()),
        edits: vec![ProposalEdit::DeleteSlide {
            slide_id: "slide:1:257".into(),
        }],
    };
    let proposal = deck.propose(request).unwrap();
    let wire = serde_json::to_value(&proposal).unwrap();
    assert_eq!(
        wire["changes"],
        json!([{
            "ref": "slide:1:257", "kind": "deleted", "slideId": "slide:1:257",
            "slide": 2, "story": "", "start": 0, "oldText": "", "newText": "",
            "beforeIndex": 1, "afterIndex": null
        }])
    );
    assert_eq!(serde_json::from_value::<Proposal>(wire).unwrap(), proposal);
}

#[test]
fn stale_targets_name_only_the_changed_shape() {
    let mut deck = deck();
    let p = deck.propose(replace(story(&deck, 0))).unwrap();
    insert(&deck, 1);
    assert!(deck.list_proposals().unwrap()[0].stale_refs.is_empty());
    insert(&deck, 0);
    let refs = vec![p.changes[0].reference.clone()];
    assert_eq!(deck.review(&p.id).unwrap().stale_refs, refs);
    assert_eq!(deck.list_proposals().unwrap()[0].stale_refs, refs);
    assert!(deck.review(&p.id).unwrap().stale);
    assert!(deck.list_proposals().unwrap()[0].stale);
    for failure in [
        deck.export(Some(&p.id)).unwrap_err(),
        deck.accept(&p.id).unwrap_err(),
    ] {
        assert_eq!(failure.code, "STALE_TARGET");
        assert_eq!(failure.details, Some(json!({ "refs": refs })));
    }
}

#[test]
fn refusals_and_external_closure() {
    let mut deck = deck();
    let error = deck.propose(replace("missing".into())).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_STORY");
    assert!(deck.list_proposals().unwrap().is_empty());
    assert!(deck.presentation().proposals().unwrap().is_empty());
    let id = deck.propose(replace(story(&deck, 0))).unwrap().id;
    assert_eq!(id, "proposal1");
    let engine = deck.presentation().proposals().unwrap().remove(0);
    assert!(deck.presentation().reject_proposal(&engine.id));
    assert_eq!(deck.review(&id).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(deck.export(Some(&id)).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(deck.accept(&id).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(deck.reject(&id).unwrap_err().code, "PROPOSAL_CLOSED");
    deck.discard(&id).unwrap();
}

#[test]
fn evict_only_the_oldest_closed_proposal() {
    let mut deck = deck();
    let request = replace(story(&deck, 0));
    for _ in 0..64 {
        deck.propose(request.clone()).unwrap();
    }
    let error = deck.propose(request.clone()).unwrap_err();
    assert_eq!(error.code, "PROPOSAL_LIMIT");
    for id in ["proposal3", "proposal2"] {
        assert_eq!(deck.reject(id).unwrap().status, ProposalStatus::Rejected);
        assert_eq!(deck.accept(id).unwrap_err().code, "PROPOSAL_CLOSED");
        assert_eq!(deck.export(Some(id)).unwrap_err().code, "PROPOSAL_CLOSED");
    }
    assert_eq!(deck.propose(request).unwrap().id, "proposal65");
    let evicted = deck.review("proposal2").unwrap_err();
    assert_eq!(evicted.code, "UNKNOWN_PROPOSAL");
    let closed = deck.review("proposal3").unwrap();
    assert_eq!(closed.status, ProposalStatus::Rejected);
    deck.discard(&closed.id).unwrap();
    deck.discard("proposal1").unwrap();
    assert_eq!(deck.presentation().proposals().unwrap().len(), 62);
}
