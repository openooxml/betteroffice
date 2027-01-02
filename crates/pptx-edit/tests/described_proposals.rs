//! The Hyperfly descriptions of a proposal beside serde say the same as its JSON.

use pptx_edit::{
    Proposal, ProposalAcceptance, ProposalChange, ProposalEdit, ProposalPreview, ProposalRequest,
    ProposalStripEntry,
};
use serde_json::{Value, json};

#[path = "../../pptx-parse/tests/support/described.rs"]
mod described;

use described::{each, sent};

fn with(mut base: Value, rest: Value) -> Value {
    let rest = rest.as_object().unwrap().clone();
    base.as_object_mut().unwrap().extend(rest);
    base
}

fn rect() -> Value {
    json!({"x": -1, "y": 2, "width": 914_400, "height": 9_007_199_254_740_991_i64})
}

fn style() -> Value {
    json!({"bold": null, "italic": true, "fontSizePt": 0.1, "color": null, "fontFamily": "Arial",
        "underline": null})
}

fn edits() -> Vec<Value> {
    let on_shape = |kind: &str, rest: Value| {
        with(json!({"type": kind, "slideId": "s1", "shapeId": "a"}), rest)
    };
    let in_story = |kind: &str, rest: Value| {
        let story = json!({"type": kind, "storyId": "t", "start": 0, "end": 4_294_967_295_u32});
        with(story, rest)
    };
    let shape = json!({"name": "Kopf", "rect": rect(), "text": "שלום 🙂", "style": style()});
    let line = json!({"name": "Line", "from": {"x": 0, "y": -5}, "to": {"x": 1, "y": 2},
        "fromSide": "right", "toSide": "left", "adjustValues": {"adj1": 0.1}});
    let picture = json!({"name": "Bild", "rect": rect(), "contentType": "image/png",
        "mediaBase64": "iVBORw0KGgo="});
    let table = json!({"name": "Table", "rect": rect(), "rows": 2, "columns": 1,
        "cells": [["a"], []]});
    let preset = json!({"name": "", "geometry": "ellipse", "rect": rect(), "fill": null,
        "style": style(), "textAnchor": "ctr"});
    let paragraph = json!({"alignment": null, "bullet": false, "runs": [
        {"text": "a", "style": style()}]});
    let fill = json!({"type": "solid", "color": {"rgb": "C00000"}});
    let transition = json!({"effect": {"type": "push", "direction": "up"}, "durationMs": 0,
        "advanceOnClick": true});
    vec![
        json!({"type": "addTextBox", "ref": "new", "slideId": "s1", "draft": shape}),
        json!({"type": "addTextBox", "slideId": "s1", "draft": shape}),
        json!({"type": "addShape", "ref": "new", "slideId": "s1", "draft": preset}),
        json!({"type": "addLine", "slideId": "s1", "draft": line}),
        json!({"type": "addPicture", "ref": "new", "slideId": "s1", "draft": picture}),
        json!({"type": "addTable", "slideId": "s1", "draft": table}),
        on_shape("removeShape", json!({})),
        on_shape("reorderShape", json!({"to": "backward"})),
        json!({"type": "groupShapes", "slideId": "s1", "shapeIds": ["a", "b"]}),
        on_shape("ungroupShapes", json!({})),
        on_shape("insertTableRow", json!({"index": 0, "position": "before"})),
        on_shape("deleteTableRow", json!({"index": 1})),
        on_shape(
            "insertTableColumn",
            json!({"index": 0, "position": "after", "cells": ["x"], "width": "copy"}),
        ),
        on_shape("deleteTableColumn", json!({"index": 1})),
        json!({"type": "insertSlide", "afterSlideId": null}),
        json!({"type": "insertSlide", "ref": "n", "afterSlideId": "s1", "layoutPartPath": "l"}),
        json!({"type": "duplicateSlide", "slideId": "s1"}),
        json!({"type": "duplicateSlide", "slideId": "s1", "afterSlideId": null}),
        json!({"type": "duplicateSlide", "slideId": "s1", "afterSlideId": "s2"}),
        json!({"type": "deleteSlide", "slideId": "s1"}),
        json!({"type": "moveSlide", "slideId": "s1", "afterSlideId": null}),
        json!({"type": "moveSlide", "slideId": "s1", "afterSlideId": "s2"}),
        in_story("replaceText", json!({"text": "neu", "style": null})),
        in_story("replaceText", json!({"text": "", "style": style()})),
        in_story("formatText", json!({"patch": style()})),
        in_story("setParagraphAlignment", json!({"alignment": null})),
        in_story("setParagraphBullet", json!({"bullet": null})),
        in_story("setParagraphBullet", json!({"bullet": {"type": "none"}})),
        json!({"type": "setStoryParagraphs", "storyId": "t", "paragraphs": [paragraph]}),
        on_shape("setShapeRect", json!({"rect": rect()})),
        on_shape("setShapeFill", json!({"color": null})),
        on_shape(
            "setShapeStroke",
            json!({"stroke": {"color": "112233", "widthPt": 12.5}}),
        ),
        on_shape(
            "setShapeAdjust",
            json!({"adjustments": {"adj": 0.1, "b": -2.5}}),
        ),
        on_shape("setShapeRotation", json!({"degrees": 359.9})),
        json!({"type": "setSlideLayout", "slideId": "s1", "layoutPartPath": "l"}),
        json!({"type": "setSlideLayout", "slideId": "s1", "layoutPartPath": "l",
            "mapping": [["a", 0], ["b", 4_294_967_295_u32]]}),
        json!({"type": "setSlideBackground", "slideId": "s1", "background": null}),
        json!({"type": "setSlideBackground", "slideId": "s1", "background": fill}),
        json!({"type": "setSlideNotes", "slideId": "s1", "text": "Notiz"}),
        json!({"type": "setSlideHidden", "slideId": "s1", "hidden": true}),
        json!({"type": "setSlideTransition", "slideId": "s1", "transition": null}),
        json!({"type": "setSlideTransition", "slideId": "s1", "transition": transition}),
    ]
}

fn change(rest: Value) -> Value {
    with(
        json!({"slideId": "s1", "shapeId": null, "before": null, "after": null, "oldText": "a",
            "newText": "b"}),
        rest,
    )
}

fn proposal() -> Value {
    json!({"id": "p", "agentId": "agent", "note": null, "edits": edits(),
        "changes": [change(json!({}))], "staleTargets": ["a"], "refs": {"new": "b"}})
}

fn snapshot() -> Value {
    json!({"widthEmu": 12_192_000, "heightEmu": 6_858_000, "slides": []})
}

#[test]
fn every_edit_of_a_proposal_travels_as_its_json() {
    let request = json!({"agentId": "agent", "note": "n", "edits": edits()});
    each::<ProposalEdit>(edits());
    each::<ProposalRequest>(vec![request]);
}

#[test]
fn a_place_that_is_not_given_is_not_null() {
    each::<ProposalChange>(vec![
        change(json!({})),
        change(json!({"kind": "inserted", "beforeIndex": null, "afterIndex": 0})),
        change(json!({"kind": "deleted", "beforeIndex": 7, "afterIndex": null})),
        change(json!({"kind": "moved", "beforeIndex": 7, "afterIndex": 1})),
        change(json!({"kind": "content", "afterIndex": null})),
    ]);
    let after = |json: Value| match sent::<ProposalEdit>(json) {
        Some(ProposalEdit::DuplicateSlide { after_slide_id, .. }) => after_slide_id,
        other => panic!("{other:?}"),
    };
    let duplicate = json!({"type": "duplicateSlide", "slideId": "s1"});
    assert_eq!(after(duplicate.clone()), None);
    let null = json!({"afterSlideId": null});
    assert_eq!(after(with(duplicate.clone(), null)), Some(None));
    let given = json!({"afterSlideId": "s2"});
    assert_eq!(after(with(duplicate, given)), Some(Some("s2".into())));
}

#[test]
fn what_has_to_be_given_is_refused_when_it_is_missing() {
    let edits = [
        (json!({"type": "insertSlide"}), "afterSlideId"),
        (
            json!({"type": "moveSlide", "slideId": "s1"}),
            "afterSlideId",
        ),
        (
            json!({"type": "setSlideBackground", "slideId": "s1"}),
            "background",
        ),
        (
            json!({"type": "setSlideTransition", "slideId": "s1"}),
            "transition",
        ),
    ];
    for (edit, field) in edits {
        assert!(serde_json::from_value::<ProposalEdit>(edit.clone()).is_err());
        assert_eq!(sent::<ProposalEdit>(edit.clone()), None, "{edit}");
        let null = with(edit, json!({field: null}));
        let read = serde_json::from_value::<ProposalEdit>(null.clone()).ok();
        assert!(read.is_some() && sent(null) == read);
    }
}

#[test]
fn a_wrong_edit_is_refused_as_json_refuses_it() {
    let layout = |mapping: Value| {
        json!({"type": "setSlideLayout", "slideId": "s1", "layoutPartPath": "l",
            "mapping": mapping})
    };
    let picture = |text: &str| {
        json!({"type": "addPicture", "slideId": "s1", "draft": {"name": "", "rect": rect(),
            "contentType": "image/png", "mediaBase64": text}})
    };
    for edit in [
        layout(json!([["a", "b"]])),
        layout(json!([[0, 1]])),
        layout(json!([["a"]])),
        layout(json!([["a", 0, 1]])),
        layout(json!([["a", -1]])),
        layout(json!([["a", 1.5]])),
        picture("not base64!"),
        json!({"type": "removeShape", "slideId": "s1"}),
        json!({"type": "somethingElse", "slideId": "s1"}),
        json!({"type": "setShapeRotation", "slideId": "s1", "shapeId": "a", "degrees": null}),
    ] {
        assert!(serde_json::from_value::<ProposalEdit>(edit.clone()).is_err());
        assert_eq!(sent::<ProposalEdit>(edit.clone()), None, "{edit}");
    }
}

#[test]
fn a_proposal_travels_with_what_it_changes() {
    each::<ProposalPreview>(vec![
        json!({"proposal": proposal(), "snapshot": snapshot()}),
    ]);
    each::<ProposalAcceptance>(vec![
        json!({"proposalId": "p", "applied": true, "snapshot": snapshot()}),
    ]);
    each::<ProposalStripEntry>(vec![
        json!({"slideId": "s1", "status": "moved", "liveIndex": 0, "previewIndex": null}),
        json!({"slideId": "s1", "status": "unchanged", "liveIndex": 3, "previewIndex": 3}),
    ]);
    let mut bare = proposal();
    bare.as_object_mut().unwrap().remove("refs");
    each::<Proposal>(vec![bare, proposal()]);
}
