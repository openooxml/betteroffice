//! The Hyperfly descriptions beside serde say the same as the JSON of a deck.

use std::fs::read_dir;
use std::path::Path;

use pptx_parse::{
    BlipEffect, Bullet, BulletColor, BulletFont, BulletSize, GraphicFrameData, LineSpacing,
    MediaPart, ShapeNode, SlideTransition, Table, TableStructure, TextAutofit, TextOverflow,
    TransitionEffect, parse_pptx,
};
use serde_json::{Value, json};

#[path = "support/described.rs"]
mod described;

use described::{assert_described, each, sent};

fn decks(directory: &Path, found: &mut usize) {
    for entry in read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            decks(&path, found);
        } else if path
            .extension()
            .is_some_and(|extension| extension == "pptx")
            && let Ok(package) = parse_pptx(&std::fs::read(&path).unwrap())
        {
            assert_described(&package);
            *found += 1;
        }
    }
}

#[test]
fn a_whole_deck_travels_as_its_json() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let mut found = 0;
    for directory in [
        "apps/demo/public",
        "apps/sites/public/samples/pptx",
        "crates/betteroffice-pptx/tests/fixtures",
        "crates/pptx-edit/tests/fixtures",
        "crates/pptx-parse/tests/fixtures",
        "crates/pptx-render/tests/fixtures",
    ] {
        decks(&root.join(directory), &mut found);
    }
    assert!(found > 60, "only {found} decks were read");
}

#[test]
fn every_variant_travels_as_its_json() {
    let color = || json!({"themeColor": "accent1", "themeTint": "80"});
    each::<BlipEffect>(vec![
        json!({"type": "biLevel", "threshold": 0.5}),
        json!({"type": "grayscale"}),
        json!({"type": "alpha", "amount": 0.1}),
        json!({"type": "luminance", "brightness": -0.25, "contrast": 0.75}),
        json!({"type": "duotone", "shadow": null, "highlight": color()}),
        json!({"type": "colorChange", "from": color(), "to": null}),
        json!({"type": "colorChange", "from": null, "to": null, "useAlpha": false}),
    ]);
    each::<BulletFont>(vec![
        json!({"type": "followText"}),
        json!({"type": "typeface", "value": "Arial"}),
    ]);
    each::<BulletColor>(vec![
        json!({"type": "followText"}),
        json!({"type": "color", "value": color()}),
    ]);
    each::<BulletSize>(vec![
        json!({"type": "followText"}),
        json!({"type": "percent", "value": 0.45}),
        json!({"type": "points", "value": 12.5}),
    ]);
    each::<Bullet>(vec![
        json!({"type": "character", "value": "•"}),
        json!({"type": "autoNumber", "scheme": "arabicPeriod", "startAt": 3}),
        json!({"type": "autoNumber", "scheme": "arabicPeriod", "startAt": 1, "restart": true}),
        json!({"type": "none"}),
    ]);
    each::<LineSpacing>(vec![
        json!({"type": "percent", "value": 1.5}),
        json!({"type": "points", "value": 14.25}),
    ]);
    each::<TextAutofit>(vec![
        json!({"type": "none"}),
        json!({"type": "shape"}),
        json!({"type": "normal", "fontScale": 0.625, "lineSpaceReduction": null}),
    ]);
    each::<TextOverflow>(vec![json!("overflow"), json!("clip"), json!("ellipsis")]);
    each::<TransitionEffect>(vec![
        json!({"type": "none"}),
        json!({"type": "cut", "throughBlack": true}),
        json!({"type": "fade", "throughBlack": false}),
        json!({"type": "push", "direction": "up"}),
        json!({"type": "wipe", "direction": "down"}),
        json!({"type": "split", "orientation": "vertical", "motion": "in"}),
        json!({"type": "other", "name": "morph"}),
    ]);
    each::<TableStructure>(vec![json!({
        "generation": "g", "storyKeys": ["a", "b"], "grid": [914_400, 1], "columns": [0, 1],
        "copiedColumns": [false, true],
        "rows": [{"sourceRow": 2, "copied": true, "copiedCells": [true], "height": 5,
            "cells": [[0, 1], [2, 3]]}],
    })]);
}

#[test]
fn a_shape_lies_beside_its_base() {
    let base = json!({
        "id": 4, "name": "Kopf 🙂 שלום", "description": null, "hidden": false, "placeholder": null,
        "transform": {"x": -1, "y": 2, "width": 3, "height": 4, "rotationDeg": 12.5,
            "flipH": false, "flipV": true, "childX": null, "childY": null, "childWidth": 7,
            "childHeight": null},
    });
    let with = |rest: Value| {
        let mut node = base.clone();
        let entries = rest.as_object().unwrap().clone();
        node.as_object_mut().unwrap().extend(entries);
        node
    };
    let picture = json!({
        "relationshipId": "rId2", "mediaPartPath": null,
        "crop": {"left": 0, "top": 1, "right": 2, "bottom": -3}, "fill": null, "outline": null,
    });
    let mut kind = picture.clone();
    kind["kind"] = json!("picture");
    let unknown = json!({"type": "unknown", "uri": null, "picture": with(picture)});
    each::<ShapeNode>(vec![
        with(
            json!({"kind": "shape", "geometry": "rect", "adjustValues": {"adj": 0.1},
            "fill": null, "outline": null, "text": null}),
        ),
        with(kind),
        with(json!({"kind": "graphicFrame", "data": unknown})),
        with(
            json!({"kind": "group", "children": [with(json!({"kind": "group", "children": []}))]}),
        ),
    ]);
}

#[test]
fn a_time_of_a_transition_is_given_or_left_out() {
    let sends = |times: Value| {
        let mut json = json!({"effect": {"type": "none"}, "advanceOnClick": false});
        let times = times.as_object().unwrap().clone();
        json.as_object_mut().unwrap().extend(times);
        let read = serde_json::from_value::<SlideTransition>(json.clone()).ok();
        let arrived = sent::<SlideTransition>(json);
        assert_eq!(arrived, read);
        arrived.map(|transition| (transition.duration_ms, transition.advance_after_ms))
    };
    assert_eq!(sends(json!({})), Some((None, None)));
    assert_eq!(
        sends(json!({"durationMs": 700, "advanceAfterMs": 0})),
        Some((Some(700), Some(0)))
    );
    for refused in [
        json!({"durationMs": null}),
        json!({"advanceAfterMs": null}),
        json!({"durationMs": 1.5}),
        json!({"durationMs": 4_294_967_296_u64}),
    ] {
        assert_eq!(sends(refused), None);
    }
}

#[test]
fn a_table_has_bare_texts_until_a_row_holds_more() {
    let text = json!({"anchor": null, "vertical": null, "autofit": null, "insetLeft": null,
        "insetTop": null, "insetRight": null, "insetBottom": null, "paragraphs": []});
    let bare = json!({"rows": [[text, text], []]});
    let full =
        json!({"rows": [{"height": 9, "cells": [{"text": text}]}, {"height": 0, "cells": []}]});
    each::<Table>(vec![bare, full, json!({"rows": []})]);
    let mixed = json!({"rows": [[text], {"height": 9, "cells": []}]});
    assert_eq!(
        sent::<Table>(mixed.clone()),
        serde_json::from_value(mixed).ok()
    );
    let data = GraphicFrameData::Table(sent(json!({})).unwrap());
    assert_eq!(data, GraphicFrameData::Table(Table::default()));
}

#[test]
fn a_picture_travels_as_its_bytes() {
    let part = MediaPart {
        part_path: "ppt/media/image1.png".into(),
        content_type: "image/png".into(),
        bytes: (0..=255).collect(),
    };
    assert_described(&part);
}
