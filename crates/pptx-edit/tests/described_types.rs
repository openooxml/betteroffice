//! The Hyperfly descriptions beside serde say the same as the JSON of an edited deck.

use std::fs::{read, read_dir};
use std::path::Path;

use pptx_edit::{
    CommentSnapshot, ConnectorSide, DeckSession, DeckSnapshot, InheritedGeometry, LineDraft,
    ParagraphSnapshot, ParagraphSource, PendingMedia, PresetShapeDraft, ShapeDraft, ShapeKind,
    ShapePoint, ShapeRect, ShapeSnapshot, ShapeStroke, SlideDateText, SlideHeaderFooter,
    SlideHeaderFooterText, SlideLayoutSnapshot, SlideSnapshot, StorySnapshot, TableColumnWidth,
    TableDraft, TableInsertPosition, TextAutofitMode, TextInsets, TextParagraphDraft, TextRunDraft,
    TextRunSnapshot, TextStyle, TextStylePatch, TextVerticalAnchor,
};
use pptx_parse::{Bullet, SlideTransition};
use serde_json::{Value, json};

#[path = "../../pptx-parse/tests/support/described.rs"]
mod described;

use described::{asked_alike, assert_described, each, read_by_peer, sent};

const TEXT: &str = "Kopf 🙂 שלום";
const BIG: i64 = 9_007_199_254_740_991;

fn with(base: Value, rest: Value) -> Value {
    let mut value = base;
    let entries = rest.as_object().unwrap().clone();
    value.as_object_mut().unwrap().extend(entries);
    value
}

fn style_small() -> Value {
    json!({"bold": null, "italic": null, "fontSizePt": null, "color": null,
        "fontFamily": null, "underline": null})
}

fn style_full() -> Value {
    with(
        style_small(),
        json!({"bold": true, "italic": true, "fontSizePt": 12.5, "color": TEXT,
            "fontFamily": TEXT, "underline": TEXT, "strike": TEXT, "spacingPt": 0.1,
            "baselinePct": 12.5, "kernPt": 0.1, "caps": "all"}),
    )
}

fn patch_full() -> Value {
    with(
        style_small(),
        json!({"bold": true, "italic": true, "fontSizePt": 12.5, "color": TEXT,
            "fontFamily": TEXT, "underline": TEXT, "strike": TEXT, "spacingPt": 0.1,
            "baselinePct": 12.5}),
    )
}

fn run_small() -> Value {
    json!({"text": TEXT, "style": style_small()})
}

fn run_full() -> Value {
    json!({"text": TEXT, "style": style_full()})
}

fn source_small() -> Value {
    json!({"id": TEXT, "xml": null})
}

fn source_full() -> Value {
    json!({"id": TEXT, "xml": TEXT})
}

fn paragraph_small() -> Value {
    json!({"id": TEXT, "alignment": null, "level": 0, "bulletJson": null, "runs": []})
}

fn paragraph_full() -> Value {
    with(
        paragraph_small(),
        json!({"sourceParagraphs": [source_full(), source_full()], "preservedXml": TEXT,
            "alignment": TEXT, "level": 2, "bulletJson": TEXT, "marginLeft": -1,
            "indent": BIG, "runs": [run_full(), run_full()]}),
    )
}

fn story_small() -> Value {
    json!({"id": TEXT, "length": 0, "paragraphs": []})
}

fn story_full() -> Value {
    json!({"id": TEXT, "length": 2, "paragraphs": [paragraph_full(), paragraph_full()]})
}

fn rect_small() -> Value {
    json!({"x": -1, "y": -1, "width": -1, "height": -1})
}

fn rect_full() -> Value {
    json!({"x": BIG, "y": BIG, "width": BIG, "height": BIG})
}

fn point_small() -> Value {
    json!({"x": -1, "y": -1})
}

fn point_full() -> Value {
    json!({"x": BIG, "y": BIG})
}

fn insets_full() -> Value {
    json!({"left": -1, "top": BIG, "right": -1, "bottom": BIG})
}

fn inherited_small() -> Value {
    json!({"x": -1, "y": -1, "width": -1, "height": -1, "rotationDeg": 0.1,
        "flipH": false, "flipV": false})
}

fn inherited_full() -> Value {
    json!({"x": BIG, "y": BIG, "width": BIG, "height": BIG, "rotationDeg": 12.5,
        "flipH": true, "flipV": true})
}

fn media() -> Value {
    json!({"contentType": TEXT, "base64": TEXT})
}

fn color() -> Value {
    json!({"rgb": TEXT})
}

fn gradient() -> Value {
    json!({"type": TEXT, "angle": 0.1,
        "stops": [{"position": 0.1, "color": color()}, {"position": 12.5, "color": color()}]})
}

fn fill() -> Value {
    json!({"type": TEXT, "color": color(), "gradient": gradient(),
        "pattern": {"preset": TEXT, "fg": color(), "bg": color()}})
}

fn line_end() -> Value {
    json!({"type": TEXT, "width": TEXT, "length": TEXT})
}

fn outline() -> Value {
    json!({"width": 12.5, "color": color(), "gradient": gradient(), "style": TEXT,
        "cap": TEXT, "join": TEXT, "headEnd": line_end(), "tailEnd": line_end()})
}

fn placeholder() -> Value {
    json!({"placeholderType": TEXT, "index": 2, "orientation": TEXT, "size": TEXT})
}

fn table_text() -> Value {
    json!({"anchor": null, "vertical": null, "autofit": null, "insetLeft": null,
        "insetTop": null, "insetRight": null, "insetBottom": null, "paragraphs": []})
}

fn table_graphic() -> Value {
    json!({"type": "table", "grid": [-1, BIG],
        "rows": [[table_text(), table_text()], [table_text(), table_text()]]})
}

fn row_source() -> Value {
    json!({"sourceRow": 2, "copied": true, "copiedCells": [true, false], "height": -1,
        "cells": [[0, 1], [2, 3]]})
}

fn table_structure() -> Value {
    json!({"generation": TEXT, "storyKeys": [TEXT, TEXT], "grid": [-1, BIG],
        "columns": [0, 1], "copiedColumns": [false, true],
        "rows": [row_source(), row_source()]})
}

fn shape_small(kind: &str) -> Value {
    json!({"id": TEXT, "sourceId": 0, "kind": kind, "name": TEXT, "x": -1, "y": -1,
        "width": -1, "height": -1, "rotationDeg": 0.1, "flipH": false, "flipV": false,
        "geometry": TEXT, "adjustValues": {}, "placeholder": null, "fill": null,
        "resolvedFillColor": null, "outline": null, "resolvedOutlineColor": null,
        "mediaPartPath": null, "graphic": null, "textStories": [], "children": []})
}

fn shape_full(kind: &str) -> Value {
    with(
        shape_small(kind),
        json!({"sourceId": 2, "title": TEXT, "description": TEXT, "decorative": true,
            "x": BIG, "y": BIG, "width": BIG, "height": BIG, "rotationDeg": 12.5,
            "flipH": true, "flipV": true, "childFrame": rect_full(),
            "inherited": inherited_full(), "hidden": true, "textBox": true,
            "textAnchor": "ctr", "autofit": "normal", "textInsets": insets_full(),
            "aspectRatioLocked": true, "adjustValues": {"a": 0.1, "b": 12.5},
            "placeholder": placeholder(), "fill": fill(), "resolvedFillColor": TEXT,
            "outline": outline(), "resolvedOutlineColor": TEXT, "mediaPartPath": TEXT,
            "pendingMedia": media(),
            "blipEffects": [{"type": "grayscale"}, {"type": "alpha", "amount": 0.1}],
            "tableStructure": table_structure(), "graphic": table_graphic(),
            "textStories": [story_full(), story_full()],
            "children": [shape_small("shape"), shape_small("group")]}),
    )
}

fn header_footer_text() -> Value {
    json!({"shapeId": TEXT, "text": TEXT})
}

fn date_small() -> Value {
    json!({"shapeId": TEXT, "text": TEXT, "field": null})
}

fn date_full() -> Value {
    json!({"shapeId": TEXT, "text": TEXT, "field": TEXT})
}

fn slide_header_footer_small() -> Value {
    json!({"footer": null, "slideNumber": null, "date": null})
}

fn slide_header_footer_full() -> Value {
    json!({"footer": header_footer_text(), "slideNumber": header_footer_text(),
        "date": date_full()})
}

fn layout_small() -> Value {
    json!({"headerFooter": null, "name": null, "type": null})
}

fn layout_full() -> Value {
    json!({"headerFooter": {"slideNumber": true, "footer": true, "date": true,
        "header": true}, "name": TEXT, "type": TEXT})
}

fn slide_small() -> Value {
    json!({"headerFooter": null, "title": null, "hidden": null, "layout": null,
        "id": TEXT, "sourcePartPath": null, "layoutPartPath": null, "name": null,
        "shapes": []})
}

fn slide_full() -> Value {
    with(
        slide_small(),
        json!({"headerFooter": slide_header_footer_full(), "title": TEXT,
            "hidden": true, "hiddenEdit": true, "layout": layout_full(),
            "sourcePartPath": TEXT, "layoutPartPath": TEXT, "name": TEXT, "notes": TEXT,
            "background": fill(), "backgroundEdited": true,
            "transition": {"effect": {"type": "fade", "throughBlack": true},
                "speed": "fast", "advanceOnClick": true},
            "shapes": [shape_full("shape"), shape_full("group")]}),
    )
}

fn deck_slide() -> Value {
    let group = with(
        shape_full("group"),
        json!({"children": [shape_small("shape")]}),
    );
    with(
        slide_full(),
        json!({"shapes": [group, shape_full("picture"), shape_full("graphicFrame")]}),
    )
}

fn comment_small() -> Value {
    json!({"id": TEXT, "slideId": TEXT, "author": TEXT, "initials": TEXT, "text": TEXT,
        "created": null, "xEmu": -1, "yEmu": -1, "parentId": null, "resolved": false})
}

fn comment_full() -> Value {
    with(
        comment_small(),
        json!({"created": TEXT, "xEmu": BIG, "yEmu": BIG, "parentId": TEXT,
            "resolved": true}),
    )
}

fn stroke_small() -> Value {
    json!({"color": null, "widthPt": null})
}

fn stroke_full() -> Value {
    with(
        stroke_small(),
        json!({"color": TEXT, "widthPt": 12.5, "dash": TEXT, "headEnd": line_end(),
            "tailEnd": line_end()}),
    )
}

fn decks(directory: &Path, found: &mut usize) {
    for entry in read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            decks(&path, found);
        } else if path
            .extension()
            .is_some_and(|extension| extension == "pptx")
            && let Ok(session) = DeckSession::open(&read(&path).unwrap(), 7)
        {
            assert_described(&session.snapshot().unwrap());
            *found += 1;
        }
    }
}

#[test]
fn the_snapshot_of_a_deck_travels_as_its_json() {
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
    assert!(found > 60, "only {found} decks were opened");
}

#[test]
fn text_styles_and_stories_travel_as_their_json() {
    each::<TextStyle>(vec![style_small(), style_full()]);
    each::<TextStylePatch>(vec![style_small(), patch_full()]);
    each::<TextRunSnapshot>(vec![run_small(), run_full()]);
    each::<ParagraphSnapshot>(vec![paragraph_small(), paragraph_full()]);
    each::<ParagraphSource>(vec![source_small(), source_full()]);
    each::<StorySnapshot>(vec![story_small(), story_full()]);
}

#[test]
fn shapes_travel_as_their_json() {
    each::<ShapeSnapshot>(vec![shape_small("shape"), shape_full("shape")]);
    each::<InheritedGeometry>(vec![inherited_small(), inherited_full()]);
    each::<PendingMedia>(vec![media()]);
    each::<ShapeKind>(vec![
        json!("shape"),
        json!("picture"),
        json!("graphicFrame"),
        json!("group"),
    ]);
    each::<ShapeRect>(vec![rect_small(), rect_full()]);
    each::<TextVerticalAnchor>(vec![json!("t"), json!("ctr"), json!("b")]);
    each::<TextAutofitMode>(vec![json!("normal"), json!("none")]);
    each::<TextInsets>(vec![json!({}), insets_full()]);
}

#[test]
fn slides_travel_as_their_json() {
    each::<SlideHeaderFooterText>(vec![header_footer_text()]);
    each::<SlideDateText>(vec![date_small(), date_full()]);
    each::<SlideHeaderFooter>(vec![
        slide_header_footer_small(),
        slide_header_footer_full(),
    ]);
    each::<SlideLayoutSnapshot>(vec![layout_small(), layout_full()]);
    each::<SlideSnapshot>(vec![slide_small(), slide_full()]);
}

#[test]
fn comments_and_a_deck_travel_as_their_json() {
    each::<CommentSnapshot>(vec![comment_small(), comment_full()]);
    each::<DeckSnapshot>(vec![
        json!({"widthEmu": -1, "heightEmu": -1, "slides": []}),
        json!({"widthEmu": BIG, "heightEmu": BIG,
            "slides": [deck_slide(), slide_full()], "commentFlavor": "modern",
            "comments": [comment_full(), comment_full()]}),
    ]);
}

#[test]
fn drafts_travel_as_their_json() {
    each::<ShapeDraft>(vec![
        json!({"name": TEXT, "rect": rect_small(), "text": TEXT, "style": style_small()}),
        json!({"name": TEXT, "rect": rect_full(), "text": TEXT, "style": style_full(),
            "textAnchor": "ctr", "autofit": "normal", "textInsets": insets_full()}),
    ]);
    each::<ShapePoint>(vec![point_small(), point_full()]);
    each::<ConnectorSide>(vec![
        json!("top"),
        json!("right"),
        json!("bottom"),
        json!("left"),
    ]);
    each::<LineDraft>(vec![
        json!({"name": TEXT, "from": point_small(), "to": point_small()}),
        json!({"name": TEXT, "from": point_full(), "to": point_full(), "geometry": TEXT,
            "stroke": stroke_full(), "fromSide": "top", "toSide": "bottom",
            "detour": -1, "adjustValues": {"a": 0.1, "b": 12.5}}),
    ]);
    each::<PresetShapeDraft>(vec![
        json!({"name": TEXT, "geometry": TEXT, "rect": rect_small(), "fill": null}),
        json!({"name": TEXT, "geometry": TEXT, "rect": rect_full(), "fill": TEXT,
            "text": TEXT, "style": style_full(), "textAnchor": "b"}),
    ]);
    each::<TableDraft>(vec![
        json!({"name": TEXT, "rect": rect_small(), "rows": 1, "columns": 1}),
        json!({"name": TEXT, "rect": rect_full(), "rows": 2, "columns": 2,
            "cells": [[TEXT, TEXT], [TEXT, TEXT]]}),
    ]);
    each::<ShapeStroke>(vec![stroke_small(), stroke_full()]);
    each::<TextParagraphDraft>(vec![
        json!({"alignment": null, "runs": []}),
        json!({"alignment": TEXT, "bullet": true,
            "runs": [run_full(), run_full()]}),
    ]);
    each::<TextRunDraft>(vec![run_small(), run_full()]);
    each::<TableInsertPosition>(vec![json!("before"), json!("after")]);
    each::<TableColumnWidth>(vec![json!("split"), json!("copy")]);
}

#[test]
fn what_is_asked_is_taken_and_refused_as_its_json_is() {
    asked_alike::<TextStyle>(&[style_full()]);
    asked_alike::<TextStylePatch>(&[patch_full()]);
    asked_alike::<ShapeRect>(&[rect_full()]);
    asked_alike::<ShapeStroke>(&[stroke_full()]);
    asked_alike::<Vec<TextParagraphDraft>>(&[json!([
        {"alignment": "ctr", "bullet": true, "runs": [run_full(), run_small()]}
    ])]);
    asked_alike::<Option<Bullet>>(&[
        json!({"type": "autoNumber", "scheme": "arabicPeriod", "startAt": 3, "restart": true}),
        json!({"type": "character", "value": "•"}),
    ]);
    asked_alike::<Option<SlideTransition>>(&[
        json!({"effect": {"type": "split", "orientation": "vertical", "motion": "in"},
            "speed": "slow", "durationMs": 7, "advanceOnClick": false, "advanceAfterMs": 0}),
        json!({"effect": {"type": "fade", "throughBlack": true}}),
        json!({"effect": {"type": "push", "direction": "up"}}),
    ]);
    asked_alike::<ShapeDraft>(&[
        json!({"name": "a", "rect": rect_full(), "text": "b", "style": style_small(),
        "textAnchor": "ctr", "autofit": "normal", "textInsets": insets_full()}),
    ]);
    asked_alike::<PresetShapeDraft>(&[
        json!({"name": "a", "geometry": "rect", "rect": rect_full(), "fill": "FF0000",
        "text": "b", "style": style_full(), "textAnchor": "b"}),
    ]);
    asked_alike::<LineDraft>(&[
        json!({"name": "a", "from": point_small(), "to": point_full(), "geometry": "line",
            "stroke": stroke_full(), "fromSide": "top", "toSide": "bottom", "detour": 2500,
            "adjustValues": {"a": 0.1}}),
    ]);
    asked_alike::<TableDraft>(&[
        json!({"name": "a", "rect": rect_full(), "rows": 2, "columns": 1,
        "cells": [["a"], ["b"]]}),
    ]);
}

#[test]
fn a_number_that_nothing_bounds_arrives_rounded_as_from_json() {
    for number in [
        i64::MAX,
        i64::MIN,
        9_007_199_254_740_993,
        -9_007_199_254_740_995,
    ] {
        let mut paragraph: ParagraphSnapshot = serde_json::from_value(paragraph_full()).unwrap();
        paragraph.margin_left = Some(number);
        paragraph.indent = Some(number);
        let mut comment: CommentSnapshot = serde_json::from_value(comment_full()).unwrap();
        comment.x_emu = number;
        comment.y_emu = number;
        let rounded = number as f64;
        let paragraph = read_by_peer(&paragraph);
        let comment = read_by_peer(&comment);
        for field in ["marginLeft", "indent"] {
            assert!(
                paragraph.contains(&format!("\"{field}\":{rounded}")),
                "{paragraph}"
            );
        }
        for field in ["xEmu", "yEmu"] {
            assert!(
                comment.contains(&format!("\"{field}\":{rounded}")),
                "{comment}"
            );
        }
    }
}

#[test]
fn a_wrong_or_missing_field_is_refused() {
    assert_eq!(sent::<TextInsets>(json!({"left": 0.1})), None);
    assert_eq!(sent::<ShapePoint>(json!({"x": 1.5, "y": -1})), None);
    assert_eq!(sent::<ShapePoint>(json!({"x": -1})), None);
    assert_eq!(sent::<TextAutofitMode>(json!("other")), None);
}
