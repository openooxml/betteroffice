//! `setCheckbox` steps: ticking and clearing `w14:checkbox` content controls, the boxes' state in
//! the inventory, and the refusals that leave a document unchanged.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use std::collections::BTreeMap;

use docx_edit::content_controls::{Anchor, ContentControlsOptions, ControlValue};
use docx_edit::{
    EditApplication, EditFailureCode, EditFailureReason, EditRequest, EditingDoc, SegmentContent,
    UndoSession, seed_from_docx,
};
use fixture::{Package, para, run};
use serde_json::{Value, json};
use yrs::Any;

const UNCHECKED: &str = "\u{2610}";
const CHECKED: &str = "\u{2612}";
const GOTHIC: &str = r#"<w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/>"#;

/// An inline checkbox control as Word writes it: its state, both glyphs in MS Gothic, and the
/// glyph run. `properties` adds to the control's own `w:sdtPr`.
fn checkbox(id: u32, checked: bool, properties: &str) -> String {
    let (state, glyph) = if checked {
        ("1", CHECKED)
    } else {
        ("0", UNCHECKED)
    };
    format!(
        concat!(
            r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/>{properties}"#,
            r#"<w14:checkbox><w14:checked w14:val="{state}"/>"#,
            r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
            r#"<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>"#,
            r#"</w:sdtPr><w:sdtContent><w:r><w:rPr>{font}</w:rPr><w:t>{glyph}</w:t></w:r>"#,
            r#"</w:sdtContent></w:sdt>"#
        ),
        id = id,
        properties = properties,
        state = state,
        font = GOTHIC,
        glyph = glyph,
    )
}

fn labelled(id: &str, content: &str) -> String {
    para(id, &format!("{content}{}", run(" Yes")))
}

fn cell(content: &str) -> String {
    format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>"#
    )
}

/// A block control around `content` with `properties`.
fn block(properties: &str, content: &str) -> String {
    format!("<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>")
}

/// A body paragraph and a one-cell table, each holding a box labelled " Yes".
fn form(body_checked: bool, cell_checked: bool) -> String {
    format!(
        "{}{}{}",
        labelled("1B000001", &checkbox(11, body_checked, "")),
        cell(&labelled("1B000002", &checkbox(12, cell_checked, ""))),
        para("1B000003", &run("End")),
    )
}

fn open(body: &str) -> EditingDoc {
    let doc = EditingDoc::new(4242);
    seed_from_docx(&doc, &Package::new(body).bytes()).unwrap();
    doc
}

fn tick(ooxml_id: &str, checked: bool) -> Value {
    json!({"op": "setCheckbox", "target": {"kind": "ooxmlId", "ooxmlId": ooxml_id}, "checked": checked})
}

fn request(doc: &EditingDoc, steps: Vec<Value>) -> EditRequest {
    serde_json::from_value(json!({"expectVersion": doc.version().as_str(), "steps": steps}))
        .unwrap()
}

fn apply(doc: &EditingDoc, steps: Vec<Value>) -> EditApplication {
    doc.apply_edits(&request(doc, steps), &UndoSession::new())
        .unwrap()
        .unwrap_or_else(|refusal| panic!("refused: {refusal:?}"))
}

fn reason(doc: &EditingDoc, steps: Vec<Value>) -> (EditFailureCode, Option<EditFailureReason>) {
    match doc
        .apply_edits(&request(doc, steps), &UndoSession::new())
        .unwrap()
    {
        Ok(applied) => panic!("applied: {applied:?}"),
        Err(refusal) => (refusal.failure.code, refusal.failure.reason),
    }
}

/// Each box's checked state as the inventory reports it, by `w:id`.
fn states(doc: &EditingDoc) -> Vec<(String, Option<bool>)> {
    doc.list_content_controls(&ContentControlsOptions::default())
        .unwrap()
        .content
        .controls
        .into_iter()
        .filter(|control| control.metadata.control_type == "checkbox")
        .map(|control| {
            let checked = match control.value {
                ControlValue::Checkbox { checked } => Some(checked),
                _ => None,
            };
            (control.metadata.ooxml_id.unwrap_or_default(), checked)
        })
        .collect()
}

/// The session payload of the control with `w:id` `ooxml_id`.
fn payload(doc: &EditingDoc, ooxml_id: &str) -> BTreeMap<String, Any> {
    let control = doc
        .list_content_controls(&ContentControlsOptions::default())
        .unwrap()
        .content
        .controls
        .into_iter()
        .find(|control| control.metadata.ooxml_id.as_deref() == Some(ooxml_id))
        .unwrap();
    let Anchor::Control { story, .. } = control.anchor else {
        panic!("not a control anchor")
    };
    let id = Any::Number(ooxml_id.parse().unwrap());
    doc.story_segments(&story)
        .unwrap()
        .into_iter()
        .find_map(|segment| match segment.content {
            SegmentContent::OtherEmbed { payload, .. } if payload.get("id") == Some(&id) => {
                Some(payload)
            }
            _ => None,
        })
        .unwrap()
}

/// The text and formatting of a box's one glyph run.
fn glyph(doc: &EditingDoc, ooxml_id: &str) -> (String, Any) {
    let Some(Any::Array(content)) = payload(doc, ooxml_id).get("content").cloned() else {
        panic!("no content")
    };
    let [Any::Map(run)] = &content[..] else {
        panic!("not one run: {content:?}")
    };
    let Some(Any::String(text)) = run.get("text") else {
        panic!("no text")
    };
    (
        text.to_string(),
        run.get("attrs").cloned().unwrap_or(Any::Null),
    )
}

fn raw_properties(doc: &EditingDoc, ooxml_id: &str) -> String {
    match payload(doc, ooxml_id).get("rawPropertiesXml") {
        Some(Any::String(raw)) => raw.to_string(),
        other => panic!("no captured properties: {other:?}"),
    }
}

#[test]
fn the_inventory_reports_whether_each_box_is_checked() {
    let doc = open(&form(false, true));
    assert_eq!(
        states(&doc),
        [
            ("11".to_owned(), Some(false)),
            ("12".to_owned(), Some(true))
        ]
    );
}

#[test]
fn ticking_sets_that_box_state_and_glyph_and_keeps_its_formatting() {
    let doc = open(&form(false, false));
    let (_, formatting) = glyph(&doc, "12");
    let untouched = payload(&doc, "11");
    apply(&doc, vec![tick("12", true)]);
    assert_eq!(
        states(&doc),
        [
            ("11".to_owned(), Some(false)),
            ("12".to_owned(), Some(true))
        ]
    );
    assert_eq!(glyph(&doc, "12"), (CHECKED.to_owned(), formatting));
    assert!(
        raw_properties(&doc, "12").contains(r#"<w14:checked w14:val="1"/>"#),
        "{}",
        raw_properties(&doc, "12")
    );
    let ticked = payload(&doc, "12");
    assert_eq!(ticked.get("checked"), Some(&Any::Bool(true)));
    let Some(Any::String(parsed)) = ticked.get("propertiesJson") else {
        panic!("no parsed properties")
    };
    let parsed: Value = serde_json::from_str(parsed).unwrap();
    assert_eq!(parsed["checked"], json!(true));
    assert_eq!(parsed["controlState"]["checked"], json!(true));
    assert_eq!(
        parsed["rawPropertiesXml"],
        json!(raw_properties(&doc, "12"))
    );
    assert_eq!(payload(&doc, "11"), untouched);

    apply(&doc, vec![tick("12", false), tick("11", true)]);
    assert_eq!(
        states(&doc),
        [
            ("11".to_owned(), Some(true)),
            ("12".to_owned(), Some(false))
        ]
    );
    assert_eq!(glyph(&doc, "12").0, UNCHECKED);
    assert!(raw_properties(&doc, "12").contains(r#"<w14:checked w14:val="0"/>"#));
}

#[test]
fn setting_a_box_to_its_state_changes_nothing() {
    let doc = open(&form(true, false));
    let version = doc.version();
    let applied = apply(&doc, vec![tick("11", true)]);
    assert!(!applied.applied);
    assert!(!applied.receipts[0].changed);
    assert_eq!(doc.version(), version);
}

#[test]
fn the_glyph_takes_the_state_character_and_font() {
    let box_xml = checkbox(11, false, "").replace(
        r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
        r#"<w14:checkedState w14:val="2611" w14:font="Segoe UI Symbol"/>"#,
    );
    let doc = open(&labelled("1B000001", &box_xml));
    apply(&doc, vec![tick("11", true)]);
    let (text, formatting) = glyph(&doc, "11");
    assert_eq!(text, "\u{2611}");
    let Any::Map(formatting) = formatting else {
        panic!("no formatting")
    };
    let Some(Any::Map(family)) = formatting.get("fontFamily") else {
        panic!("no font")
    };
    let mut slots: Vec<(&str, &Any)> = family
        .iter()
        .map(|(slot, font)| (slot.as_str(), font))
        .collect();
    slots.sort_by_key(|(slot, _)| *slot);
    let segoe = Any::from("Segoe UI Symbol");
    assert_eq!(
        slots,
        [("ascii", &segoe), ("eastAsia", &segoe), ("hAnsi", &segoe)]
    );
}

#[test]
fn the_glyph_font_replaces_a_theme_font_and_fills_a_run_naming_none() {
    let state = r#"<w14:checkedState w14:val="2611" w14:font="Segoe UI Symbol"/>"#;
    let segoe = |name: &str| (name.to_owned(), Any::from("Segoe UI Symbol"));
    for fonts in [
        r#"<w:rFonts w:hint="eastAsia"/>"#,
        r#"<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/>"#,
    ] {
        let box_xml = checkbox(11, false, "")
            .replace(
                r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
                state,
            )
            .replace(GOTHIC, fonts);
        let doc = open(&labelled("1B000001", &box_xml));
        apply(&doc, vec![tick("11", true)]);
        let slots = font_slots(&doc, "11");
        for name in ["ascii", "eastAsia", "hAnsi"] {
            assert!(slots.contains(&segoe(name)), "{fonts}: {slots:?}");
        }
        assert!(
            slots
                .iter()
                .all(|(name, font)| !name.ends_with("Theme") || matches!(font, Any::Null)),
            "{fonts}: {slots:?}"
        );
    }
}

/// The slots of a box's glyph run font, by name.
fn font_slots(doc: &EditingDoc, ooxml_id: &str) -> Vec<(String, Any)> {
    let (_, Any::Map(formatting)) = glyph(doc, ooxml_id) else {
        panic!("no formatting")
    };
    let Some(Any::Map(family)) = formatting.get("fontFamily") else {
        panic!("no font")
    };
    let mut slots: Vec<(String, Any)> = family
        .iter()
        .map(|(slot, font)| (slot.clone(), font.clone()))
        .collect();
    slots.sort_by(|a, b| a.0.cmp(&b.0));
    slots
}

#[test]
fn the_glyph_font_leaves_the_complex_script_slot_alone() {
    let fonts = r#"w:hint="eastAsia" w:cs="Arial"/>"#;
    let with_cs = |box_xml: String| box_xml.replace(r#"w:hint="eastAsia"/>"#, fonts);
    let slot = |name: &str, font: &str| (name.to_owned(), Any::from(font));

    // The state's font is the run's: nothing about the font changes.
    let doc = open(&labelled("1B000001", &with_cs(checkbox(11, false, ""))));
    let before = font_slots(&doc, "11");
    assert!(before.contains(&slot("cs", "Arial")), "{before:?}");
    apply(&doc, vec![tick("11", true)]);
    assert_eq!(font_slots(&doc, "11"), before);

    // The state names another font: the slots Word sets take it, the complex-script slot stays.
    let other = with_cs(checkbox(11, false, "")).replace(
        r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
        r#"<w14:checkedState w14:val="2611" w14:font="Segoe UI Symbol"/>"#,
    );
    let doc = open(&labelled("1B000001", &other));
    apply(&doc, vec![tick("11", true)]);
    let after = font_slots(&doc, "11");
    for name in ["ascii", "eastAsia", "hAnsi"] {
        assert!(after.contains(&slot(name, "Segoe UI Symbol")), "{after:?}");
    }
    assert!(after.contains(&slot("cs", "Arial")), "{after:?}");
}

#[test]
fn a_box_in_a_locked_group_can_be_set_but_other_locks_refuse() {
    let grouped = |lock: &str, kind: &str| {
        block(
            &format!(r#"<w:id w:val="30"/><w:lock w:val="{lock}"/>{kind}"#),
            &labelled("1B000001", &checkbox(11, false, "")),
        )
    };
    let doc = open(&grouped("contentLocked", "<w:group/>"));
    apply(&doc, vec![tick("11", true)]);
    assert_eq!(states(&doc), [("11".to_owned(), Some(true))]);
    let text_in_group = open(&block(
        r#"<w:id w:val="31"/><w:lock w:val="contentLocked"/><w:group/>"#,
        &para(
            "1B000002",
            r#"<w:sdt><w:sdtPr><w:id w:val="14"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Name</w:t></w:r></w:sdtContent></w:sdt>"#,
        ),
    ));
    assert_eq!(
        reason(
            &text_in_group,
            vec![
                json!({"op": "setContentControlText", "target": {"kind": "ooxmlId", "ooxmlId": "14"}, "text": "x"})
            ]
        ),
        (
            EditFailureCode::LockedTarget,
            Some(EditFailureReason::ContentLocked)
        ),
        "a group's lock still refuses text inside it"
    );

    for body in [
        grouped("contentLocked", "<w:richText/>"),
        labelled(
            "1B000001",
            &checkbox(11, false, r#"<w:lock w:val="contentLocked"/>"#),
        ),
        labelled(
            "1B000001",
            &checkbox(11, false, r#"<w:lock w:val="sdtContentLocked"/>"#),
        ),
    ] {
        let doc = open(&body);
        assert_eq!(
            reason(&doc, vec![tick("11", true)]),
            (
                EditFailureCode::LockedTarget,
                Some(EditFailureReason::ContentLocked)
            ),
            "{body}"
        );
        assert_eq!(states(&doc), [("11".to_owned(), Some(false))]);
    }
    let removable = open(&labelled(
        "1B000001",
        &checkbox(11, false, r#"<w:lock w:val="sdtLocked"/>"#),
    ));
    apply(&removable, vec![tick("11", true)]);
    assert_eq!(states(&removable), [("11".to_owned(), Some(true))]);
}

#[test]
fn a_lock_outside_the_group_or_one_that_cannot_be_read_refuses() {
    let group = |lock: &str| {
        block(
            &format!(r#"<w:id w:val="30"/>{lock}<w:group/>"#),
            &labelled("1B000001", &checkbox(11, false, "")),
        )
    };
    let locked = r#"<w:lock w:val="contentLocked"/>"#;
    let unreadable = |kind: &str, content: &str| {
        format!(
            r#"<w:sdt xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:sdtPr><w:id w:val="40"/><w:lock q:val="contentLocked"/>{kind}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
        )
    };
    let bound = |binding: &str| {
        block(
            &format!(r#"<w:id w:val="40"/><{binding} w:xpath="/r/i" w:storeItemID="{{1}}"/>"#),
            &labelled("1B000001", &checkbox(11, false, "")),
        )
    };
    for (body, why) in [
        (
            block(
                &format!(r#"<w:id w:val="40"/>{locked}<w:richText/>"#),
                &group(""),
            ),
            EditFailureReason::ContentLocked,
        ),
        (
            group(r#"<w:lock w:val="sealed"/>"#),
            EditFailureReason::UnknownLock,
        ),
        (
            unreadable(
                "<w:richText/>",
                &labelled("1B000001", &checkbox(11, false, "")),
            ),
            EditFailureReason::UnknownLock,
        ),
        (
            unreadable(
                "<w:group/>",
                &labelled("1B000001", &checkbox(11, false, "")),
            ),
            EditFailureReason::UnknownLock,
        ),
        (
            unreadable("<w:richText/>", &group(locked)),
            EditFailureReason::UnknownLock,
        ),
        (bound("w:dataBinding"), EditFailureReason::BoundControl),
        (
            bound(
                r#"w15:dataBinding xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml""#,
            ),
            EditFailureReason::BoundControl,
        ),
    ] {
        let doc = open(&body);
        let state = doc.encode_state_as_update_v1();
        let (_, reason) = reason(&doc, vec![tick("11", true)]);
        assert_eq!(reason, Some(why), "{body}");
        assert_eq!(doc.encode_state_as_update_v1(), state);
    }
}

#[test]
fn a_box_whose_state_or_glyph_cannot_be_trusted_is_refused() {
    let glyph_code = |code: &str| {
        checkbox(11, false, "").replace(
            r#"<w14:checkedState w14:val="2612""#,
            &format!(r#"<w14:checkedState w14:val="{code}""#),
        )
    };
    let tracked = checkbox(11, false, "").replace(
        "<w:rPr>",
        r#"<w:rPr><w:rPrChange w:id="5" w:author="A" w:date="2026-12-17T00:00:00Z"><w:rPr/></w:rPrChange>"#,
    );
    for box_xml in [
        glyph_code("0000"),
        glyph_code("0009"),
        glyph_code("000A"),
        glyph_code("FFFF"),
        tracked,
    ] {
        let doc = open(&labelled("1B000001", &box_xml));
        let state = doc.encode_state_as_update_v1();
        for checked in [true, false] {
            let refused = doc
                .apply_edits(
                    &request(&doc, vec![tick("11", checked)]),
                    &UndoSession::new(),
                )
                .unwrap();
            let Err(refusal) = refused else {
                // Setting a box to the state it has is no change, whatever its glyphs.
                assert!(!checked, "{box_xml}");
                continue;
            };
            assert!(
                matches!(
                    refusal.failure.code,
                    EditFailureCode::Unsupported | EditFailureCode::TrackedRevisionConflict
                ),
                "{box_xml}: {refusal:?}"
            );
        }
        assert_eq!(doc.encode_state_as_update_v1(), state, "{box_xml}");
    }
}

#[test]
fn steps_that_do_not_fit_a_box_are_refused() {
    let doc = open(&format!(
        "{}{}{}{}",
        labelled("1B000001", &checkbox(11, false, "")),
        labelled(
            "1B000002",
            &checkbox(
                12,
                false,
                r#"<w:dataBinding w:xpath="/a" w:storeItemID="{0}"/>"#
            )
        ),
        para(
            "1B000003",
            r#"<w:sdt><w:sdtPr><w:id w:val="13"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Name</w:t></w:r></w:sdtContent></w:sdt>"#
        ),
        labelled(
            "1B000004",
            &checkbox(15, false, "").replace(
                &format!("<w:t>{UNCHECKED}</w:t>"),
                &format!("<w:t>{UNCHECKED} Yes</w:t>")
            )
        ),
    ));
    let cases = [
        (
            tick("15", true),
            EditFailureCode::Unsupported,
            Some(EditFailureReason::UnsupportedChildren),
        ),
        (
            tick("13", true),
            EditFailureCode::Unsupported,
            Some(EditFailureReason::UnsupportedControlType),
        ),
        (
            json!({"op": "setContentControlText", "target": {"kind": "ooxmlId", "ooxmlId": "11"}, "text": "x"}),
            EditFailureCode::Unsupported,
            Some(EditFailureReason::UnsupportedControlType),
        ),
        (
            tick("12", true),
            EditFailureCode::Unsupported,
            Some(EditFailureReason::BoundControl),
        ),
        (
            json!({"op": "setCheckbox", "target": {"kind": "ooxmlId", "ooxmlId": "11"}, "checked": true, "expect": {"text": UNCHECKED}}),
            EditFailureCode::InvalidStep,
            None,
        ),
        (
            json!({"op": "setCheckbox", "target": {"kind": "ooxmlId", "ooxmlId": "11"}, "checked": true, "suggest": {"author": "A", "date": "2026-12-17T00:00:00Z"}}),
            EditFailureCode::Unsupported,
            Some(EditFailureReason::UnsupportedSuggestion),
        ),
    ];
    let state = doc.encode_state_as_update_v1();
    for (step, code, why) in cases {
        let (actual, actual_reason) = reason(&doc, vec![step.clone()]);
        assert_eq!(actual, code, "{step}");
        if why.is_some() {
            assert_eq!(actual_reason, why, "{step}");
        }
    }
    assert_eq!(doc.encode_state_as_update_v1(), state);
}

fn typed_checkbox(doc: &EditingDoc, story: &str, checked: bool) {
    let value = Any::from(std::collections::HashMap::from([
        ("kind".to_owned(), Any::from("checkbox")),
        ("checked".to_owned(), Any::Bool(checked)),
    ]));
    doc.set_embed_attrs(
        &docx_edit::EditCtx::local("", ""),
        docx_edit::Position::new(story, 0),
        vec![("value".to_owned(), value)],
    )
    .unwrap();
}

fn header_payload(doc: &EditingDoc, story: &str) -> BTreeMap<String, Any> {
    doc.story_segments(story)
        .unwrap()
        .into_iter()
        .find_map(|segment| match segment.content {
            SegmentContent::OtherEmbed { payload, .. } if payload.contains_key("checked") => {
                Some(payload)
            }
            _ => None,
        })
        .unwrap()
}

#[test]
fn a_typed_tick_on_one_header_copy_keeps_the_copies_together() {
    let header = format!(
        r#"<w:hdr {}>{}</w:hdr>"#,
        fixture::namespaces(),
        para(
            "0D000001",
            &checkbox(21, false, r#"<w:tag w:val="agree"/>"#)
        )
    );
    let body = format!(
        r#"<w:p w14:paraId="0D000002"><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdA"/></w:sectPr></w:pPr>{}</w:p>{}{}<w:sectPr><w:headerReference w:type="default" r:id="rIdB"/></w:sectPr>"#,
        run("One"),
        para(
            "0D000003",
            r#"<w:sdt><w:sdtPr><w:tag w:val="name"/><w:id w:val="31"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Name</w:t></w:r></w:sdtContent></w:sdt>"#
        ),
        para("0D000004", &run("Two"))
    );
    let doc = EditingDoc::new(4242);
    seed_from_docx(
        &doc,
        &Package::new(&body)
            .part("header1.xml", "rIdA", "header", "header", &header)
            .rel("rIdB", "header", "header1.xml")
            .bytes(),
    )
    .unwrap();
    typed_checkbox(&doc, "hf:rIdB", true);
    apply(
        &doc,
        vec![
            json!({"op": "setContentControlText", "target": {"kind": "tag", "tag": "name"}, "text": "Final"}),
        ],
    );
    apply(&doc, vec![tick("21", true)]);
    for story in ["hf:rIdA", "hf:rIdB"] {
        let copy = header_payload(&doc, story);
        assert_eq!(copy.get("checked"), Some(&Any::Bool(true)), "{story}");
        assert!(
            matches!(copy.get("value"), None | Some(Any::Null | Any::Undefined)),
            "{story}"
        );
    }
    assert_eq!(states(&doc), [("21".to_owned(), Some(true))]);
}

#[test]
fn a_typed_clear_of_a_bare_box_is_written_not_left_as_a_no_op() {
    let bare = checkbox(11, true, "").replace(r#"<w14:checked w14:val="1"/>"#, "<w14:checked/>");
    let doc = open(&labelled("1B000001", &bare));
    typed_checkbox(&doc, "body", false);
    let applied = apply(&doc, vec![tick("11", false)]);
    assert!(applied.applied && applied.receipts[0].changed);
    assert_eq!(states(&doc), [("11".to_owned(), Some(false))]);
    assert_eq!(glyph(&doc, "11").0, UNCHECKED);
    assert!(raw_properties(&doc, "11").contains(r#"<w14:checked w14:val="0"/>"#));
    assert!(matches!(
        payload(&doc, "11").get("value"),
        None | Some(Any::Null | Any::Undefined)
    ));
}

#[test]
fn a_box_spelled_with_another_prefix_for_its_state_reads_that_state() {
    let aliased = checkbox(11, false, "")
        .replace(
            "<w14:checkbox>",
            r#"<x:checkbox xmlns:x="http://schemas.microsoft.com/office/word/2010/wordml">"#,
        )
        .replace("</w14:checkbox>", "</x:checkbox>")
        .replace("<w14:checked w14:val", "<x:checked x:val")
        .replace("<w14:checkedState w14:val", "<x:checkedState x:val")
        .replace("<w14:uncheckedState w14:val", "<x:uncheckedState x:val")
        .replace("w14:font", "x:font")
        .replace(
            r#"<x:checkedState x:val="2612""#,
            r#"<x:checkedState x:val="2611""#,
        )
        .replace(
            r#"<x:uncheckedState x:val="2610""#,
            r#"<x:uncheckedState x:val="25A1""#,
        );
    let doc = open(&labelled("1B000001", &aliased));
    assert_eq!(states(&doc), [("11".to_owned(), Some(false))]);
    apply(&doc, vec![tick("11", true)]);
    assert_eq!(states(&doc), [("11".to_owned(), Some(true))]);
    assert_eq!(glyph(&doc, "11").0, "\u{2611}");
    assert!(raw_properties(&doc, "11").contains(r#"<x:checked x:val="1"/>"#));
    apply(&doc, vec![tick("11", false)]);
    assert_eq!(states(&doc), [("11".to_owned(), Some(false))]);
    assert_eq!(glyph(&doc, "11").0, "\u{25A1}");
    assert!(raw_properties(&doc, "11").contains(r#"<x:checked x:val="0"/>"#));
}

#[test]
fn a_foreign_group_beside_a_content_lock_keeps_the_lock() {
    let doc = open(&block(
        r#"<w:id w:val="30"/><w:lock w:val="contentLocked"/><x:group xmlns:x="urn:other"/>"#,
        &labelled("1B000001", &checkbox(11, false, "")),
    ));
    assert_eq!(
        reason(&doc, vec![tick("11", true)]),
        (
            EditFailureCode::Unsupported,
            Some(EditFailureReason::UnknownLock)
        )
    );
    assert_eq!(states(&doc), [("11".to_owned(), Some(false))]);
    let unlocked = open(&block(
        r#"<w:id w:val="30"/><x:group xmlns:x="urn:other"/>"#,
        &labelled("1B000001", &checkbox(11, false, "")),
    ));
    apply(&unlocked, vec![tick("11", true)]);
    assert_eq!(states(&unlocked), [("11".to_owned(), Some(true))]);
}

#[test]
fn a_text_step_with_expect_on_a_box_is_refused_for_its_type() {
    let doc = open(&form(false, false));
    assert_eq!(
        reason(
            &doc,
            vec![
                json!({"op": "setContentControlText", "target": {"kind": "ooxmlId", "ooxmlId": "11"}, "text": "x", "expect": {"text": UNCHECKED}}),
            ]
        ),
        (
            EditFailureCode::Unsupported,
            Some(EditFailureReason::UnsupportedControlType)
        )
    );
}

#[test]
fn a_state_without_a_font_refuses_when_the_other_state_names_one() {
    let asymmetric = checkbox(11, true, "")
        .replace(
            r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
            r#"<w14:checkedState w14:val="0052" w14:font="Wingdings 2"/>"#,
        )
        .replace(
            r#"<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/>"#,
            r#"<w14:uncheckedState w14:val="2610"/>"#,
        );
    let doc = open(&labelled("1B000001", &asymmetric));
    let state = doc.encode_state_as_update_v1();
    let version = doc.version();
    let clear = request(&doc, vec![tick("11", false)]);
    let Err(refusal) = doc.apply_edits(&clear, &UndoSession::new()).unwrap() else {
        panic!("clearing into a fontless state should be refused");
    };
    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
    assert_eq!(
        refusal.failure.reason,
        Some(EditFailureReason::UnsupportedControlType)
    );
    assert!(
        refusal.failure.message.contains("names no font"),
        "{}",
        refusal.failure.message
    );
    assert_eq!(doc.encode_state_as_update_v1(), state);

    let noop = apply(&doc, vec![tick("11", true)]);
    assert!(!noop.applied);
    assert!(!noop.receipts[0].changed);
    assert_eq!(doc.version(), version);

    let cleared = asymmetric.replace(
        r#"<w14:checked w14:val="1"/>"#,
        r#"<w14:checked w14:val="0"/>"#,
    );
    let unchecked = open(&labelled("1B000001", &cleared));
    let noop = apply(&unchecked, vec![tick("11", false)]);
    assert!(!noop.applied);
    assert!(!noop.receipts[0].changed);

    let neither = checkbox(11, false, "")
        .replace(
            r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
            r#"<w14:checkedState w14:val="2612"/>"#,
        )
        .replace(
            r#"<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/>"#,
            r#"<w14:uncheckedState w14:val="2610"/>"#,
        );
    let doc = open(&labelled("1B000001", &neither));
    let (_, formatting) = glyph(&doc, "11");
    apply(&doc, vec![tick("11", true)]);
    assert_eq!(states(&doc), [("11".to_owned(), Some(true))]);
    assert_eq!(glyph(&doc, "11"), (CHECKED.to_owned(), formatting));
}
