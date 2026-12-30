//! Saving a session whose `w14:checkbox` controls were ticked or cleared: the file is the source
//! with the state, the character and the font of those boxes changed.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use std::collections::{BTreeMap, HashMap};

use docx_edit::content_controls::{ContentControlsOptions, ControlValue};
use docx_edit::save::session::{SessionSaveError, Unsupported};
use docx_edit::{
    EditCtx, EditRequest, EditingDoc, FormatPolicy, Position, SegmentContent, UndoSession,
    seed_from_docx,
};
use fixture::{Package, para, run};
use serde_json::json;
use yrs::Any;

const FONT: &str = r#"<w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/>"#;
const LABEL: &str = r#"<w:r w:rsidR="00A1B2C3"><w:rPr><w:noProof/><w:lang w:val="fr-FR"/></w:rPr><w:t xml:space="preserve"> Yes</w:t></w:r>"#;

/// A box as Word writes it, with more properties of its own and the fonts of both states.
fn boxed(id: u32, checked: bool, properties: &str, fonts: [&str; 2]) -> String {
    let (state, glyph) = if checked { (1, '☒') } else { (0, '☐') };
    let [on, off] = fonts;
    let run = FONT.replace("MS Gothic", fonts[usize::from(!checked)]);
    format!(
        concat!(
            r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/>{properties}<w14:checkbox>"#,
            r#"<w14:checked w14:val="{state}"/><w14:checkedState w14:val="2612" w14:font="{on}"/>"#,
            r#"<w14:uncheckedState w14:val="2610" w14:font="{off}"/></w14:checkbox></w:sdtPr>"#,
            r#"<w:sdtContent><w:r w:rsidRPr="00D4E5F6"><w:rPr>{run}<w:color w:val="FF0000"/>"#,
            r#"</w:rPr><w:t>{glyph}</w:t></w:r></w:sdtContent></w:sdt>"#
        ),
        id = id,
        properties = properties,
        state = state,
        on = on,
        off = off,
        run = run,
        glyph = glyph,
    )
}

const GOTHIC: [&str; 2] = ["MS Gothic", "MS Gothic"];

fn plain(id: u32, checked: bool) -> String {
    boxed(id, checked, "", GOTHIC)
}

fn cell(content: &str) -> String {
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{content}</w:tc></w:tr></w:tbl>"#
    )
}

/// Box 11 in a body paragraph, boxes 12 and 13 in one paragraph of a cell.
fn form(body: bool, yes: bool, no: bool) -> String {
    format!(
        "{}{}{}",
        para("1B000001", &format!("{}{LABEL}", plain(11, body))),
        cell(&para(
            "1B000002",
            &format!("{}{LABEL}{}{LABEL}", plain(12, yes), plain(13, no))
        )),
        para("1B000003", &run("End")),
    )
}

fn open(source: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(4242);
    seed_from_docx(&doc, source).unwrap();
    doc
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

/// The parts of `source` with the body `body`.
fn expected(source: &[u8], before: &str, after: &str) -> BTreeMap<String, Vec<u8>> {
    let mut parts = parts(source);
    let xml = String::from_utf8(parts["word/document.xml"].clone()).unwrap();
    assert_eq!(xml.matches(before).count(), 1);
    parts.insert(
        "word/document.xml".to_owned(),
        xml.replace(before, after).into_bytes(),
    );
    parts
}

#[track_caller]
fn assert_saves(doc: &EditingDoc, source: &[u8], before: &str, after: &str) {
    let saved = doc.save_docx().unwrap_or_else(|error| panic!("{error}"));
    let (saved, expected) = (parts(&saved.bytes), expected(source, before, after));
    let text = |parts: &BTreeMap<String, Vec<u8>>| {
        String::from_utf8(parts["word/document.xml"].clone()).unwrap()
    };
    assert_eq!(text(&saved), text(&expected));
    assert!(saved == expected, "another part changed");
}

/// Each box's state by `w:id`.
fn states(doc: &EditingDoc) -> BTreeMap<String, bool> {
    doc.list_content_controls(&ContentControlsOptions::default())
        .unwrap()
        .content
        .controls
        .into_iter()
        .filter_map(|control| match control.value {
            ControlValue::Checkbox { checked } => Some((control.metadata.ooxml_id?, checked)),
            _ => None,
        })
        .collect()
}

#[derive(Clone, Copy, Debug)]
enum Way {
    /// The value a person's click or `set_content_control_value` writes.
    Value,
    /// A `setCheckbox` step.
    Step,
}

const WAYS: [Way; 2] = [Way::Value, Way::Step];

fn tick(doc: &EditingDoc, undo: &UndoSession, way: Way, id: u32, checked: bool) {
    match way {
        Way::Value => {
            let (story, at) = place(doc, id);
            tick_at(doc, &story, at, checked);
        }
        Way::Step => {
            let request: EditRequest = serde_json::from_value(json!({
                "expectVersion": doc.version().as_str(),
                "steps": [{
                    "op": "setCheckbox",
                    "target": {"kind": "ooxmlId", "ooxmlId": id.to_string()},
                    "checked": checked,
                }],
            }))
            .unwrap();
            doc.apply_edits(&request, undo)
                .unwrap()
                .unwrap_or_else(|refusal| panic!("refused: {refusal:?}"));
        }
    }
}

fn tick_at(doc: &EditingDoc, story: &str, at: u32, checked: bool) {
    let value = Any::from(HashMap::from([
        ("kind".to_owned(), Any::from("checkbox")),
        ("checked".to_owned(), Any::Bool(checked)),
    ]));
    doc.set_embed_attrs(
        &EditCtx::local("", ""),
        Position::new(story, at),
        vec![("value".to_owned(), value)],
    )
    .unwrap();
}

/// The story and index of the control with `w:id` `id`.
fn place(doc: &EditingDoc, id: u32) -> (String, u32) {
    let id = Any::Number(f64::from(id));
    for story in ["body", "body:t0:r0c0"] {
        let mut at = 0;
        let Ok(segments) = doc.story_segments(story) else {
            continue;
        };
        for segment in segments {
            match segment.content {
                SegmentContent::Text(text) => at += text.encode_utf16().count() as u32,
                SegmentContent::OtherEmbed { payload, .. } if payload.get("id") == Some(&id) => {
                    return (story.to_owned(), at);
                }
                _ => at += 1,
            }
        }
    }
    panic!("no control {id:?}")
}

fn refusal(doc: &EditingDoc) -> Unsupported {
    match doc.save_docx() {
        Err(SessionSaveError::Unsupported(refusal)) => refusal,
        other => panic!("not refused: {other:?}"),
    }
}

#[test]
fn a_ticked_box_changes_only_its_own_bytes() {
    let before = form(false, false, false);
    let source = Package::new(&before).bytes();
    for way in WAYS {
        for (ids, after) in [
            (&[11][..], form(true, false, false)),
            (&[12], form(false, true, false)),
            (&[13], form(false, false, true)),
            (&[12, 13], form(false, true, true)),
            (&[11, 12, 13], form(true, true, true)),
        ] {
            let doc = open(&source);
            let undo = UndoSession::new();
            for id in ids {
                tick(&doc, &undo, way, *id, true);
            }
            assert_saves(&doc, &source, &before, &after);
            let reopened = open(&doc.save_docx().unwrap().bytes);
            assert_eq!(states(&reopened), states(&doc), "{way:?} {ids:?}");
        }
    }
}

#[test]
fn clearing_a_ticked_box_gives_back_the_source() {
    let source = Package::new(&form(false, false, false)).bytes();
    for way in WAYS {
        for id in [11, 12] {
            let doc = open(&source);
            let undo = UndoSession::new();
            tick(&doc, &undo, way, id, true);
            tick(&doc, &undo, way, id, false);
            assert_eq!(parts(&doc.save_docx().unwrap().bytes), parts(&source));
        }
    }
}

#[test]
fn the_font_of_the_new_state_replaces_the_old_one() {
    let fonts = ["Segoe UI Symbol", "MS Gothic"];
    let form = |checked| {
        para(
            "1B000001",
            &format!("{}{LABEL}", boxed(11, checked, "", fonts)),
        )
    };
    let source = Package::new(&form(false)).bytes();
    for way in WAYS {
        let doc = open(&source);
        tick(&doc, &UndoSession::new(), way, 11, true);
        assert_saves(&doc, &source, &form(false), &form(true));
    }
}

#[test]
fn a_tick_saves_after_an_undo_and_beside_an_edit_elsewhere() {
    let before = form(false, false, false);
    let source = Package::new(&before).bytes();
    for id in [11, 12] {
        let doc = open(&source);
        let undo = UndoSession::new();
        undo.track(&doc);
        tick(&doc, &undo, Way::Step, id, true);
        let ticked = doc.save_docx().unwrap().bytes;
        assert_eq!(states(&open(&ticked)), states(&doc));
        assert!(undo.undo());
        assert_eq!(parts(&doc.save_docx().unwrap().bytes), parts(&source));

        tick(&doc, &undo, Way::Value, id, true);
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", doc.story_len("body").unwrap() - 1),
            "ing",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let after = form(id == 11, id == 12, false).replace("End", "Ending");
        assert_saves(&doc, &source, &before, &after);
    }
}

#[test]
fn a_tick_of_another_person_saves_in_both_sessions() {
    let before = form(false, false, false);
    let source = Package::new(&before).bytes();
    for way in WAYS {
        let (doc, joined) = (open(&source), EditingDoc::new(77));
        joined.join_seeded(&doc, source.clone().into(), 7).unwrap();
        tick(&joined, &UndoSession::new(), way, 11, true);
        tick(&doc, &UndoSession::new(), way, 13, true);
        joined
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        doc.apply_update_v1(&joined.encode_state_as_update_v1())
            .unwrap();
        for session in [&doc, &joined] {
            assert_saves(session, &source, &before, &form(true, false, true));
        }
    }
}

#[test]
fn a_box_bound_to_data_or_edited_beside_text_stays_refused() {
    let bound = r#"<w:dataBinding w:xpath="/a" w:storeItemID="{0}"/>"#;
    let body = |properties| {
        let content = format!("{}{LABEL}", boxed(11, false, properties, GOTHIC));
        [
            para("1B000001", &content),
            cell(&para("1B000002", &content)),
        ]
        .concat()
    };
    let source = Package::new(&para(
        "1B000001",
        &format!("{}{LABEL}", boxed(11, false, bound, GOTHIC)),
    ))
    .bytes();
    let doc = open(&source);
    tick(&doc, &UndoSession::new(), Way::Value, 11, true);
    assert!(matches!(refusal(&doc), Unsupported::Paragraph { ref kind, .. } if kind == "sdt"));

    let source = Package::new(&body("").replacen(r#"w:id w:val="11""#, r#"w:id w:val="12""#, 1));
    let doc = open(&source.bytes());
    tick(&doc, &UndoSession::new(), Way::Value, 12, true);
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 1),
        "!",
        FormatPolicy::Inherit,
    )
    .unwrap();
    assert!(matches!(refusal(&doc), Unsupported::Paragraph { ref kind, .. } if kind == "sdt"));
}

/// Boxes as other programs and older files write them, each unchecked and once ticked.
#[test]
fn a_tick_keeps_what_stands_in_and_around_the_box() {
    let around = |control: &str| {
        para(
            "1B000001",
            &format!(
                concat!(
                    r#"<w:bookmarkStart w:id="5" w:name="_GoBack"/><w:proofErr w:type="spellStart"/>"#,
                    r#"{}<w:proofErr w:type="spellEnd"/>{}<w:bookmarkEnd w:id="5"/>"#
                ),
                control, LABEL
            ),
        )
    };
    let box_with = |state: &str, properties: &str, look: &str, glyph: char| {
        format!(
            concat!(
                r#"<w:sdt><w:sdtPr><w:id w:val="11"/>{}<w14:checkbox>{}"#,
                r#"<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>"#,
                r#"<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>"#,
                r#"</w:sdtPr><w:sdtEndPr/><w:sdtContent><w:r>{}<w:t>{}</w:t></w:r></w:sdtContent></w:sdt>"#
            ),
            properties, state, look, glyph
        )
    };
    let fonts = r#"<w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic" w:eastAsia="MS Gothic"/>"#;
    let [off, on] = [0, 1].map(|state| format!(r#"<w14:checked w14:val="{state}"/>"#));
    let look = format!("<w:rPr><w:b/>{fonts}</w:rPr>");
    let word = r#"<w14:checked w14:val="false"/>"#;
    let locked = r#"<w:lock w:val="sdtLocked"/>"#;
    for (state, properties) in [(off.as_str(), ""), (word, ""), (off.as_str(), locked)] {
        let before = around(&box_with(state, properties, &look, '☐'));
        let after = around(&box_with(&on, properties, &look, '☒'));
        let source = Package::new(&before).bytes();
        for way in WAYS {
            let doc = open(&source);
            let undo = UndoSession::new();
            tick(&doc, &undo, way, 11, true);
            assert_saves(&doc, &source, &before, &after);
            tick(&doc, &undo, way, 11, false);
            assert_eq!(parts(&doc.save_docx().unwrap().bytes), parts(&source));
        }
    }
    // As LibreOffice writes it.
    let empty = |control: String| {
        control.replacen(
            "<w:sdtContent>",
            "<w:sdtContent><w:r><w:rPr></w:rPr></w:r>",
            1,
        )
    };
    let before = around(&empty(box_with(&off, "", &look, '☐')));
    let after = around(&empty(box_with(&on, "", &look, '☒')));
    let source = Package::new(&before).bytes();
    let doc = open(&source);
    tick(&doc, &UndoSession::new(), Way::Value, 11, true);
    assert_saves(&doc, &source, &before, &after);

    let before = around(&box_with(&off, "", "", '☐'));
    let source = Package::new(&before).bytes();
    let doc = open(&source);
    tick(&doc, &UndoSession::new(), Way::Value, 11, true);
    let saved = parts(&doc.save_docx().unwrap().bytes);
    let xml = String::from_utf8(saved["word/document.xml"].clone()).unwrap();
    assert!(xml.contains(r#"<w14:checked w14:val="1"/>"#) && xml.contains("<w:t>☒</w:t>"));
    assert!(
        xml.contains(r#"w:ascii="MS Gothic""#) && xml.contains(LABEL),
        "{xml}"
    );
    assert_eq!(states(&open(&doc.save_docx().unwrap().bytes)), states(&doc));
}

#[test]
fn many_ticks_and_a_save_between_them() {
    let body = |ticked: usize| -> String {
        (0..40)
            .map(|at| {
                let id = format!("1C{at:06X}");
                para(
                    &id,
                    &format!("{}{LABEL}", plain(at as u32 + 1, at < ticked)),
                )
            })
            .collect()
    };
    let source = Package::new(&body(0)).bytes();
    for way in WAYS {
        let doc = open(&source);
        let undo = UndoSession::new();
        undo.track(&doc);
        for at in 1..=40 {
            tick(&doc, &undo, way, at, true);
            if at % 13 == 0 || at == 40 {
                assert_saves(&doc, &source, &body(0), &body(at as usize));
            }
        }
    }
}

#[test]
fn a_box_that_shows_a_symbol_of_a_font_stays_refused() {
    let control = boxed(11, false, "", ["Wingdings", "Wingdings"])
        .replace(
            "<w:t>☐</w:t>",
            r#"<w:sym w:font="Wingdings" w:char="F0A8"/>"#,
        )
        .replace(r#"w14:val="2612""#, r#"w14:val="00FE""#)
        .replace(r#"w14:val="2610""#, r#"w14:val="00A8""#);
    let body = para("1B000001", &format!("{control}{LABEL}"));
    let source =
        Package::new(&[body.clone(), cell(&body.replace("1B000001", "1B000002"))].concat());
    let source = source.bytes();
    let doc = open(&source);
    tick(&doc, &UndoSession::new(), Way::Value, 11, true);
    assert!(matches!(refusal(&doc), Unsupported::Paragraph { ref kind, .. } if kind == "sdt"));
}

/// The run's font comes from the theme, which resolves to the very font the states name.
#[test]
fn the_font_of_a_state_is_named_where_a_theme_font_goes() {
    const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
    let theme = concat!(
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T">"#,
        r#"<a:themeElements><a:fontScheme name="F"><a:majorFont><a:latin typeface="Cambria"/>"#,
        r#"</a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>"#,
        r#"</a:themeElements></a:theme>"#
    );
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr></w:style></w:styles>"#
    );
    let look =
        r#"<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>"#;
    for (fonts, named) in [(["Calibri", "Calibri"], true), (["", ""], false)] {
        let control = boxed(11, false, "", fonts)
            .replace(&FONT.replace("MS Gothic", fonts[1]), look)
            .replace(r#" w14:font="""#, "");
        let before = para("1B000001", &format!("{control}{LABEL}"));
        let source = Package::new(&before)
            .styles(&styles)
            .part("theme/theme1.xml", "rIdTheme", "theme", "theme", theme)
            .bytes();
        let doc = open(&source);
        tick(&doc, &UndoSession::new(), Way::Value, 11, true);
        let saved = parts(&doc.save_docx().unwrap().bytes);
        let xml = String::from_utf8(saved["word/document.xml"].clone()).unwrap();
        assert!(xml.contains("<w:t>☒</w:t>") && xml.contains(LABEL), "{xml}");
        assert_eq!(xml.contains(r#"w:ascii="Calibri""#), named, "{xml}");
        assert_eq!(xml.contains(r#"w:hAnsi="Calibri""#), named, "{xml}");
        assert_eq!(xml.contains("w:asciiTheme"), !named, "{xml}");
        assert!(xml.contains(r#"w:cstheme="minorBidi""#), "{xml}");
    }
}

#[test]
fn a_box_with_locked_content_stays_refused() {
    for lock in ["contentLocked", "sdtContentLocked"] {
        let lock = format!(r#"<w:lock w:val="{lock}"/>"#);
        let content = format!("{}{LABEL}", boxed(11, false, &lock, GOTHIC));
        let body = para("1B000001", &content);
        let doc = open(&Package::new(&body).bytes());
        tick(&doc, &UndoSession::new(), Way::Value, 11, true);
        assert!(matches!(refusal(&doc), Unsupported::Paragraph { ref kind, .. } if kind == "sdt"));
        let doc = open(&Package::new(&cell(&body)).bytes());
        tick(&doc, &UndoSession::new(), Way::Value, 11, true);
        assert_eq!(refusal(&doc), Unsupported::NestedParagraph);
    }
}

#[test]
fn a_control_around_the_box_that_locks_or_binds_its_content_refuses() {
    let around = |properties: &str| {
        let box_and_label = para("1B000001", &format!("{}{LABEL}", plain(11, false)));
        format!(
            r#"<w:sdt><w:sdtPr><w:id w:val="70"/>{properties}</w:sdtPr><w:sdtContent>{box_and_label}</w:sdtContent></w:sdt>"#
        )
    };
    for (properties, saves) in [
        ("", true),
        (r#"<w:lock w:val="sdtLocked"/>"#, true),
        (r#"<w:lock w:val="sdtContentLocked"/><w:group/>"#, true),
        (r#"<w:lock w:val="contentLocked"/>"#, false),
        (r#"<w:lock w:val="sdtContentLocked"/>"#, false),
        (
            r#"<w:dataBinding w:xpath="/a" w:storeItemID="{0}"/>"#,
            false,
        ),
    ] {
        for body in [around(properties), cell(&around(properties))] {
            let source = Package::new(&[body, para("1B000009", &run("End"))].concat()).bytes();
            let doc = open(&source);
            let (story, at) = (doc.list_stories().stories.into_iter())
                .find_map(|story| {
                    let segments = doc.story_segments(&story.story).ok()?;
                    let [first, ..] = segments.as_slice() else {
                        return None;
                    };
                    let id = Any::Number(11.0);
                    matches!(&first.content, SegmentContent::OtherEmbed { payload, .. } if payload.get("id") == Some(&id))
                        .then_some((story.story, 0))
                })
                .unwrap();
            tick_at(&doc, &story, at, true);
            if saves {
                let saved = open(&doc.save_docx().unwrap().bytes);
                assert_eq!(states(&saved), states(&doc), "{properties}");
            } else {
                assert_eq!(refusal(&doc), Unsupported::NestedParagraph, "{properties}");
            }
        }
    }
}

#[test]
fn suggested_formatting_in_the_paragraph_refuses() {
    let change = r#"<w:rPrChange w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr>"#;
    let label = LABEL.replace("</w:rPr>", change);
    let own = plain(11, false).replace("</w:rPr>", change);
    for content in [
        format!("{}{label}", plain(11, false)),
        format!("{own}{LABEL}"),
    ] {
        let doc = open(&Package::new(&para("1B000001", &content)).bytes());
        tick(&doc, &UndoSession::new(), Way::Value, 11, true);
        assert!(matches!(refusal(&doc), Unsupported::Paragraph { .. }));
    }
}
