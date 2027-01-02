use std::collections::BTreeMap;

use docx_edit::{
    ChangeTarget, EditCtx, EditingDoc, FormatPolicy, InlineFormatDelta, KeptReason, KeptUnchanged,
    LanguagePatch, MergeDirection, OpError, OpResult, ParaAttrDelta, ParaSelector, Patch, Position,
    RawOp, Receipt, RichRun, SegmentContent, SimpleFormat, StoryRange, TabStop, TableLocator,
};
use yrs::Any;

use super::{open, package, paragraph};

type Write = fn(&EditingDoc, &EditCtx, &str) -> OpResult<()>;

fn first_paragraph(doc: &EditingDoc, story: &str) -> ParaSelector {
    ParaSelector::One(doc.paragraphs(story).unwrap()[0].para_id.clone())
}

fn start(story: &str) -> StoryRange {
    StoryRange::new(story, 0, 2)
}

const WRITES: [(&str, Write); 19] = [
    ("insert_text", |doc, ctx, story| {
        let at = Position::new(story, 1);
        doc.insert_text(ctx, at, "x", FormatPolicy::Inherit)
            .map(drop)
    }),
    ("delete_range", |doc, ctx, story| {
        doc.delete_range(ctx, start(story)).map(drop)
    }),
    ("replace_range", |doc, ctx, story| {
        doc.replace_range(ctx, start(story), "x").map(drop)
    }),
    ("replace_range_rich", |doc, ctx, story| {
        let run = RichRun {
            text: "x".to_owned(),
            attrs: BTreeMap::new(),
        };
        doc.replace_range_rich(ctx, start(story), &[run]).map(drop)
    }),
    ("insert_hard_break", |doc, ctx, story| {
        doc.insert_hard_break(ctx, Position::new(story, 1))
            .map(drop)
    }),
    ("insert_tab", |doc, ctx, story| {
        doc.insert_tab(ctx, Position::new(story, 1)).map(drop)
    }),
    ("split_paragraph", |doc, ctx, story| {
        doc.split_paragraph(ctx, Position::new(story, 1), None)
            .map(drop)
    }),
    ("merge_paragraphs", |doc, ctx, story| {
        let first = doc.paragraphs(story).unwrap()[0].para_id.clone();
        doc.merge_paragraphs(ctx, &first, MergeDirection::Forward)
            .map(drop)
    }),
    ("set_paragraph_attrs", |doc, ctx, story| {
        let delta = ParaAttrDelta {
            alignment: Patch::Set("center".to_owned()),
            ..ParaAttrDelta::default()
        };
        doc.set_paragraph_attrs(ctx, &first_paragraph(doc, story), &delta)
            .map(drop)
    }),
    ("set_paragraph_attr", |doc, _, story| {
        let first = doc.paragraphs(story).unwrap()[0].para_id.clone();
        Ok(doc.set_paragraph_attr(&first, "alignment", Any::from("right"))?)
    }),
    ("set_embed_attrs", |doc, ctx, story| {
        let mark = Position::new(story, "First line".len() as u32);
        let entries = vec![("alignment".to_owned(), Any::from("right"))];
        doc.set_embed_attrs(ctx, mark, entries).map(drop)
    }),
    ("add_tab_stop", |doc, ctx, story| {
        let stop = TabStop {
            pos: 720.0,
            alignment: "left".to_owned(),
            leader: None,
        };
        doc.add_tab_stop(ctx, &first_paragraph(doc, story), &stop)
            .map(drop)
    }),
    ("increase_indent", |doc, ctx, story| {
        doc.increase_indent(ctx, &first_paragraph(doc, story), None)
            .map(drop)
    }),
    ("toggle_format", |doc, ctx, story| {
        doc.toggle_format(ctx, start(story), SimpleFormat::Bold)
            .map(drop)
    }),
    ("format_range", |doc, ctx, story| {
        let delta = InlineFormatDelta {
            italic: Patch::Set(true),
            ..InlineFormatDelta::default()
        };
        doc.format_range(ctx, start(story), &delta).map(drop)
    }),
    ("set_hyperlink", |doc, ctx, story| {
        let link = Any::from_json(r#"{"href":"https://example.com"}"#).unwrap();
        doc.set_hyperlink(ctx, start(story), Some(link)).map(drop)
    }),
    ("clear_formatting", |doc, ctx, story| {
        doc.clear_formatting(ctx, start(story)).map(drop)
    }),
    ("insert_table", |doc, ctx, story| {
        doc.insert_table(ctx, Position::new(story, 1), 1, 1)
            .map(drop)
    }),
    ("insert_embed", |doc, ctx, story| {
        let payload = vec![("src".to_owned(), Any::from("image.png"))];
        doc.insert_embed(ctx, Position::new(story, 1), "image", payload)
            .map(drop)
    }),
];

fn control(id: u32, properties: &str, content: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

fn lines(id: u32) -> String {
    [(id, "First line"), (id + 1, "Second line")]
        .map(|(id, text)| {
            let bold = format!("<w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r>");
            paragraph(&format!("{id:08}"), &bold)
        })
        .concat()
}

/// A document with a control of these properties, and the story in it that is written to.
fn places(lock: &str) -> Vec<(&'static str, Vec<u8>, &'static str, bool)> {
    let cell = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
        lines(20)
    );
    let inside = lines(20) + &control(11, "", &lines(30)) + &lines(40);
    let group = format!("{lock}<w:group/>");
    let section = format!("{lock}<w15:repeatingSection/>");
    let item = control(10, "<w15:repeatingSectionItem/>", &inside);
    [
        ("lines", control(9, lock, &lines(20)), "body:sdt0", false),
        ("cell", control(9, lock, &cell), "body:sdt0:t0:r0c0", false),
        (
            "beside a field",
            control(9, lock, &inside),
            "body:sdt0",
            false,
        ),
        ("field", control(9, lock, &inside), "body:sdt0:sdt0", true),
        (
            "field in a group",
            control(9, &group, &inside),
            "body:sdt0:sdt0",
            true,
        ),
        (
            "beside a field of an item",
            control(9, &section, &item),
            "body:sdt0:sdt0",
            false,
        ),
        (
            "field of an item",
            control(9, &section, &item),
            "body:sdt0:sdt0:sdt0",
            true,
        ),
    ]
    .into_iter()
    .map(|(name, held, story, field)| {
        let body = lines(50) + &held + &lines(60);
        (name, package(&body, false, &[]), story, field)
    })
    .collect()
}

#[test]
fn locked_contents_refuse_every_write_and_a_field_in_them_takes_it() {
    let ctx = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    for (lock, locks) in [
        ("", false),
        ("sdtLocked", false),
        ("contentLocked", true),
        ("sdtContentLocked", true),
    ] {
        let properties = match lock {
            "" => String::new(),
            _ => format!(r#"<w:lock w:val="{lock}"/>"#),
        };
        for (place, source, story, field) in places(&properties) {
            for (name, write) in WRITES {
                for ctx in [ctx.clone(), ctx.clone().suggesting()] {
                    let doc = open(&source);
                    let before = doc.encode_state_as_update_v1();
                    let written = write(&doc, &ctx, story);
                    let case = format!("{place} {lock:?} {name} {:?}", ctx.suggesting);
                    if locks && !field {
                        assert!(
                            matches!(written, Err(OpError::LockedSdt)),
                            "{case}: {written:?}"
                        );
                        assert_eq!(doc.encode_state_as_update_v1(), before, "{case}");
                    } else {
                        assert!(
                            !matches!(written, Err(OpError::LockedSdt)),
                            "{case}: {written:?}"
                        );
                        if ctx.suggesting.is_none() {
                            written.unwrap_or_else(|error| panic!("{case}: {error}"));
                            assert_ne!(doc.encode_state_as_update_v1(), before, "{case}");
                        }
                    }
                }
            }
        }
    }
}

fn lock_contents(doc: &EditingDoc) {
    lock(doc, "contentLocked");
}

/// Gives the control behind the first two lines of the body this lock.
fn lock(doc: &EditingDoc, lock: &str) {
    let lock = RawOp::SetEmbedAttr {
        index: "First line".len() as u32 + "Second line".len() as u32 + 2,
        key: "lock".to_owned(),
        value: Any::from(lock),
    };
    doc.apply_raw_ops("body", vec![lock], &EditCtx::system(""))
        .unwrap();
}

#[test]
fn locked_contents_leave_undo_answers_comments_and_other_people_as_they_are() {
    const STORY: &str = "body:sdt0";
    let direct = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    let (_, source, ..) = places("").swap_remove(0);
    let type_x = |doc: &EditingDoc, ctx: &EditCtx| {
        doc.insert_text(ctx, Position::new(STORY, 1), "x", FormatPolicy::Inherit)
    };
    let text = |doc: &EditingDoc| doc.paragraphs(STORY).unwrap()[0].text.clone();

    let doc = open(&source);
    let peer = EditingDoc::new(4242);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    let mut undo = doc.undo_manager();
    type_x(&doc, &direct).unwrap();
    lock_contents(&doc);
    assert!(matches!(type_x(&doc, &direct), Err(OpError::LockedSdt)));
    assert!(undo.undo());
    assert_eq!(text(&doc), "First line");
    assert!(undo.redo());
    assert_eq!(text(&doc), "Fxirst line");
    let range = StoryRange::new(STORY, 0, 5);
    doc.add_comment(&[range], "Ada", "2026-01-01T00:00:00Z", Any::from("Note"))
        .unwrap();
    peer.delete_range(&direct, start(STORY)).unwrap();
    doc.apply_update_v1(&peer.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(text(&doc), "xrst line");

    for (accept, answered) in [(true, "Fxirst line"), (false, "First line")] {
        let doc = open(&source);
        let id = type_x(&doc, &direct.clone().suggesting())
            .unwrap()
            .revision_ids[0]
            .clone();
        lock_contents(&doc);
        let target = ChangeTarget::Revision(id);
        if accept {
            doc.accept_change(&direct, &target).unwrap();
        } else {
            doc.reject_change(&direct, &target).unwrap();
        }
        assert_eq!(text(&doc), answered);
    }
}

/// The stories of these places and whether a lock of the outer control locks them.
const STORIES: [(&str, &str, bool); 16] = [
    ("lines", "body:sdt0", true),
    ("cell", "body:sdt0:t0:r0c0", true),
    ("beside a field", "body:sdt0", true),
    ("beside a field", "body:sdt0:sdt0", false),
    ("field", "body:sdt0", true),
    ("field", "body:sdt0:sdt0", false),
    ("field in a group", "body:sdt0", true),
    ("field in a group", "body:sdt0:sdt0", false),
    ("beside a field of an item", "body:sdt0:sdt0", true),
    ("beside a field of an item", "body:sdt0:sdt0:sdt0", false),
    ("field of an item", "body:sdt0:sdt0", true),
    ("field of an item", "body:sdt0:sdt0:sdt0", false),
    ("lines", "body", false),
    ("cell", "body", false),
    ("field", "body", false),
    ("field of an item", "body", false),
];

/// Whether each text of `story` carries `key`.
fn carried(doc: &EditingDoc, story: &str, key: &str) -> Vec<bool> {
    let segments = doc.story_segments(story).unwrap();
    segments
        .into_iter()
        .filter(|segment| matches!(segment.content, SegmentContent::Text(_)))
        .map(|segment| !matches!(segment.attributes.get(key), None | Some(Any::Null)))
        .collect()
}

#[test]
fn a_format_over_a_selection_reaches_its_open_text_and_counts_the_locked_paragraphs() {
    type Format = fn(&EditingDoc, &EditCtx, StoryRange) -> OpResult<(Receipt, KeptUnchanged)>;
    // The name, the attribute, whether the text has it before and after the first and the second time.
    let formats: [(&str, &str, [bool; 3], Format); 3] = [
        (
            "toggle",
            "italic",
            [false, true, false],
            |doc, ctx, range| doc.toggle_format_keeping(ctx, range, SimpleFormat::Italic),
        ),
        (
            "format",
            "italic",
            [false, true, true],
            |doc, ctx, range| {
                let delta = InlineFormatDelta {
                    italic: Patch::Set(true),
                    ..InlineFormatDelta::default()
                };
                doc.format_range_keeping(ctx, range, &delta)
            },
        ),
        ("clear", "bold", [true, false, false], |doc, ctx, range| {
            doc.clear_formatting_keeping(ctx, range)
        }),
    ];
    let direct = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    for lock in ["", "sdtLocked", "contentLocked", "sdtContentLocked"] {
        let locks = lock.ends_with("ontentLocked");
        let properties = match lock {
            "" => String::new(),
            _ => format!(r#"<w:lock w:val="{lock}"/>"#),
        };
        for (place, source, ..) in places(&properties) {
            let stories: Vec<_> = STORIES.iter().filter(|(name, ..)| *name == place).collect();
            let locked = stories.iter().filter(|(.., locked)| *locked).count();
            let open_inside = stories
                .iter()
                .any(|(_, story, locked)| !locked && *story != "body");
            for (name, key, states, format) in &formats {
                for ctx in [direct.clone(), direct.clone().suggesting()] {
                    // From the document, and from the locked story itself.
                    let inner = stories.iter().find(|(.., locked)| *locked).unwrap().1;
                    for from in ["body", inner] {
                        let case = format!("{lock:?} {place}, {name} from {from}");
                        let doc = open(&source);
                        let mut undo = doc.undo_manager();
                        let range = StoryRange::new(from, 0, doc.story_len(from).unwrap());
                        let assert_state = |step: usize| {
                            for (_, story, in_lock) in &stories {
                                if *story == "body" && from != "body" {
                                    continue;
                                }
                                let step = if locks && *in_lock { 0 } else { step };
                                let texts = carried(&doc, story, key);
                                assert!(!texts.is_empty(), "{case}: {story}");
                                let wanted = vec![states[step]; texts.len()];
                                assert_eq!(texts, wanted, "{case}: {story} after {step}");
                            }
                        };
                        assert_state(0);
                        let before = doc.encode_state_as_update_v1();
                        let first = format(&doc, &ctx, range.clone());
                        if locks && from != "body" && !open_inside {
                            assert!(matches!(first, Err(OpError::LockedSdt)), "{case}");
                            assert_eq!(doc.encode_state_as_update_v1(), before, "{case}");
                            continue;
                        }
                        let (_, kept) = first.unwrap_or_else(|error| panic!("{case}: {error}"));
                        let lines = match place {
                            "lines" | "cell" => 2,
                            _ => 4,
                        };
                        let counted = kept.get(&KeptReason::Locked).copied();
                        assert_eq!(counted, (locks && locked > 0).then_some(lines), "{case}");
                        assert_state(1);
                        if ctx.suggesting.is_none() {
                            assert!(undo.undo(), "{case}");
                            assert_state(0);
                            assert!(undo.redo(), "{case}");
                        }
                        format(&doc, &ctx, range).unwrap();
                        assert_state(2);
                    }
                }
            }
        }
    }
}

#[test]
fn the_value_of_a_control_in_locked_contents_can_be_set_and_a_picture_there_cannot() {
    let (_, source, story, _) = places(r#"<w:lock w:val="contentLocked"/>"#).swap_remove(0);
    let doc = open(&source);
    let put = |kind: &str, payload: Vec<(String, Any)>| RawOp::InsertEmbed {
        index: 0,
        kind: kind.to_owned(),
        payload,
        attrs: Default::default(),
    };
    let named = |key: &str, value: &str| (key.to_owned(), Any::from(value));
    let embeds = vec![
        put("sdt", vec![named("sdtType", "date")]),
        put("image", vec![named("src", "image.png")]),
    ];
    let ctx = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    doc.apply_raw_ops(story, embeds, &ctx).unwrap();
    let size = vec![("width".to_owned(), Any::from(40.0))];
    let picture = doc.set_embed_attrs(&ctx, Position::new(story, 0), size);
    assert!(matches!(picture, Err(OpError::LockedSdt)), "{picture:?}");
    let value = vec![named("value", "2026-01-02")];
    doc.set_embed_attrs(&ctx, Position::new(story, 1), value)
        .unwrap();
}

#[test]
fn a_row_with_a_locked_control_takes_its_lock_along_when_rows_change_places() {
    const LOCKED: &str = "body:t0:r0c0:sdt0";
    let row = |content: &str| {
        format!(
            r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{content}</w:tc></w:tr>"#
        )
    };
    let held = control(9, r#"<w:lock w:val="contentLocked"/>"#, &lines(20)) + &lines(30);
    let body = format!(
        r#"{}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{}{}</w:tbl>{}"#,
        lines(50),
        row(&held),
        row(&lines(40)),
        lines(60)
    );
    let doc = open(&package(&body, false, &[]));
    let ctx = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    let assert_locked = |step: &str| {
        for (story, locked) in [
            (LOCKED, true),
            ("body:t0:r0c0", false),
            ("body:t0:r1c0", false),
        ] {
            let typed = doc.insert_text(&ctx, Position::new(story, 2), "x", FormatPolicy::Inherit);
            let refused = matches!(typed, Err(OpError::LockedSdt));
            assert_eq!(refused, locked, "{story} {step}: {typed:?}");
        }
    };
    assert_locked("before");
    let mut undo = doc.undo_manager();
    doc.reorder_rows(&ctx, &TableLocator::new("body", 0), &[1, 0])
        .unwrap();
    assert!(undo.undo());
    assert_locked("after an undo");
    doc.reorder_rows(&ctx, &TableLocator::new("body", 0), &[1, 0])
        .unwrap();
    assert_locked("in its new place");
}

#[test]
fn a_range_of_open_text_is_never_refused_and_counts_only_what_would_change() {
    let (_, source, story, _) = places(r#"<w:lock w:val="contentLocked"/>"#).swap_remove(0);
    let doc = open(&source);
    let ctx = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    // From the end of the line before the control to the start of the line behind it.
    let lines = "First line".len() as u32 + "Second line".len() as u32 + 2;
    let over = StoryRange::new("body", lines - 1, lines + 1);
    let (_, kept) = doc
        .toggle_format_keeping(&ctx, over, SimpleFormat::Italic)
        .unwrap();
    assert_eq!(kept.get(&KeptReason::Locked), Some(&2));
    assert_eq!(carried(&doc, story, "italic"), [false, false]);

    let language = |lang: &str, east: Option<&str>| InlineFormatDelta {
        language: Patch::Set(LanguagePatch {
            latin: Patch::Set(lang.to_owned()),
            east_asia: east.map_or(Patch::Keep, |east| Patch::Set(east.to_owned())),
            ..LanguagePatch::default()
        }),
        ..InlineFormatDelta::default()
    };
    let doc = open(&source);
    let whole = || StoryRange::new("body", 0, doc.story_len("body").unwrap());
    lock(&doc, "");
    doc.format_range(&ctx, whole(), &language("en-US", Some("ja-JP")))
        .unwrap();
    lock(&doc, "contentLocked");
    for (lang, counted) in [("en-US", None), ("de-DE", Some(&2))] {
        let (_, kept) = doc
            .format_range_keeping(&ctx, whole(), &language(lang, None))
            .unwrap();
        assert_eq!(kept.get(&KeptReason::Locked), counted, "{lang}");
    }
}

#[test]
fn a_paragraph_format_over_a_selection_reaches_its_open_cells_and_controls() {
    type Format = fn(&EditingDoc, &EditCtx, &ParaSelector) -> OpResult<Receipt>;
    let formats: [(&str, &str, Format); 2] = [
        ("alignment", "alignment", |doc, ctx, paragraphs| {
            let delta = ParaAttrDelta {
                alignment: Patch::Set("center".to_owned()),
                ..ParaAttrDelta::default()
            };
            doc.set_paragraph_attrs(ctx, paragraphs, &delta)
        }),
        ("indent", "indentLeft", |doc, ctx, paragraphs| {
            doc.increase_indent(ctx, paragraphs, None)
        }),
    ];
    let direct = EditCtx::local("Ada", "2026-01-01T00:00:00Z");
    for lock in ["", "sdtLocked", "contentLocked", "sdtContentLocked"] {
        let locks = lock.ends_with("ontentLocked");
        let properties = match lock {
            "" => String::new(),
            _ => format!(r#"<w:lock w:val="{lock}"/>"#),
        };
        for (place, source, ..) in places(&properties) {
            for (name, key, format) in &formats {
                for ctx in [direct.clone(), direct.clone().suggesting()] {
                    let case = format!("{lock:?} {place} {name} {:?}", ctx.suggesting);
                    let doc = open(&source);
                    let mut undo = doc.undo_manager();
                    let changed = |story: &str| -> Vec<bool> {
                        let segments = doc.story_segments(story).unwrap();
                        let marks = segments.into_iter().filter_map(|segment| {
                            let SegmentContent::Pilcrow(mark) = segment.content else {
                                return None;
                            };
                            Some(
                                mark.values
                                    .get(*key)
                                    .is_some_and(|value| *value != Any::Null),
                            )
                        });
                        marks.collect()
                    };
                    let whole = StoryRange::new("body", 0, doc.story_len("body").unwrap());
                    format(&doc, &ctx, &ParaSelector::Range(whole)).unwrap();
                    for (_, story, in_lock) in STORIES.iter().filter(|(at, ..)| *at == place) {
                        let marks = changed(story);
                        assert!(!marks.is_empty(), "{case} {story}");
                        let wanted = !(locks && *in_lock);
                        assert_eq!(marks, vec![wanted; marks.len()], "{case} {story}");
                    }
                    if ctx.suggesting.is_none() {
                        assert!(undo.undo(), "{case}");
                        for (_, story, _) in STORIES.iter().filter(|(at, ..)| *at == place) {
                            assert!(!changed(story).contains(&true), "{case} {story}, undone");
                        }
                        assert!(!undo.undo(), "{case}: one step");
                    }
                }
            }
        }
    }
}
