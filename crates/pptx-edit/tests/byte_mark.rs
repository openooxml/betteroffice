//! Parts that begin with a byte order mark, and relationships under another prefix than `r`: every
//! edit is saved as in the same deck without them.

use pptx_edit::{
    DeckSession, EditCtx, EditResult, PictureDraft, ShapeDraft, ShapeFill, ShapeRect, SlideSize,
    SlideTransition, TableDraft, TableInsertPosition, TextStyle,
};

const DECK: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/style-matrix-deck.pptx");
const CHART: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/chart-legend.pptx");
const MARK: &[u8] = b"\xEF\xBB\xBF";
const PNG: &[u8] = b"\x89PNG\x0D\x0A\x1A\x0A";
const WHEN: &str = "2026-09-05T14:00:00Z";
const RECT: ShapeRect = ShapeRect {
    x: 914_400,
    y: 914_400,
    width: 1_828_800,
    height: 914_400,
};

type Parts = Vec<(String, Vec<u8>)>;

fn context() -> EditCtx {
    EditCtx::local("test")
}

/// The first two slides; the first one twice where there is no other.
fn slides(session: &DeckSession) -> [String; 2] {
    let slides = session.snapshot().unwrap().slides;
    [0, 1].map(|index| slides[index.min(slides.len() - 1)].id.clone())
}

fn picture(session: &DeckSession, slide: &str) -> EditResult<()> {
    let draft = PictureDraft {
        name: "Logo".to_owned(),
        rect: RECT,
        content_type: "image/png".to_owned(),
        media_bytes: PNG.to_vec(),
    };
    session.add_picture(&context(), slide, &draft).map(drop)
}

/// The other one of the first two layouts.
fn layout(session: &DeckSession, slide: &str) -> EditResult<()> {
    let [one, two] = [1, 2].map(|number| format!("ppt/slideLayouts/slideLayout{number}.xml"));
    let slides = session.snapshot()?.slides;
    let own = slides.iter().find(|it| it.id == slide).unwrap();
    let other = if own.layout_part_path.as_ref() == Some(&one) {
        two
    } else {
        one
    };
    session.set_slide_layout(&context(), slide, &other, &[])
}

fn comment(session: &DeckSession, slide: &str) -> EditResult<()> {
    session
        .add_comment(&context(), slide, "Ada", "A", "Look", WHEN, 0, 0)
        .map(drop)
}

fn table(session: &DeckSession, slide: &str) -> EditResult<()> {
    let draft = TableDraft {
        name: "Table".to_owned(),
        rect: RECT,
        rows: 2,
        columns: 2,
        cells: vec![vec!["a".to_owned(), "b".to_owned()]],
    };
    session.add_table(&context(), slide, &draft).map(drop)
}

/// The deck with notes, a picture, a table and a comment on its first slide.
fn furnished(deck: &[u8]) -> Vec<u8> {
    let session = DeckSession::open(deck, 7).unwrap();
    let slide = &slides(&session)[0];
    session.set_slide_notes(&context(), slide, "Notes").unwrap();
    picture(&session, slide).unwrap();
    table(&session, slide).unwrap();
    comment(&session, slide).unwrap();
    session.save().unwrap()
}

type Act = (
    &'static str,
    fn(&DeckSession, &[String; 2]) -> EditResult<()>,
);

const ACTS: &[Act] = &[
    ("layout", |deck, slides| layout(deck, &slides[0])),
    ("layout and picture", |deck, slides| {
        layout(deck, &slides[0])?;
        picture(deck, &slides[0])
    }),
    ("order", |deck, slides| {
        deck.move_slide(&context(), &slides[1], 0).map(drop)
    }),
    ("duplicate", |deck, slides| {
        deck.duplicate_slide(&context(), &slides[0], 1).map(drop)
    }),
    ("delete", |deck, slides| {
        deck.delete_slide(&context(), &slides[0]).map(drop)
    }),
    ("size", |deck, _| {
        let size = SlideSize {
            width: 9_144_000,
            height: 6_858_000,
        };
        deck.set_slide_size(&context(), size).map(drop)
    }),
    ("text", |deck, _| {
        let slides = deck.snapshot()?.slides;
        let shapes = slides.iter().flat_map(|slide| &slide.shapes);
        for story in shapes.flat_map(|shape| &shape.text_stories) {
            deck.insert_text(&context(), &story.id, 0, "x", &TextStyle::default())?;
        }
        Ok(())
    }),
    ("text box", |deck, slides| {
        let draft = ShapeDraft {
            name: "Box".to_owned(),
            rect: RECT,
            text: "Hello".to_owned(),
            style: TextStyle::default(),
            text_anchor: None,
            autofit: None,
            text_insets: None,
        };
        deck.add_text_box(&context(), &slides[1], &draft).map(drop)
    }),
    ("picture", |deck, slides| picture(deck, &slides[1])),
    ("table", |deck, slides| table(deck, &slides[1])),
    ("table row", |deck, slides| {
        let shapes = &deck.snapshot()?.slides[0].shapes;
        let table = shapes.iter().find(|shape| shape.name == "Table");
        let table = &table.unwrap().id;
        let after = TableInsertPosition::After;
        deck.insert_table_row(&context(), &slides[0], table, 0, after, &[])
            .map(drop)
    }),
    ("rect", |deck, _| {
        for slide in deck.snapshot()?.slides {
            for shape in &slide.shapes {
                deck.set_shape_rect(&context(), &slide.id, &shape.id, RECT)?;
            }
        }
        Ok(())
    }),
    ("transition", |deck, slides| {
        let fade = r#"{"effect":{"type":"fade","throughBlack":false}}"#;
        let fade: SlideTransition = serde_json::from_str(fade).unwrap();
        deck.set_slide_transition(&context(), slides, Some(&fade))
            .map(drop)
    }),
    ("hidden", |deck, slides| {
        deck.set_slide_hidden(&context(), &slides[1], true)
            .map(drop)
    }),
    ("background", |deck, slides| {
        let blue = r##"{"type":"solid","color":{"rgb":"0000FF"}}"##;
        let blue: ShapeFill = serde_json::from_str(blue).unwrap();
        deck.set_slide_background(&context(), &slides[0], Some(&blue))
            .map(drop)
    }),
    ("notes", |deck, slides| {
        deck.set_slide_notes(&context(), &slides[0], "Other notes")
    }),
    ("first notes", |deck, slides| {
        deck.set_slide_notes(&context(), &slides[1], "New notes")
    }),
    ("comment", |deck, slides| comment(deck, &slides[0])),
    ("first comment", |deck, slides| comment(deck, &slides[1])),
    ("reply", |deck, _| {
        let id = &deck.comments()?[0].id;
        deck.reply_to_comment(&context(), id, "Bo", "B", "Yes", WHEN)
            .map(drop)
    }),
    ("no comment", |deck, _| {
        let id = &deck.comments()?[0].id;
        deck.remove_comment(&context(), id).map(drop)
    }),
];

fn is_xml(path: &str) -> bool {
    path.ends_with(".xml") || path.ends_with(".rels")
}

/// The saved parts after the act, and the deck that opens from them.
fn edited(name: &str, act: &Act, bytes: &[u8]) -> Result<(Parts, DeckSession), String> {
    let fail = |step: &str, error: String| format!("{name}, {}: {step}: {error}", act.0);
    let session = DeckSession::open(bytes, 11).map_err(|error| fail("open", error.to_string()))?;
    let slides = slides(&session);
    (act.1)(&session, &slides).map_err(|error| fail("edit", error.to_string()))?;
    let saved = session
        .save()
        .map_err(|error| fail("save", error.to_string()))?;
    let again =
        DeckSession::open(&saved, 12).map_err(|error| fail("open again", error.to_string()))?;
    Ok((ooxml_opc::unzip_parts(&saved).unwrap(), again))
}

#[test]
fn an_edit_in_a_part_with_a_byte_order_mark_moves_no_other_byte() {
    let mut wrong = Vec::new();
    let decks = [furnished(DECK), furnished(CHART)];
    for (source, act) in decks
        .iter()
        .flat_map(|deck| ACTS.iter().map(move |act| (deck, act)))
    {
        let parts = ooxml_opc::unzip_parts(source).unwrap();
        let marked: Vec<_> = parts.iter().filter(|(path, _)| is_xml(path)).collect();
        assert!(marked.len() > 15, "{}", marked.len());
        // The deck with the chart has one layout.
        let Ok((plain, _)) = edited("no mark", act, source) else {
            assert!(act.0.starts_with("layout") && *source == decks[1]);
            continue;
        };
        // Of the deck with ten charts the first part of a kind is enough.
        let kinds = ["chart1.xml", "slide1.xml", "slide1.xml.rels"];
        let single = marked
            .iter()
            .filter(|(path, _)| {
                *source == decks[0] || kinds.iter().any(|kind| path.ends_with(&format!("/{kind}")))
            })
            .map(|(path, _)| vec![path.as_str()]);
        let all = marked.iter().map(|(path, _)| path.as_str()).collect();
        for paths in single.chain([all]) {
            let name = if paths.len() > 1 {
                "all parts"
            } else {
                paths[0]
            };
            let mut parts = parts.clone();
            for (path, bytes) in &mut parts {
                if paths.contains(&path.as_str()) {
                    bytes.splice(0..0, MARK.iter().copied());
                }
            }
            match edited(name, act, &ooxml_opc::rezip_parts(&parts).unwrap()) {
                Err(error) => wrong.push(error),
                Ok((saved, _)) => {
                    assert_eq!(saved.len(), plain.len(), "{name}, {}", act.0);
                    for ((path, saved), (_, plain)) in saved.iter().zip(&plain) {
                        if saved.strip_prefix(MARK).unwrap_or(saved) != plain {
                            wrong.push(format!("{name}, {}: other bytes in {path}", act.0));
                        }
                    }
                }
            }
        }
    }
    assert!(
        wrong.is_empty(),
        "{} of them\n{}",
        wrong.len(),
        wrong.join("\n")
    );
}

/// The text of a part with the relationships prefix written as `r`, its attributes in one order.
fn as_usual(xml: &[u8]) -> String {
    let xml = String::from_utf8(xml.to_vec()).unwrap();
    let xml = xml
        .replace("xmlns:rel=", "xmlns:r=")
        .replace(" rel:", " r:");
    let tags = xml.split_inclusive('>').map(|tag| {
        let mut words: Vec<_> = tag.split(' ').collect();
        words[1..].sort_unstable();
        words.join(" ")
    });
    tags.collect()
}

#[test]
fn a_deck_with_another_prefix_for_relationships_opens_and_is_saved_alike() {
    let source = furnished(DECK);
    let mut parts = ooxml_opc::unzip_parts(&source).unwrap();
    let mut renamed = 0;
    for (path, bytes) in &mut parts {
        if is_xml(path) && !path.ends_with(".rels") {
            let xml = String::from_utf8(bytes.clone()).unwrap();
            renamed += xml.matches(" r:").count();
            let xml = xml
                .replace("xmlns:r=", "xmlns:rel=")
                .replace(" r:", " rel:");
            *bytes = xml.into_bytes();
        }
    }
    assert!(renamed > 7, "{renamed}");
    let other = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut wrong = Vec::new();
    for act in ACTS {
        let (plain, deck) = edited("r", act, &source).unwrap();
        match edited("rel", act, &other) {
            Err(error) => wrong.push(error),
            Ok((saved, again)) => {
                if again.snapshot().unwrap() != deck.snapshot().unwrap() {
                    wrong.push(format!("{}: another deck opens", act.0));
                }
                for ((path, saved), (_, plain)) in saved.iter().zip(&plain) {
                    if is_xml(path) && as_usual(saved) != as_usual(plain) {
                        wrong.push(format!("{}: {path} differs", act.0));
                    }
                }
            }
        }
    }
    assert!(
        wrong.is_empty(),
        "{} of them\n{}",
        wrong.len(),
        wrong.join("\n")
    );
}
