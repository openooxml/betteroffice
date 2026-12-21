use docx_edit::{OpError, RawOp};

const ID: &str = "1A000001";
const START: &str = r#"<w:bookmarkStart w:id="9" w:name="mark"/>"#;
const END: &str = r#"<w:bookmarkEnd w:id="9"/>"#;
const FONT: &str =
    r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/></w:rPr>"#;

fn ctx() -> EditCtx {
    EditCtx::local("Editor", "2026-01-01T00:00:00Z")
}

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn insert(doc: &EditingDoc, index: u32, text: &str) {
    let type_text = |text: &str| {
        doc.insert_text(
            &ctx(),
            Position::new("body", index),
            text,
            FormatPolicy::Inherit,
        )
    };
    match type_text(text) {
        Ok(_) => {}
        Err(OpError::TextContainsBreak) => {
            let len = text.encode_utf16().count();
            type_text(&"x".repeat(len)).unwrap();
            let first = doc.story_segments("body").unwrap().remove(0);
            let attrs = first
                .attributes
                .into_iter()
                .map(|(key, value)| (key.into(), value))
                .collect();
            doc.apply_raw_ops(
                "body",
                vec![
                    RawOp::Delete {
                        index,
                        len: len as u32,
                    },
                    RawOp::Insert {
                        index,
                        text: text.to_owned(),
                        attrs,
                    },
                ],
                &ctx(),
            )
            .unwrap();
        }
        Err(error) => panic!("{error:?}"),
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Edit {
    Start,
    Middle,
    End,
    Replace,
    Delete,
}

impl Edit {
    fn apply(self, source: &[u8], text: &str) -> EditingDoc {
        let doc = open(source);
        let end = doc.paragraph_mark_position(ID).unwrap().index;
        let index = match self {
            Self::Start => 0,
            Self::Middle => 1,
            Self::End => end,
            Self::Replace | Self::Delete => {
                doc.delete_range(&ctx(), StoryRange::new("body", 0, end))
                    .unwrap();
                0
            }
        };
        if self != Self::Delete {
            insert(&doc, index, text);
        }
        doc
    }
}

fn cases() -> Vec<(String, bool)> {
    let mut cases: Vec<_> = ('\0'..='\u{1f}')
        .chain([
            '\u{ad}', '\u{2011}', '\u{f000}', '\u{f020}', '\u{f8ff}', '\u{fffe}', '\u{ffff}',
        ])
        .map(|ch| (ch.to_string(), false))
        .collect();
    cases.extend(
        ('\u{7f}'..='\u{a0}')
            .chain('\u{200b}'..='\u{2010}')
            .chain([
                '\u{2028}',
                '\u{2029}',
                '\u{d7ff}',
                '\u{e000}',
                '\u{efff}',
                '\u{f900}',
                '\u{fdd0}',
                '\u{feff}',
                '\u{fffd}',
                '\u{10000}',
                '\u{1fffe}',
                '\u{10ffff}',
                '😀',
                '\u{301}',
            ])
            .map(|ch| (ch.to_string(), true)),
    );
    cases.extend(
        ["]]>", "]]", "&<\"'", " ", "  ", " X", "X ", "a  b"].map(|text| (text.to_owned(), true)),
    );
    cases
}

fn sources(run: &str) -> [Vec<u8>; 3] {
    [
        run.to_owned(),
        format!("{START}{run}{END}"),
        format!("{START}{END}{run}"),
    ]
    .map(|content| Package::new(&para(ID, &content)).bytes())
}

fn for_each_case(mut check: impl FnMut(Edit, &str, bool, &[Vec<u8>; 3])) {
    for font in ["", FONT] {
        for space in ["", r#" xml:space="preserve""#] {
            let make = |text: &str| sources(&format!("<w:r>{font}<w:t{space}>{text}</w:t></w:r>"));
            let basic = make("AB");
            let leading = make(">B");
            let interior = make("A>B");
            check(Edit::Delete, "", true, &basic);
            for (text, plain) in cases() {
                for edit in [Edit::Start, Edit::Middle, Edit::End, Edit::Replace] {
                    let source = match (text.as_str(), edit) {
                        ("]]", Edit::Start) => &leading,
                        ("]]", _) => &interior,
                        _ => &basic,
                    };
                    let needs_space =
                        text.contains("  ") || edit == Edit::Start && text.starts_with(' ');
                    let allowed = plain
                        && (!space.is_empty() || !needs_space)
                        && matches!(edit, Edit::Start | Edit::Middle);
                    check(edit, &text, allowed, source);
                }
            }
        }
    }
}

fn assert_refusal(error: SessionSaveError, paragraph: usize, text: &str) {
    let (family, kind) = if text.contains('\t') {
        (ProjectionFamily::Fields, "unsourcedTab")
    } else {
        (ProjectionFamily::Markers, "bookmarks")
    };
    let expected = Unsupported::Paragraph {
        family,
        kind: kind.to_owned(),
        paragraph,
    };
    assert!(
        matches!(&error, SessionSaveError::Unsupported(actual) if *actual == expected),
        "expected {expected:?}, got {error:?}"
    );
}
