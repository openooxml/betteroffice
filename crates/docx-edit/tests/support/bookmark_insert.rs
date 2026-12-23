use docx_edit::{OpError, RawOp, SegmentContent};

fn ctx() -> EditCtx {
    EditCtx::local("Editor", "2026-01-01T00:00:00Z")
}

fn has_forbidden_xml_char(text: &str) -> bool {
    text.chars()
        .any(|ch| matches!(ch as u32, 0..=8 | 11..=12 | 14..=31 | 0xfffe..=0xffff))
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
    if !has_forbidden_xml_char(text) {
        match type_text(text) {
            Ok(_) => return,
            Err(OpError::TextContainsBreak) => {}
            Err(error) => panic!("{error:?}"),
        }
    }

    let len = text.encode_utf16().count();
    type_text(&"x".repeat(len)).unwrap();
    let mut end = 0;
    let attrs = doc
        .story_segments("body")
        .unwrap()
        .into_iter()
        .find(|segment| {
            end += match &segment.content {
                SegmentContent::Text(run) => run.encode_utf16().count() as u32,
                _ => 1,
            };
            end > index
        })
        .unwrap()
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
