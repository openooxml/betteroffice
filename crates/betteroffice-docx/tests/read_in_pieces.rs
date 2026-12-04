use betteroffice_docx::structured::Anchor;
use betteroffice_docx::{
    Budget, Document, EditFailureCode, EditRequest, ExportOptions, FindQuery, Location,
    OutlineKind, OutlineOptions, ReadFormat, ReadRange, RevisionView, SearchScope, TextTarget,
};
use serde_json::json;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
);

fn paragraph(id: u32, style: Option<&str>, text: &str) -> String {
    let style = style
        .map(|style| format!(r#"<w:pPr><w:pStyle w:val="{style}"/></w:pPr>"#))
        .unwrap_or_default();
    format!(
        r#"<w:p w14:paraId="1A{id:06X}">{style}<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#
    )
}

fn body() -> String {
    let mut body = Vec::new();
    for chapter in 1..=3_u32 {
        body.push(paragraph(
            chapter * 100,
            Some("Heading1"),
            &format!("Chapter {chapter}"),
        ));
        body.push(paragraph(
            chapter * 100 + 1,
            None,
            &format!("The cat sat on the mat in chapter {chapter}. Concatenate it."),
        ));
        body.push(paragraph(
            chapter * 100 + 2,
            Some("Heading2"),
            &format!("Section {chapter}.1"),
        ));
        body.push(paragraph(
            chapter * 100 + 3,
            None,
            "A \u{1F600} cat and a CAT, plus 12 apples.",
        ));
    }
    body.push(
        r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000900"><w:r><w:t>Cell cat</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000901"><w:r><w:t>Cell two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
            .to_owned(),
    );
    body.push(paragraph(1000, None, "The end."));
    body.concat()
}

fn package() -> Vec<u8> {
    package_of(&body())
}

fn package_of(body: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn read_options() -> ExportOptions {
    ExportOptions::new(RevisionView::Accepted)
}

fn read_all(document: &Document, format: ReadFormat, budget: Budget) -> (String, usize) {
    let mut content = String::new();
    let mut pages = 0;
    let mut from = None;
    loop {
        let page = document
            .read(&ReadRange {
                from: from.clone(),
                to: None,
                budget,
                format,
            })
            .unwrap()
            .unwrap();
        assert!(!page.anchors.is_empty());
        assert_eq!(page.truncated, page.next.is_some());
        content.push_str(&page.content);
        pages += 1;
        match page.next {
            Some(next) => {
                assert_ne!(Some(&next), from.as_ref());
                from = Some(next);
            }
            None => return (content, pages),
        }
    }
}

#[test]
fn the_outline_lists_every_heading_with_an_anchor_read_accepts() {
    let document = Document::open(&package()).unwrap();
    let outline = document
        .outline(&OutlineOptions::default())
        .unwrap()
        .unwrap();
    let headings: Vec<_> = outline
        .entries
        .iter()
        .filter(|entry| entry.kind == OutlineKind::Heading)
        .map(|entry| (entry.level, entry.text.as_str()))
        .collect();
    assert_eq!(
        headings,
        [
            (Some(1), "Chapter 1"),
            (Some(2), "Section 1.1"),
            (Some(1), "Chapter 2"),
            (Some(2), "Section 2.1"),
            (Some(1), "Chapter 3"),
            (Some(2), "Section 3.1"),
        ]
    );
    assert_eq!(
        outline
            .entries
            .iter()
            .filter(|entry| entry.kind == OutlineKind::Table)
            .count(),
        1
    );
    assert_eq!(outline.summary.sections, 1);
    assert_eq!(outline.version, document.version());
    for entry in &outline.entries {
        let page = document
            .read(&ReadRange {
                from: Some(entry.anchor.clone()),
                budget: Budget::Chars(10),
                ..ReadRange::default()
            })
            .unwrap()
            .unwrap();
        assert_eq!(page.anchors[0].anchor, entry.anchor);
        assert_eq!(page.anchors[0].offset, 0);
        if entry.kind == OutlineKind::Heading {
            assert!(page.content.starts_with(&entry.text));
        }
    }
    let limited = document
        .outline(&OutlineOptions {
            max_level: Some(1),
            limit: Some(2),
        })
        .unwrap()
        .unwrap();
    assert_eq!(limited.entries.len(), 2);
    assert!(limited.truncated);
}

#[test]
fn following_next_reproduces_the_markdown_export_without_gaps_or_repeats() {
    let document = Document::open(&package()).unwrap();
    let expected = document.export_markdown(&read_options()).unwrap().markdown;
    for budget in [Budget::Chars(1), Budget::Chars(120), Budget::Tokens(60)] {
        let (content, pages) = read_all(&document, ReadFormat::Markdown, budget);
        assert_eq!(content, expected, "{budget:?}");
        assert!(pages > 1);
    }
    let whole = document
        .read(&ReadRange {
            format: ReadFormat::Markdown,
            budget: Budget::Chars(1_000_000),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(whole.content, expected);
    assert!(whole.next.is_none() && !whole.truncated);
}

#[test]
fn text_and_structured_pages_cover_the_body_once() {
    let document = Document::open(&package()).unwrap();
    let (text, pages) = read_all(&document, ReadFormat::Text, Budget::Chars(100));
    assert!(pages > 1);
    let paragraphs = text.lines().collect::<Vec<_>>();
    assert_eq!(paragraphs[0], "Chapter 1");
    assert_eq!(
        paragraphs
            .iter()
            .filter(|line| line.starts_with("Chapter"))
            .count(),
        3
    );
    assert!(text.contains("Cell cat\tCell two\n"));
    assert!(text.ends_with("The end.\n"));

    let mut blocks = 0;
    let mut from = None;
    loop {
        let page = document
            .read(&ReadRange {
                from: from.clone(),
                to: None,
                budget: Budget::Chars(2_000),
                format: ReadFormat::Structured,
            })
            .unwrap()
            .unwrap();
        blocks += serde_json::from_str::<Vec<serde_json::Value>>(&page.content)
            .unwrap()
            .len();
        match page.next {
            Some(next) => from = Some(next),
            None => break,
        }
    }
    assert_eq!(blocks, 14);
}

#[test]
fn to_stops_a_read_before_its_unit() {
    let document = Document::open(&package()).unwrap();
    let outline = document
        .outline(&OutlineOptions::default())
        .unwrap()
        .unwrap();
    let headings: Vec<_> = outline
        .entries
        .iter()
        .filter(|entry| entry.kind == OutlineKind::Heading && entry.level == Some(1))
        .collect();
    let section = document
        .read(&ReadRange {
            from: Some(headings[0].anchor.clone()),
            to: Some(headings[1].anchor.clone()),
            budget: Budget::Chars(100_000),
            format: ReadFormat::Text,
        })
        .unwrap()
        .unwrap();
    assert!(section.content.starts_with("Chapter 1\n"));
    assert!(section.content.ends_with("plus 12 apples.\n"));
    assert!(section.next.is_none());

    let reversed = document
        .read(&ReadRange {
            from: Some(headings[1].anchor.clone()),
            to: Some(headings[0].anchor.clone()),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap_err();
    assert_eq!(reversed.failure.code, EditFailureCode::InvalidStep);

    let missing = document
        .read(&ReadRange {
            from: Some(Anchor::Paragraph {
                story: "body".to_owned(),
                para_id: "FFFFFFFF".to_owned(),
            }),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap_err();
    assert_eq!(missing.failure.code, EditFailureCode::MissingTarget);
}

fn replace_step(anchor: &Anchor, text: &str) -> serde_json::Value {
    let Anchor::Range(range) = anchor else {
        panic!("a match is a range anchor");
    };
    json!({
        "op": "replaceText",
        "target": serde_json::to_value(TextTarget::Range(range.clone())).unwrap(),
        "text": text,
    })
}

#[test]
fn every_match_replaces_exactly_the_matched_text() {
    let document = Document::open(&package()).unwrap();
    let mut query = FindQuery::<SearchScope>::new("cat");
    query.whole_word = true;
    let found = document.find(&query).unwrap().unwrap();
    assert_eq!(found.version, document.version());
    assert!(!found.truncated);
    let texts: Vec<_> = found.matches.iter().map(|m| m.text.as_str()).collect();
    assert_eq!(texts.len(), 10);
    assert!(texts.contains(&"CAT") && texts.contains(&"cat"));
    assert!(found.matches.iter().all(|m| m.context.contains(&m.text)));
    assert!(
        found
            .matches
            .iter()
            .any(|m| m.context.contains("chapter 1"))
    );

    let (body, cells): (Vec<_>, Vec<_>) = found
        .matches
        .iter()
        .partition(|found| matches!(&found.anchor, Anchor::Range(range) if range.story == "body"));
    assert_eq!((body.len(), cells.len()), (9, 1));
    assert_eq!(cells[0].text, "cat");

    for found in body {
        let mut fresh = Document::open(&package()).unwrap();
        let before = story_text(&fresh);
        let Anchor::Range(range) = &found.anchor else {
            unreachable!()
        };
        let request = EditRequest::from_json(
            &json!({
                "expectVersion": fresh.version().as_str(),
                "steps": [replace_step(&found.anchor, "<<>>")],
            })
            .to_string(),
        )
        .unwrap()
        .unwrap();
        fresh.apply_edits(&request).unwrap().unwrap();
        let after = story_text(&fresh);
        let paragraph = &range.start.para_id;
        let expected = before
            .iter()
            .map(|(id, text)| {
                if id == paragraph {
                    let units: Vec<u16> = text.encode_utf16().collect();
                    let mut replaced =
                        String::from_utf16(&units[..range.start.offset as usize]).unwrap();
                    replaced.push_str("<<>>");
                    replaced.push_str(
                        &String::from_utf16(&units[range.end.offset as usize..]).unwrap(),
                    );
                    assert_eq!(
                        String::from_utf16(
                            &units[range.start.offset as usize..range.end.offset as usize]
                        )
                        .unwrap(),
                        found.text
                    );
                    (id.clone(), replaced)
                } else {
                    (id.clone(), text.clone())
                }
            })
            .collect::<Vec<_>>();
        assert_eq!(after, expected);
    }
}

fn story_text(document: &Document) -> Vec<(String, String)> {
    document
        .paragraphs()
        .into_iter()
        .map(|paragraph| {
            (
                paragraph.para_id.clone().unwrap(),
                betteroffice_docx::get_paragraph_text(paragraph),
            )
        })
        .collect()
}

#[test]
fn find_honours_regex_scope_and_limit() {
    let document = Document::open(&package()).unwrap();
    let mut query = FindQuery::<SearchScope>::new(r"\d+ apples");
    query.regex = true;
    assert_eq!(document.find(&query).unwrap().unwrap().matches.len(), 3);

    let mut query = FindQuery::<SearchScope>::new("cat");
    query.match_case = true;
    query.limit = Some(4);
    let limited = document.find(&query).unwrap().unwrap();
    assert_eq!(limited.matches.len(), 4);
    assert!(limited.truncated);

    let mut query = FindQuery::<SearchScope>::new("cat");
    query.within = Some(SearchScope::Story {
        story: "body".to_owned(),
    });
    let body = document.find(&query).unwrap().unwrap();
    assert!(body.matches.iter().all(|m| !m.context.contains("Cell")));

    let mut query = FindQuery::<SearchScope>::new("(");
    query.regex = true;
    assert_eq!(
        document.find(&query).unwrap().unwrap_err().failure.code,
        EditFailureCode::InvalidStep
    );
}

#[test]
fn a_story_offset_anchors_an_empty_range_that_inserts_there() {
    let mut document = Document::open(&package()).unwrap();
    let anchor = document
        .anchor_at(&Location::Offset {
            story: None,
            offset: "Chapter 1\nThe cat".len() as u32,
        })
        .unwrap()
        .unwrap();
    let Anchor::Range(range) = &anchor else {
        panic!("an offset is a range anchor");
    };
    assert_eq!(range.start, range.end);
    assert_eq!(range.start.offset, "The cat".len() as u32);
    let request = EditRequest::from_json(
        &json!({
            "expectVersion": document.version().as_str(),
            "steps": [{
                "op": "insertText",
                "target": serde_json::to_value(TextTarget::Range(range.clone())).unwrap(),
                "at": "start",
                "text": "!",
            }],
        })
        .to_string(),
    )
    .unwrap()
    .unwrap();
    document.apply_edits(&request).unwrap().unwrap();
    let text = story_text(&document);
    assert!(text[1].1.starts_with("The cat! sat"));

    let past = document
        .anchor_at(&Location::Offset {
            story: None,
            offset: 1_000_000,
        })
        .unwrap()
        .unwrap_err();
    assert_eq!(past.failure.code, EditFailureCode::MissingTarget);
    let page = document
        .anchor_at(&Location::Page { page: 2, offset: 0 })
        .unwrap()
        .unwrap_err();
    assert_eq!(page.failure.code, EditFailureCode::Unsupported);
}

fn sections_body() -> String {
    const BOOKMARK: &str = r#"<w:bookmarkStart w:id="0" w:name="b"/>"#;
    format!(
        "{BOOKMARK}{}{}{BOOKMARK}{}",
        paragraph(1, None, "One"),
        r#"<w:p w14:paraId="1A000002"><w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>"#,
        paragraph(3, None, "Three"),
    )
}

#[test]
fn blocks_that_share_or_lack_an_anchor_are_read_once_with_their_neighbour() {
    let document = Document::open(&package_of(&sections_body())).unwrap();
    let expected = document.export_markdown(&read_options()).unwrap().markdown;
    assert!(expected.contains("docx-section-break"));
    assert!(expected.contains("docx-unsupported"));
    let (markdown, _) = read_all(&document, ReadFormat::Markdown, Budget::Chars(1));
    assert_eq!(markdown, expected);

    let blocks = document.export_structured(&read_options()).unwrap().stories[0]
        .blocks
        .iter()
        .map(|block| serde_json::to_value(block).unwrap())
        .collect::<Vec<_>>();
    assert_eq!(blocks.len(), 6);
    let mut read = Vec::new();
    let mut from = None;
    for _ in 0..blocks.len() {
        let page = document
            .read(&ReadRange {
                from: from.clone(),
                to: None,
                budget: Budget::Chars(1),
                format: ReadFormat::Structured,
            })
            .unwrap()
            .unwrap();
        read.extend(serde_json::from_str::<Vec<serde_json::Value>>(&page.content).unwrap());
        match page.next {
            Some(next) => {
                assert_ne!(Some(&next), from.as_ref());
                from = Some(next);
            }
            None => break,
        }
    }
    assert_eq!(read, blocks);
}

#[test]
fn a_read_after_an_edit_shows_the_edit() {
    let mut document = Document::open(&package()).unwrap();
    let first = document
        .read(&ReadRange {
            budget: Budget::Chars(1),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(first.content, "Chapter 1\n");
    let chapter = document
        .find(&FindQuery::<SearchScope>::new("Chapter"))
        .unwrap()
        .unwrap();
    let range = chapter.matches[0].anchor.clone();
    let request = EditRequest::from_json(
        &json!({
            "expectVersion": document.version().as_str(),
            "steps": [replace_step(&range, "Part")],
        })
        .to_string(),
    )
    .unwrap()
    .unwrap();
    document.apply_edits(&request).unwrap().unwrap();
    let again = document
        .read(&ReadRange {
            budget: Budget::Chars(1),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(again.content, "Part 1\n");
    assert_eq!(again.version, document.version());
    assert_ne!(again.version, first.version);
}
