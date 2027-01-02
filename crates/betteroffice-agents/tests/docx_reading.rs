use betteroffice_agents::docx::{Anchor, List, OutlineKind, OutlineOptions, ParagraphList};
use betteroffice_agents::{
    DocxAgentDocument, GrepOptions, ReadFormat, ReadFrom, ReadOptions, open_docx,
};
use betteroffice_docx::{ExportOptions, ParagraphTarget, RevisionView, StorySelection};
use serde_json::json;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#,
);

fn open(body: &str, extra: &[(&str, &str)]) -> DocxAgentDocument {
    let mut parts = vec![
        ("_rels/.rels".to_owned(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#).into_bytes()),
        ("word/document.xml".to_owned(), format!(r#"<w:document {NS}><w:body>{body}</w:body></w:document>"#).into_bytes()),
    ];
    let mut types = String::new();
    let mut rels = String::new();
    for (kind, xml) in extra {
        types.push_str(&format!(r#"<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#));
        for id in [format!("rId--{kind}"), format!("rId--{kind}Again")] {
            if !id.ends_with("Again") || body.contains(&id) {
                rels.push_str(&format!(
                    r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#
                ));
            }
        }
        parts.push((format!("word/{kind}.xml"), xml.as_bytes().to_vec()));
    }
    parts.push(("[Content_Types].xml".to_owned(), format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{types}</Types>"#).into_bytes()));
    parts.push(("word/_rels/document.xml.rels".to_owned(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>"#).into_bytes()));
    open_docx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn query(text: &str) -> GrepOptions {
    GrepOptions {
        query: text.into(),
        ..Default::default()
    }
}

/// Reads from and up to every place that the outline and a search for `text` name.
fn read_every_place(doc: &DocxAgentDocument, text: &str) -> usize {
    let outline = doc.outline(&Default::default()).unwrap().items;
    let found = doc.grep(&query(text)).unwrap().matches;
    let places = outline.into_iter().map(|item| item.anchor);
    let places: Vec<_> = places.chain(found.into_iter().map(|m| m.anchor)).collect();
    for anchor in &places {
        for format in [ReadFormat::Text, ReadFormat::Markdown] {
            let from = ReadFrom {
                from: Some(anchor.clone()),
                format,
                ..Default::default()
            };
            assert!(!doc.read_from(&from).unwrap().text.is_empty());
            let to = ReadFrom {
                to: from.from.clone(),
                format,
                ..Default::default()
            };
            doc.read_from(&to).unwrap();
        }
    }
    places.len()
}

fn markdown(doc: &DocxAgentDocument) -> usize {
    let expected = doc
        .document()
        .export_markdown(&ExportOptions::new(RevisionView::Accepted))
        .unwrap();
    assert!(!expected.markdown.is_empty());
    let mut request = ReadFrom {
        max_chars: Some(1),
        format: ReadFormat::Markdown,
        ..Default::default()
    };
    let mut text = String::new();
    let mut count = 0;
    loop {
        let page = doc.read_from(&request).unwrap();
        assert!(page.parts.len() <= 1);
        count += page.parts.len();
        text.push_str(&page.text);
        assert!(expected.markdown.starts_with(&text));
        request.from = page.next;
        if request.from.is_none() {
            break;
        }
    }
    assert_eq!(text, expected.markdown);
    count
}

#[test]
fn matches_in_notes_headers_and_cells_bound_their_own_root_blocks() {
    let body = concat!(
        r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#,
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>"#,
        r#"<w:tc><w:p w14:paraId="10000001"><w:r><w:t>Left</w:t></w:r></w:p></w:tc>"#,
        r#"<w:tc><w:p w14:paraId="10000002"><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>Find cell</w:t></w:r></w:p></w:tc>"#,
        r#"</w:tr></w:tbl><w:p><w:r><w:t>After</w:t></w:r></w:p>"#,
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rId--header"/></w:sectPr>"#,
    );
    let header = format!(
        r#"<w:hdr {NS}><w:p w14:paraId="10000003"><w:r><w:t>Find header</w:t></w:r></w:p></w:hdr>"#
    );
    let note = format!(
        r#"<w:footnotes {NS}><w:footnote w:id="1"><w:p w14:paraId="10000004"><w:r><w:t>Find note</w:t></w:r></w:p></w:footnote></w:footnotes>"#
    );
    let doc = open(body, &[("header", &header), ("footnotes", &note)]);
    let found = doc.grep(&query("find")).unwrap().matches;
    assert_eq!(found.len(), 3);
    let outline = doc.outline(&Default::default()).unwrap();
    assert_eq!(outline.items[0].kind, OutlineKind::Table);
    assert_eq!(outline.items[0].reference, "10000001");
    assert_eq!(outline.items[0].text, "Left");
    assert_eq!(outline.items[1].level, Some(2));
    for m in &found {
        let read = doc.read(&m.reference, &Default::default()).unwrap();
        assert_eq!(read.story, m.story);
        let part = doc
            .read_from(&ReadFrom {
                from: Some(m.anchor.clone()),
                max_chars: Some(1),
                ..Default::default()
            })
            .unwrap();
        let before = doc
            .read_from(&ReadFrom {
                to: Some(read.anchor),
                ..Default::default()
            })
            .unwrap();
        if m.reference == "10000002" {
            assert_eq!(part.text, "Left\tFind cell\n");
            assert_eq!(part.parts[0].anchor, outline.items[0].anchor);
            assert_eq!(before.parts.len(), 1);
        } else {
            assert_eq!(part.text, format!("{}\n", read.window.text));
            assert!(before.text.is_empty());
            assert!(part.next.is_none());
            let mixed = ReadFrom {
                from: Some(doc.anchor_at(None, 0).unwrap()),
                to: Some(m.anchor.clone()),
                ..Default::default()
            };
            assert_eq!(doc.read_from(&mixed).unwrap_err().code, "INVALID_ARGUMENT");
        }
    }
    assert_eq!(markdown(&doc), 3);
    assert_eq!(read_every_place(&doc, "find"), 5);
}

#[test]
fn paragraphs_are_counted_in_their_own_story() {
    let word =
        |id: u32| format!(r#"<w:p w14:paraId="{id:08X}"><w:r><w:t>Word {id}</w:t></w:r></w:p>"#);
    let body = format!(
        r#"{}{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}{}</w:tc></w:tr></w:tbl>{}"#,
        word(1),
        word(2),
        word(3),
        word(4),
        word(5)
    );
    let doc = open(&body, &[]);
    let numbers = |options: &GrepOptions| {
        let mut found = doc.grep(options).unwrap().matches;
        found.sort_by(|a, b| a.reference.cmp(&b.reference));
        for m in &found {
            let read = doc.read(&m.reference, &Default::default()).unwrap();
            assert_eq!(read.paragraph, m.paragraph);
        }
        found.iter().map(|m| m.paragraph).collect::<Vec<_>>()
    };
    assert_eq!(numbers(&query("word")), [1, 2, 1, 2, 3]);
    let cell = doc.read("00000004", &Default::default()).unwrap().story;
    for (story, expected) in [("body".to_owned(), vec![1, 2, 3]), (cell, vec![1, 2])] {
        let options = GrepOptions {
            story: Some(story),
            ..query("word")
        };
        assert_eq!(numbers(&options), expected);
    }
}

fn listed(doc: &DocxAgentDocument, options: serde_json::Value) -> ParagraphList {
    match doc.list(&serde_json::from_value(options).unwrap()).unwrap() {
        List::Paragraphs(list) => list,
        List::Comments(_) => panic!("not the paragraphs"),
    }
}

#[test]
fn the_list_names_headings_sections_and_long_paragraphs() {
    let long = format!("x{}", "😀".repeat(100));
    let body = format!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>Costs</w:t></w:r></w:p>
        <w:p w14:paraId="00000002"><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="720" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr><w:r><w:t>{long}</w:t></w:r></w:p>
        <w:p w14:paraId="00000003"><w:r><w:t>After</w:t></w:r></w:p>"#
    );
    let doc = open(&body, &[]);
    let list = listed(&doc, json!({ "limit": 2 }));
    assert_eq!((list.total, list.next_offset), (3, Some(2)));
    assert_eq!(list.items[0].heading_level, Some(2));
    let second = &list.items[1];
    assert_eq!((second.heading_level, second.length), (None, 201));
    assert_eq!(second.text, format!("x{}", "😀".repeat(59)));
    let ends = list.sections.items.iter().map(|one| {
        let page = (one.orientation.as_str(), one.page_width, one.margins.top);
        (
            one.first_paragraph.as_deref(),
            one.last_paragraph.as_deref(),
            page,
        )
    });
    assert_eq!(
        ends.collect::<Vec<_>>(),
        [
            (
                Some("00000001"),
                Some("00000002"),
                ("landscape", 15_840, 720)
            ),
            (
                Some("00000003"),
                Some("00000003"),
                ("portrait", 12_240, 1440)
            )
        ]
    );
    let headings = listed(&doc, json!({ "headingsOnly": true, "sectionOffset": 1 }));
    assert_eq!(
        (headings.total, headings.items[0].reference.as_str()),
        (1, "00000001")
    );
    assert_eq!(
        (
            headings.sections.items[0].number,
            headings.sections.next_offset
        ),
        (2, None)
    );
    for (at, next) in [(0, Some(1)), (1, None)] {
        let list = listed(&doc, json!({ "sectionOffset": at, "sectionLimit": 1 }));
        let page = list.sections;
        assert_eq!((page.items[0].number, page.items.len()), (at + 1, 1));
        assert_eq!((page.total, page.next_offset), (2, next));
    }
}

#[test]
fn cells_are_found_as_they_stand_in_their_table() {
    let names = (1..=12).map(|row| (1..=12).map(move |column| format!("cell {row}.{column}")));
    let row = |cells: Vec<String>| {
        let cells = cells.iter();
        let cells =
            cells.map(|name| format!("<w:tc><w:p><w:r><w:t>{name}</w:t></w:r></w:p></w:tc>"));
        format!("<w:tr>{}</w:tr>", cells.collect::<String>())
    };
    let rows: String = names.clone().map(|cells| row(cells.collect())).collect();
    let grid = r#"<w:gridCol w:w="700"/>"#.repeat(12);
    let doc = open(
        &format!(
            "<w:p><w:r><w:t>cell 0.0</w:t></w:r></w:p><w:tbl><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl><w:p/>"
        ),
        &[],
    );
    let (mut found, mut options) = (Vec::new(), query("cell"));
    loop {
        let page = doc.grep(&options).unwrap();
        found.extend(page.matches.into_iter().map(|one| one.hit.context));
        options.cursor = page.next_cursor;
        if options.cursor.is_none() {
            break;
        }
    }
    let all: Vec<_> = ["cell 0.0".to_owned()]
        .into_iter()
        .chain(names.flatten())
        .collect();
    assert_eq!(found, all);
    let listed = [0, 100].map(|offset| listed(&doc, json!({ "offset": offset, "limit": 100 })));
    let listed = listed.into_iter().flat_map(|page| page.items);
    let listed = listed.map(|one| one.text).filter(|text| !text.is_empty());
    assert_eq!(listed.collect::<Vec<_>>(), all);
}

#[test]
fn a_line_joined_to_the_next_is_named_by_the_paragraph_it_reads_in() {
    let gone = r#"<w:pPr><w:rPr><w:del w:id="7" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>"#;
    let body = format!(
        r#"<w:p w14:paraId="00000001">{gone}<w:commentRangeStart w:id="0"/><w:r><w:t>A</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>B</w:t></w:r></w:p>"#
    );
    let comments = format!(
        r#"<w:comments {NS}><w:comment w:id="0" w:author="Ann"><w:p><w:r><w:t>Why?</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    let doc = open(&body, &[("comments", &comments)]);
    let list = listed(&doc, json!({}));
    let joined = Some("00000002");
    assert_eq!((list.total, list.items[0].text.as_str()), (1, "A\u{fffc}B"));
    let section = &list.sections.items[0];
    assert_eq!(
        (
            section.first_paragraph.as_deref(),
            section.last_paragraph.as_deref()
        ),
        (joined, joined)
    );
    let comments = doc.list(&serde_json::from_value(json!({ "story": "comments" })).unwrap());
    let List::Comments(comments) = comments.unwrap() else {
        panic!("not the comments")
    };
    assert_eq!(comments.items[0].anchor.as_deref(), joined);
}

#[test]
fn a_part_beside_the_body_is_refused_for_what_it_is() {
    let line = |id: &str| format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>Go on</w:t></w:r></w:p>"#);
    let lines = line("10000001") + &line("10000002");
    let note = |kind: &str| {
        format!(r#"<w:{kind}s {NS}><w:{kind} w:id="1">{lines}</w:{kind}></w:{kind}s>"#)
    };
    let body = format!(
        r#"{lines}<w:p><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId--header"/><w:footerReference w:type="default" r:id="rId--footer"/></w:sectPr>"#
    );
    let mut doc = open(
        &body,
        &[
            ("header", &format!("<w:hdr {NS}>{lines}</w:hdr>")),
            ("footer", &format!("<w:ftr {NS}>{lines}</w:ftr>")),
            ("footnotes", &note("footnote")),
            ("endnotes", &note("endnote")),
        ],
    );
    for story in ["hf:rId--header", "hf:rId--footer", "fn:1", "en:1"] {
        let options = json!({ "query": "Go", "story": story });
        let found = doc.grep(&serde_json::from_value(options).unwrap()).unwrap();
        assert_eq!(found.matches.len(), 2, "{story}");
        let span = |last: &str| {
            json!({
                "op": "deleteParagraphs", "story": story,
                "firstParaId": "10000001", "lastParaId": last
            })
        };
        for (edit, code) in [
            (
                json!({ "match": found.matches[1].found, "newText": "Stop" }),
                "UNSUPPORTED",
            ),
            (span("10000002"), "UNSUPPORTED"),
            (span("0F0F0F0F"), "missing-target"),
        ] {
            let request = json!({ "author": "Agent", "edits": [edit] });
            let error = doc
                .propose(serde_json::from_value(request).unwrap())
                .unwrap_err();
            assert_eq!(error.code, code, "{story}: {error:?}");
        }
    }
}

#[test]
fn an_id_that_stands_twice_does_not_stop_a_search() {
    let gone = r#"<w:pPr><w:rPr><w:del w:id="7" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>"#;
    let line = |id: u32, gone: &str| {
        format!(r#"<w:p w14:paraId="1000000{id}">{gone}<w:r><w:t>Go</w:t></w:r></w:p>"#)
    };
    for joined in [[gone, "", ""], ["", gone, ""], [gone, gone, ""]] {
        let lines: String = [1, 2, 1]
            .iter()
            .zip(joined)
            .map(|(id, gone)| line(*id, gone))
            .collect();
        let header = format!("<w:hdr {NS}>{lines}</w:hdr>");
        let notes =
            format!(r#"<w:footnotes {NS}><w:footnote w:id="1">{lines}</w:footnote></w:footnotes>"#);
        let body = format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>{lines}</w:tc></w:tr></w:tbl><w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId--header"/></w:sectPr>"#
        );
        let doc = open(&body, &[("header", &header), ("footnotes", &notes)]);
        let found = doc.grep(&query("Go")).unwrap().matches;
        assert_eq!(found.len(), 9);
        assert!(found.iter().all(|one| one.revision == 1));
    }
}

#[test]
fn a_tracked_table_row_does_not_stop_the_search_around_it() {
    let row = |change: &str, text: &str| {
        format!(
            r#"<w:tr><w:trPr>{change}</w:trPr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr>"#
        )
    };
    let body = format!(
        r#"<w:p><w:r><w:t>Word before</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>{}{}</w:tbl><w:p/>"#,
        row("", "Word plain"),
        row(r#"<w:ins w:id="1" w:author="Editor"/>"#, "Word added"),
    );
    let doc = open(&body, &[]);
    let found = doc.grep(&query("word")).unwrap();
    assert_eq!(found.matches.len(), 2);
    assert_eq!(found.skipped_stories, Some(1));
    assert_eq!(read_every_place(&doc, "word"), 3);
    let read = doc.read(&found.matches[0].reference, &Default::default());
    assert_eq!(read.unwrap().window.text, "Word before");
    let all = doc.read_from(&Default::default()).unwrap().text;
    assert_eq!(all, "Word before\nWord plain\nWord added\n\n");
}

#[test]
fn a_table_that_cannot_be_shown_is_named_in_the_text() {
    let cell = |merge: &str, text: &str| {
        format!(r#"<w:tc><w:tcPr>{merge}</w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"#)
    };
    let body = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{}</w:tr><w:tr>{}</w:tr><w:tr><w:trPr><w:del w:id="1" w:author="Editor"/></w:trPr>{}</w:tr></w:tbl><w:p><w:r><w:t>After</w:t></w:r></w:p>"#,
        cell(r#"<w:vMerge w:val="restart"/>"#, "Top"),
        cell("<w:vMerge/>", ""),
        cell("", "Gone"),
    );
    let doc = open(&body, &[]);
    let text = doc.read_from(&Default::default()).unwrap().text;
    assert_eq!(text, "[unsupported: w:tbl]\nAfter\n");
    let top = doc.grep(&query("top")).unwrap().matches.remove(0);
    let from = ReadFrom {
        from: Some(top.anchor),
        ..Default::default()
    };
    assert_eq!(doc.read_from(&from).unwrap_err().code, "UNSUPPORTED");
}

#[test]
fn a_header_part_used_twice_is_readable_under_both_stories() {
    let header = format!(
        r#"<w:hdr {NS}><w:p><w:r><w:t>Find first</w:t></w:r></w:p><w:p><w:r><w:t>Find second</w:t></w:r></w:p></w:hdr>"#
    );
    let body = r#"<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rId--header"/><w:headerReference w:type="first" r:id="rId--headerAgain"/><w:titlePg/></w:sectPr>"#;
    let doc = open(body, &[("header", &header)]);
    let found = doc.grep(&query("find")).unwrap().matches;
    assert_eq!(found.len(), 4);
    assert_ne!(found[0].story, found[3].story);
    assert_eq!(read_every_place(&doc, "find"), 4);
    for (from, to) in [(0, 3), (2, 1)] {
        let across = ReadFrom {
            from: Some(found[from].anchor.clone()),
            to: Some(found[to].anchor.clone()),
            ..Default::default()
        };
        let fresh = open(body, &[("header", &header)]);
        assert_eq!(fresh.read_from(&across).unwrap().text, "Find first\n");
    }
    let from = ReadFrom {
        from: Some(found[3].anchor.clone()),
        ..Default::default()
    };
    assert_eq!(doc.read_from(&from).unwrap().text, "Find second\n");
}

#[test]
fn a_note_that_another_note_refers_to_in_hidden_text_has_no_markdown() {
    let notes = format!(
        r#"<w:footnotes {NS}><w:footnote w:id="1"><w:p><w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:t>Find me</w:t></w:r></w:p></w:footnote></w:footnotes>"#
    );
    let body = r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#;
    let doc = open(body, &[("footnotes", &notes)]);
    let mut from = ReadFrom {
        from: Some(doc.grep(&query("find")).unwrap().matches.remove(0).anchor),
        ..Default::default()
    };
    assert_eq!(doc.read_from(&from).unwrap().text, "Find me\n");
    from.format = ReadFormat::Markdown;
    assert_eq!(doc.read_from(&from).unwrap_err().code, "UNSUPPORTED");
}

#[test]
fn header_markdown_is_the_documents_own_and_leaves_hidden_text_out() {
    let header = format!(
        r#"<w:hdr {NS}><w:p><w:r><w:t>Shown</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:t>secret</w:t></w:r></w:p><w:p><w:r><w:t>&lt;!-- docx-story: x</w:t></w:r></w:p></w:hdr>"#
    );
    let body =
        r#"<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rId--header"/></w:sectPr>"#;
    let doc = open(body, &[("header", &header)]);
    let from = doc.grep(&query("shown")).unwrap().matches.remove(0).anchor;
    let request = ReadFrom {
        from: Some(from),
        format: ReadFormat::Markdown,
        ..Default::default()
    };
    let options = ExportOptions {
        stories: Some(vec![StorySelection::Headers]),
        ..ExportOptions::new(RevisionView::Accepted)
    };
    let own = doc.document().export_markdown(&options).unwrap().markdown;
    assert!(own.contains("Shown") && !own.contains("secret"));
    assert_eq!(doc.read_from(&request).unwrap().text, own);
}

#[test]
fn the_markdown_of_each_note_is_its_part_of_the_documents_own() {
    let note = |id: u32, text: &str| {
        format!(
            r#"<w:footnote w:id="{id}"><w:p><w:r><w:t>{text} one</w:t></w:r></w:p><w:p><w:r><w:t>{text} two</w:t></w:r></w:p></w:footnote>"#
        )
    };
    let notes = format!(
        "<w:footnotes {NS}>{}{}</w:footnotes>",
        note(1, "First"),
        note(2, "Second")
    );
    let body = r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#;
    let doc = open(body, &[("footnotes", &notes)]);
    let options = ExportOptions {
        stories: Some(vec![StorySelection::Footnotes]),
        ..ExportOptions::new(RevisionView::Accepted)
    };
    let mut joined = String::new();
    for place in doc.grep(&query("one")).unwrap().matches {
        let mut request = ReadFrom {
            from: Some(place.anchor),
            max_chars: Some(1),
            format: ReadFormat::Markdown,
            ..Default::default()
        };
        while request.from.is_some() {
            let page = doc.read_from(&request).unwrap();
            assert_eq!(page.text.matches("docx-export:").count(), 1);
            joined.push_str(&page.text);
            request.from = page.next;
        }
    }
    let own = doc.document().export_markdown(&options).unwrap().markdown;
    assert_eq!(joined, own);
}

#[test]
fn paragraphs_inside_a_hidden_field_result_lead_to_the_field() {
    let body = concat!(
        r#"<w:p><w:r><w:t>Before</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>Field</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>12</w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>Part two</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        r#"<w:p><w:r><w:t>Part after</w:t></w:r></w:p>"#,
    );
    let doc = open(body, &[]);
    assert_eq!(read_every_place(&doc, "part"), 2);
    let two = doc.grep(&query("two")).unwrap().matches.remove(0);
    let from = ReadFrom {
        from: Some(two.anchor),
        ..Default::default()
    };
    assert!(doc.read_from(&from).unwrap().text.starts_with("Field"));
}

#[test]
fn headings_and_images_inside_a_control_read_as_one_unit() {
    let title = "😀".repeat(61);
    let body = format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent>
        <w:p w14:paraId="11000001"><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>{title}</w:t></w:r></w:p>
        <w:p w14:paraId="11000002"><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="9" name="image" descr="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
        </w:sdtContent></w:sdt><w:p><w:r><w:t>End</w:t></w:r></w:p>"#
    );
    let doc = open(&body, &[]);
    let mut options = OutlineOptions {
        limit: Some(1),
        ..Default::default()
    };
    let first = doc.outline(&options).unwrap();
    assert_eq!(first.total, 2);
    let heading = &first.items[0];
    assert_eq!(heading.text, "😀".repeat(60));
    assert_eq!(heading.length, 122);
    let read = doc.read(&heading.reference, &Default::default()).unwrap();
    assert_eq!(read.window.text, title);
    assert_eq!(read.anchor, heading.anchor);
    options.offset = first.next_offset.unwrap();
    let second = doc.outline(&options).unwrap();
    assert_eq!(second.items[0].kind, OutlineKind::Image);
    let part = doc
        .read_from(&ReadFrom {
            from: Some(second.items[0].anchor.clone()),
            max_chars: Some(1),
            ..Default::default()
        })
        .unwrap();
    assert_eq!(part.parts[0].anchor, heading.anchor);
    assert!(part.text.starts_with(&title));
    assert_eq!(markdown(&doc), 2);
}

#[test]
fn an_oversized_story_cannot_report_a_complete_search() {
    let body = "<w:p/>".repeat(65_536) + "<w:p><w:r><w:t>Last</w:t></w:r></w:p>";
    let doc = open(&body, &[]);
    assert_eq!(doc.grep(&query("Last")).unwrap_err().code, "LIMIT_EXCEEDED");
}

#[test]
fn missing_stories_and_paragraphs_are_errors() {
    let doc = open("<w:p/>", &[]);
    let story = Some("header".to_owned());
    let error = doc.grep(&GrepOptions {
        story,
        ..query("x")
    });
    assert_eq!(error.unwrap_err().code, "UNKNOWN_STORY");
    let story = Some("missing".to_owned());
    assert_eq!(
        doc.grep(&GrepOptions {
            story: story.clone(),
            ..query("x")
        })
        .unwrap_err()
        .code,
        "UNKNOWN_STORY"
    );
    assert_eq!(
        doc.anchor_at(story.as_deref(), 0).unwrap_err().code,
        "UNKNOWN_STORY"
    );
    assert_eq!(
        doc.outline(&OutlineOptions {
            story,
            ..Default::default()
        })
        .unwrap_err()
        .code,
        "UNKNOWN_STORY"
    );
    assert_eq!(
        doc.read("missing", &Default::default()).unwrap_err().code,
        "UNKNOWN_REF"
    );
    let missing = Anchor::Paragraph(ParagraphTarget {
        story: "body".into(),
        para_id: "missing".into(),
    });
    assert_eq!(
        doc.read_from(&ReadFrom {
            to: Some(missing),
            ..Default::default()
        })
        .unwrap_err()
        .code,
        "UNKNOWN_REF"
    );
}

#[test]
fn story_offsets_count_line_breaks_and_refuse_half_an_emoji() {
    let doc = open(
        r#"<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p w14:paraId="12000001"><w:r><w:t>😀B</w:t></w:r></w:p>"#,
        &[],
    );
    for offset in [3, 6] {
        assert_eq!(
            doc.anchor_at(None, offset).unwrap_err().code,
            "INVALID_ARGUMENT"
        );
    }
    let Anchor::Range(range) = doc.anchor_at(None, 5).unwrap() else {
        panic!()
    };
    assert_eq!(range.start, range.end);
    assert_eq!(range.start.para_id, "12000001");
    assert_eq!(range.start.offset, 3);
}

#[test]
fn accepted_text_offsets_and_windows_agree_after_a_deletion() {
    let doc = open(
        r#"<w:p w14:paraId="12000002"><w:r><w:t>😀</w:t></w:r>
        <w:del w:id="1" w:author="Editor"><w:r><w:delText>gone</w:delText></w:r></w:del>
        <w:r><w:t>Now</w:t></w:r></w:p>"#,
        &[],
    );
    let found = doc.grep(&query("now")).unwrap().matches.remove(0);
    let Anchor::Range(range) = &found.anchor else {
        panic!()
    };
    assert_eq!((range.start.offset, range.end.offset), (2, 5));
    let read = doc
        .read(
            &found.reference,
            &ReadOptions {
                start: 2,
                length: Some(2),
            },
        )
        .unwrap();
    assert_eq!(read.window.text, "No");
    assert_eq!(read.window.next_start, Some(4));
    assert_eq!(serde_json::to_value(&found).unwrap()["start"], 2);
    assert!(doc.grep(&query("gone")).unwrap().matches.is_empty());
}

#[test]
fn markdown_keeps_a_lone_indented_item_and_a_body_without_paragraphs() {
    let item = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Only</w:t></w:r></w:p>"#;
    let numbering = format!(
        r#"<w:numbering {NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
    );
    let doc = open(item, &[("numbering", &numbering)]);
    assert_eq!(
        doc.read_from(&Default::default()).unwrap().text,
        "1. Only\n"
    );
    assert_eq!(markdown(&doc), 1);
    let item = &listed(&doc, json!({})).items[0];
    assert_eq!(json!(item.list), json!({ "level": 1 }));
    let opaque = open(
        r#"<bofx:block xmlns:bofx="urn:fidelity" bofx:value="opaque"/>"#,
        &[],
    );
    markdown(&opaque);
    markdown(&open("<w:sectPr/>", &[]));
}

#[test]
fn blocks_without_paragraphs_stay_with_the_nearest_preceding_unit() {
    let doc = open(
        concat!(
            r#"<bofx:leading xmlns:bofx="urn:fidelity"/>"#,
            r#"<w:p><w:r><w:t>First</w:t></w:r></w:p>"#,
            r#"<bofx:middle xmlns:bofx="urn:fidelity"/>"#,
            r#"<w:p><w:r><w:t>Second</w:t></w:r></w:p>"#,
        ),
        &[],
    );
    let first = doc
        .read_from(&ReadFrom {
            max_chars: Some(1),
            format: ReadFormat::Markdown,
            ..Default::default()
        })
        .unwrap();
    assert!(first.text.contains("bofx:leading"));
    assert!(first.text.contains("First"));
    assert!(first.text.contains("bofx:middle"));
    assert!(!first.text.contains("Second"));
    assert_eq!(markdown(&doc), 2);
}

#[test]
fn symbols_and_text_boxes_show_in_markdown_and_stored_text_in_search() {
    let doc = open(
        concat!(
            r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>"#,
            r#"<w:t>a+b</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Beside</w:t></w:r><w:r><w:drawing "#,
            r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
            r#"<wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Box"/>"#,
            r#"<a:graphic><a:graphicData "#,
            r#"uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>"#,
            r#"<wps:cNvPr id="1" name="Box"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm>"#,
            r#"<a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>"#,
            r#"<a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>"#,
            r#"<w:p><w:r><w:t>Boxed one</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Boxed two</w:t></w:r></w:p>"#,
            r#"</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>"#,
            r#"</wp:inline></w:drawing></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>Last</w:t></w:r></w:p>"#,
        ),
        &[],
    );
    let read = |format| {
        let request = ReadFrom {
            format,
            ..Default::default()
        };
        doc.read_from(&request).unwrap().text
    };
    let text = read(ReadFormat::Text);
    assert!(text.starts_with("a+b\nBeside"), "{text}");
    assert!(!text.contains("Boxed"), "{text}");
    assert_eq!(doc.grep(&query("a+b")).unwrap().matches.len(), 1);
    assert!(doc.grep(&query("Boxed")).unwrap().matches.is_empty());
    let shown = read(ReadFormat::Markdown);
    assert!(shown.contains("α+β"), "{shown}");
    assert!(shown.contains("> Boxed one\n>\n> Boxed two"), "{shown}");
    assert_eq!(markdown(&doc), 3);
}

#[test]
fn edits_using_repaired_refs_refresh_search_and_portions() {
    let mut doc = open(
        r#"<w:p w14:paraId="13000001"><w:r><w:t>One</w:t></w:r></w:p><w:p w14:paraId="13000001"><w:r><w:t>Two</w:t></w:r></w:p>"#,
        &[],
    );
    let found = doc.grep(&query("Two")).unwrap().matches.remove(0);
    assert_ne!(found.reference, "13000001");
    assert_eq!(
        doc.document().paragraphs()[1].para_id.as_deref(),
        Some(found.reference.as_str())
    );
    let request = ReadFrom {
        from: Some(found.anchor.clone()),
        ..Default::default()
    };
    assert_eq!(doc.read_from(&request).unwrap().text, "Two\n");
    let proposal = doc
        .propose(
            serde_json::from_value(json!({
                "author": "Agent",
                "edits": [{"op": "replaceText", "target": found.anchor, "text": "New"}]
            }))
            .unwrap(),
        )
        .unwrap();
    doc.accept(&proposal.id, &Default::default()).unwrap();
    assert_eq!(doc.read_from(&request).unwrap().text, "New\n");
    assert!(doc.grep(&query("Two")).unwrap().matches.is_empty());
    doc.document_mut().model_mut().body.content.swap(0, 1);
    assert_eq!(
        doc.read_from(&Default::default()).unwrap().text,
        "New\nOne\n"
    );
}
