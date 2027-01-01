use betteroffice_agents::pptx::{Anchor, OutlineOptions, ProposalEdit, ProposeRequest};
use betteroffice_agents::{
    GrepOptions, PptxAgentPresentation, ReadFormat, ReadFrom, ReadOptions, open_pptx,
};
use betteroffice_pptx::{EditCtx, EditRequest, EditStep, PptxExportOptions, TextTarget};
use serde_json::json;

fn shape(id: u32, placeholder: &str, paragraphs: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr>{placeholder}</p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="800000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp>"#
    )
}

fn paragraph(text: &str) -> String {
    format!("<a:p><a:r><a:t>{text}</a:t></a:r></a:p>")
}

fn deck(first: &str, second: &str) -> PptxAgentPresentation {
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let ns = format!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{rel}""#
    );
    let tree = |body: &str| {
        format!(
            r#"<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{body}</p:spTree>"#
        )
    };
    let relationships = |links: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            relationships(&format!(r#"<Relationship Id="doc" Type="{rel}/officeDocument" Target="ppt/presentation.xml"/>"#)),
        ),
        (
            "ppt/presentation.xml",
            format!(r#"<p:presentation {ns}><p:sldIdLst><p:sldId id="256" r:id="a"/><p:sldId id="257" r:id="b"/></p:sldIdLst><p:sldSz cx="6096000" cy="3429000"/></p:presentation>"#),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            relationships(&format!(r#"<Relationship Id="a" Type="{rel}/slide" Target="slides/slide1.xml"/><Relationship Id="b" Type="{rel}/slide" Target="slides/slide2.xml"/>"#)),
        ),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            relationships(&format!(r#"<Relationship Id="layout" Type="{rel}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>"#)),
        ),
        (
            "ppt/slideLayouts/slideLayout1.xml",
            format!(r#"<p:sldLayout {ns} type="obj"><p:cSld name="Agenda">{}</p:cSld></p:sldLayout>"#, tree("")),
        ),
        (
            "ppt/slides/slide1.xml",
            format!(r#"<p:sld {ns} show="0"><p:cSld>{}</p:cSld></p:sld>"#, tree(first)),
        ),
        (
            "ppt/slides/slide2.xml",
            format!(r#"<p:sld {ns}><p:cSld>{}</p:cSld></p:sld>"#, tree(second)),
        ),
    ]
    .into_iter()
    .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
    .collect::<Vec<_>>();
    open_pptx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn group() -> String {
    let list =
        r#"<a:p><a:pPr lvl="2"><a:buChar char="•"/></a:pPr><a:r><a:t>😀 Item</a:t></a:r></a:p>"#;
    let child = shape(5, "", &(paragraph("Lead") + list));
    format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{child}</p:grpSp>"#
    )
}

fn table() -> String {
    let cell = |body: String| format!("<a:tc><a:txBody><a:bodyPr/>{body}</a:txBody></a:tc>");
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="800000"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
        <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1000000"/><a:gridCol w="1000000"/></a:tblGrid>
        <a:tr h="400000">{}{}</a:tr><a:tr h="400000">{}<a:tc><a:tcPr/></a:tc></a:tr>
        </a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#,
        cell(paragraph("A") + &paragraph("Cell")),
        cell(paragraph("B")),
        cell(paragraph("C")),
    )
}

fn query(text: &str) -> GrepOptions {
    GrepOptions {
        query: text.into(),
        ..Default::default()
    }
}

#[test]
fn hidden_slide_uses_its_named_layout_and_title_placeholder_before_other_text() {
    let title = "😀".repeat(80);
    let first = shape(2, "", &paragraph("Front"))
        + &shape(
            3,
            r#"<p:ph type="ctrTitle"/>"#,
            &paragraph(&format!("{title}!")),
        )
        + &group();
    let deck = deck(&first, &shape(2, "", &paragraph("Fallback")));
    let mut options = OutlineOptions {
        offset: 0,
        limit: Some(1),
    };
    let page = deck.outline(&options).unwrap();
    assert_eq!((page.total, page.next_offset), (2, Some(1)));
    assert_eq!(
        json!(page.slides[0]),
        json!({
            "index": 1, "id": "slide:0:256", "title": title, "titleTruncated": true,
            "layoutId": "ppt/slideLayouts/slideLayout1.xml", "layoutName": "Agenda",
            "hidden": true, "hasNotes": false, "shapeCount": 4
        })
    );
    options.offset = 1;
    assert_eq!(deck.outline(&options).unwrap().slides[0].title, "Fallback");
    options.offset = 3;
    assert_eq!(deck.outline(&options).unwrap_err().code, "INVALID_ARGUMENT");
    options.offset = 0;
    options.limit = Some(101);
    assert_eq!(deck.outline(&options).unwrap_err().code, "INVALID_ARGUMENT");
}

#[test]
fn group_and_box_anchors_bound_text_and_grep_accepts_only_story_ids() {
    let deck = deck(&(shape(2, "", &paragraph("Item")) + &group()), "");
    let hits = deck.grep(&query("item")).unwrap().matches;
    assert_eq!(hits.len(), 2);
    let mut paged = GrepOptions {
        limit: Some(1),
        ..query("item")
    };
    paged.cursor = deck.grep(&paged).unwrap().next_cursor;
    let mut second = deck.grep(&paged).unwrap().matches;
    second[0].found.clone_from(&hits[1].found);
    assert_eq!(second, hits[1..]);
    let read = deck
        .read(
            &format!("para:{}:1", hits[1].story),
            &ReadOptions {
                start: 3,
                length: Some(2),
            },
        )
        .unwrap();
    assert_eq!(read.reference, hits[1].reference);
    assert_eq!(
        (read.window.text.as_str(), read.window.next_start),
        ("It", Some(5))
    );
    let front = deck.anchor_at(1, &hits[0].shape_id).unwrap();
    let group = deck.anchor_at(1, "slide:0:256:shape:1").unwrap();
    let page = deck
        .read_from(&ReadFrom {
            from: Some(front),
            to: Some(group.clone()),
            ..Default::default()
        })
        .unwrap();
    assert_eq!(page.text, "[Slide 1]\nItem\n");
    let page = deck
        .read_from(&ReadFrom {
            from: Some(group),
            to: Some(hits[1].anchor.clone()),
            ..Default::default()
        })
        .unwrap();
    assert_eq!(page.text, "Lead\n");
    let mut scoped = query("item");
    scoped.story = Some(hits[1].story.clone());
    let mut second = deck.grep(&scoped).unwrap().matches;
    second[0].found.clone_from(&hits[1].found);
    assert_eq!(second, hits[1..]);
    scoped.story = Some(hits[0].shape_id.clone());
    assert_eq!(deck.grep(&scoped).unwrap_err().code, "UNKNOWN_STORY");
    assert_eq!(
        deck.anchor_at(2, &hits[0].shape_id).unwrap_err().code,
        "UNKNOWN_SHAPE"
    );
    assert_eq!(deck.anchor_at(0, "").unwrap_err().code, "UNKNOWN_SLIDE");
}

#[test]
fn list_and_cell_hits_select_editable_ranges_and_split_both_formats() {
    let deck = deck(&(group() + &table()), "");
    for (word, local, absolute) in [("Item", 3, 8), ("Cell", 0, 2)] {
        let hit = deck.grep(&query(word)).unwrap().matches.remove(0);
        assert_eq!(json!(hit)["start"], local);
        let read = deck.read(&hit.reference, &ReadOptions::default()).unwrap();
        assert!(read.editable);
        assert_eq!(json!(read)["ref"], hit.reference);
        assert!(read.window.text.ends_with(word));
        let Anchor::Text(range) = &hit.anchor else {
            panic!()
        };
        assert_eq!(range.start, absolute);
        let request = EditRequest {
            expect_version: deck.presentation().version(),
            source: Default::default(),
            history: Default::default(),
            steps: vec![EditStep::ReplaceText {
                target: TextTarget::Range(range.clone()),
                text: "New".into(),
                expect: None,
            }],
        };
        deck.presentation()
            .validate_edits(&request)
            .unwrap()
            .unwrap();
        for format in [ReadFormat::Text, ReadFormat::Markdown] {
            let before = deck
                .read_from(&ReadFrom {
                    to: Some(hit.anchor.clone()),
                    format,
                    ..Default::default()
                })
                .unwrap();
            let at = deck
                .read_from(&ReadFrom {
                    from: Some(hit.anchor.clone()),
                    max_chars: Some(1),
                    format,
                    ..Default::default()
                })
                .unwrap();
            assert!(!before.text.contains(word));
            assert!(at.text.contains(word));
            assert_eq!(at.parts[0].anchor, read.anchor);
        }
    }
}

fn join(deck: &PptxAgentPresentation, format: ReadFormat) -> String {
    let mut request = ReadFrom {
        max_chars: Some(1),
        format,
        ..Default::default()
    };
    let mut text = String::new();
    loop {
        let page = deck.read_from(&request).unwrap();
        if let Some(from) = &request.from {
            assert_eq!(from, &page.parts[0].anchor);
        }
        text.push_str(&page.text);
        if page.next.is_none() {
            return text;
        }
        assert_ne!(request.from, page.next);
        request.from = page.next;
    }
}

#[test]
fn portions_preserve_table_columns_empty_cells_notes_and_slides_without_text() {
    let deck = deck(&(group() + &table()), "");
    deck.presentation()
        .set_slide_notes(&EditCtx::local("Editor"), "slide:0:256", "Discuss")
        .unwrap();
    assert_eq!(
        join(&deck, ReadFormat::Text),
        "[Slide 1]\nLead\n😀 Item\nA Cell\tB\nC\t\nNotes: Discuss\n[Slide 2]\n"
    );
    let expected = deck
        .presentation()
        .export_markdown(&PptxExportOptions {
            include_hidden_slides: Some(true),
            include_notes: Some(true),
            ..Default::default()
        })
        .unwrap()
        .unwrap()
        .content
        .markdown;
    assert!(expected.contains("Discuss"));
    assert!(expected.contains("<table>"));
    assert_eq!(join(&deck, ReadFormat::Markdown), expected);
}

fn blank(id: u32) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#
    )
}

#[test]
fn a_shape_without_text_is_read_with_the_text_before_it() {
    let shapes = shape(2, "", &paragraph("One"))
        + &shape(3, "", &paragraph("Two"))
        + &blank(4)
        + &shape(5, "", &paragraph("Three"));
    let deck = deck(&shapes, "");
    let from = deck.anchor_at(1, "slide:0:256:shape:2").unwrap();
    let read = |from, to| {
        let request = ReadFrom {
            from,
            to,
            ..Default::default()
        };
        deck.read_from(&request).unwrap().text
    };
    assert_eq!(read(Some(from.clone()), None), "Two\nThree\n[Slide 2]\n");
    assert_eq!(read(None, Some(from)), "[Slide 1]\nOne\n");
}

#[test]
fn slides_without_text_are_units_of_their_own() {
    let deck = deck(&blank(2), &(blank(2) + &blank(3)));
    let overview = deck.overview().unwrap();
    assert_eq!((overview.slides, overview.paragraphs), (2, 0));
    let listed = json!(deck.list(&Default::default()).unwrap());
    assert_eq!(
        (&listed["items"], &listed["total"]),
        (&json!([]), &json!(0))
    );
    for format in [ReadFormat::Text, ReadFormat::Markdown] {
        let mut request = ReadFrom {
            max_chars: Some(1),
            format,
            ..Default::default()
        };
        let first = deck.read_from(&request).unwrap();
        assert_eq!(
            first.next,
            Some(deck.anchor_at(2, "slide:1:257:shape:0").unwrap())
        );
        request.from = Some(deck.anchor_at(2, "slide:1:257:shape:1").unwrap());
        let last = deck.read_from(&request).unwrap();
        assert!(!last.text.is_empty());
        assert_eq!(last.parts[0].anchor, first.next.unwrap());
        assert_eq!(first.text + &last.text, join(&deck, format));
    }
    assert_eq!(join(&deck, ReadFormat::Text), "[Slide 1]\n[Slide 2]\n");
}

#[test]
fn paragraph_refs_follow_moves_and_cached_output_tracks_edits_and_accepted_proposals() {
    let mut deck = deck(
        &shape(2, "", &paragraph("Old")),
        &shape(2, "", &paragraph("Last")),
    );
    let hit = deck.grep(&query("old")).unwrap().matches.remove(0);
    assert_eq!(hit.reference, "p1");
    assert!(join(&deck, ReadFormat::Markdown).contains("Old"));
    let ctx = EditCtx::local("Editor");
    deck.presentation()
        .move_slide(&ctx, "slide:1:257", 0)
        .unwrap();
    let read = deck.read("p1", &ReadOptions::default()).unwrap();
    assert_eq!((read.slide, read.window.text.as_str()), (2, "Old"));
    let proposal = deck
        .propose(ProposeRequest {
            author: "Agent".into(),
            note: None,
            edits: vec![
                ProposalEdit::ReplaceText {
                    story_id: hit.story.clone(),
                    start: 0,
                    end: 3,
                    text: "New".into(),
                    style: None,
                }
                .into(),
            ],
        })
        .unwrap();
    assert!(join(&deck, ReadFormat::Markdown).contains("Old"));
    deck.accept(&proposal.id).unwrap();
    assert!(join(&deck, ReadFormat::Markdown).contains("New"));
    deck.presentation_mut()
        .insert_text(&ctx, &hit.story, 3, "er", &Default::default())
        .unwrap();
    assert!(join(&deck, ReadFormat::Markdown).contains("Newer"));
    assert_eq!(
        deck.read("p9", &ReadOptions::default()).unwrap_err().code,
        "UNKNOWN_REF"
    );
}
