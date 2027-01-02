//! One export feature per package: numbering counters, source grids, revisions, field results,
//! comments, shared identities, breaks, relationships, placeholders, Markdown tables and limits.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use docx_edit::session::free;
use docx_edit::structured::{
    Anchor, Block, BlockKind, CachedResult, Diagnostic, DiagnosticCode, DocxStructuredContent,
    ExportError, ExportFailureCode, ExportOptions, FormattingMark, Inline, InlineKind,
    MAX_BYTES_LIMIT, MarkdownContent, MarkdownOptions, RevisionKind, RevisionView, StoryKind,
    StorySelection, UnlocatedReason, VerticalMerge, export_docx_markdown,
    export_docx_markdown_with_options, export_docx_structured, export_package_structured,
    render_docx_markdown,
};
use docx_edit::{
    ChangeTarget, EditCtx, EditingDoc, InlineFormatDelta, RawOp, StoryRange, seed_from_docx,
};
use fixture::{Package, image, para, run};
use yrs::{Map, MapRef, ReadTxn, Transact};

const COMMENTS: &str = "comments";

fn options(view: RevisionView) -> ExportOptions {
    ExportOptions::new(view)
}

fn with_stories(view: RevisionView, stories: &[StorySelection]) -> ExportOptions {
    ExportOptions {
        stories: Some(stories.to_vec()),
        ..options(view)
    }
}

fn export(bytes: &[u8], options: &ExportOptions) -> DocxStructuredContent {
    export_docx_structured(bytes, options).unwrap()
}

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(8080);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn body(content: &DocxStructuredContent) -> &[Block] {
    &content.stories[0].blocks
}

fn inlines(block: &Block) -> &[Inline] {
    match &block.content {
        BlockKind::Paragraph { paragraph }
        | BlockKind::Heading { paragraph, .. }
        | BlockKind::ListItem { paragraph, .. } => &paragraph.inlines,
        other => panic!("not a paragraph: {other:?}"),
    }
}

fn label(inline: &Inline) -> String {
    match &inline.content {
        InlineKind::Text { text, .. } => text.clone(),
        InlineKind::Tab => "<tab>".to_owned(),
        InlineKind::Break { break_type } => format!("<{break_type:?}>"),
        InlineKind::Image { .. } => "<image>".to_owned(),
        InlineKind::Field { .. } => "<field>".to_owned(),
        InlineKind::Unsupported { element, .. } => format!("<{element}>"),
        other => format!("{other:?}"),
    }
}

fn labels(block: &Block) -> Vec<String> {
    inlines(block).iter().map(label).collect()
}

fn paragraph<'a>(content: &'a DocxStructuredContent, para_id: &str) -> &'a Block {
    body(content)
        .iter()
        .find(|block| {
            matches!(&block.anchor, Anchor::Paragraph { para_id: id, .. } if id == para_id)
                && paragraph_like(block)
        })
        .unwrap_or_else(|| panic!("no paragraph {para_id}"))
}

fn paragraph_like(block: &Block) -> bool {
    matches!(
        block.content,
        BlockKind::Paragraph { .. } | BlockKind::Heading { .. } | BlockKind::ListItem { .. }
    )
}

fn count(content: &DocxStructuredContent, code: DiagnosticCode) -> usize {
    content
        .diagnostics
        .iter()
        .filter(|diagnostic| diagnostic.code == code)
        .count()
}

fn numbered(id: &str, num: u32, level: u32, text: &str) -> String {
    format!(
        r#"<w:p w14:paraId="{id}"><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr></w:pPr>{}</w:p>"#,
        run(text)
    )
}

fn numbering_part(abstracts: &str, instances: &str) -> String {
    format!(
        r#"<w:numbering {}>{abstracts}{instances}</w:numbering>"#,
        fixture::namespaces()
    )
}

fn markers(content: &DocxStructuredContent) -> Vec<Option<String>> {
    body(content)
        .iter()
        .filter_map(|block| match &block.content {
            BlockKind::ListItem { list, .. } => Some(list.marker.clone()),
            _ => None,
        })
        .collect()
}

#[test]
fn list_counters_follow_starts_overrides_and_restarts() {
    let abstracts = concat!(
        r#"<w:abstractNum w:abstractNumId="0">"#,
        r#"<w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#,
        r#"<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/><w:lvlRestart w:val="0"/></w:lvl>"#,
        r#"<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%3."/></w:lvl>"#,
        r#"</w:abstractNum>"#
    );
    let instances = concat!(
        r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#,
        r#"<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>"#,
        r#"<w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#
    );
    let paragraphs = [
        (1, 0),
        (1, 1),
        (1, 2),
        (1, 0),
        (1, 1),
        (1, 2),
        (2, 0),
        (3, 0),
        (3, 0),
        (1, 0),
    ];
    let xml: String = paragraphs
        .iter()
        .enumerate()
        .map(|(index, (num, level))| {
            numbered(
                &format!("1000{index:04}"),
                *num,
                *level,
                &format!("Item {index}"),
            )
        })
        .collect();
    let bytes = Package::new(&xml)
        .numbering(&numbering_part(abstracts, instances))
        .bytes();
    let content = export(&bytes, &options(RevisionView::Accepted));
    let expected = ["5.", "a.", "i.", "6.", "b.", "i.", "7.", "1.", "2.", "8."];
    assert_eq!(
        markers(&content),
        expected.map(|marker| Some(marker.to_owned()))
    );
    let doc = open(&bytes);
    let rendered: Vec<Option<String>> =
        docx_edit::bridge::yrs_doc_to_layout_blocks(&doc, "body", &Default::default())
            .unwrap()
            .into_iter()
            .filter_map(|block| match block {
                docx_layout::types::LayoutBlock::Paragraph(paragraph) => {
                    Some(paragraph.attrs?.list_marker)
                }
                _ => None,
            })
            .collect();
    assert_eq!(
        rendered,
        markers(&content),
        "the renderer reads the same markers"
    );
}

#[test]
fn invalid_numbering_levels_are_diagnosed_without_counters() {
    let abstracts = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#;
    let xml = [
        numbered("20000001", 1, 12, "Too deep"),
        numbered("20000002", 1, 0, "First"),
    ]
    .concat();
    let bytes = Package::new(&xml)
        .numbering(&numbering_part(
            abstracts,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#,
        ))
        .bytes();
    let content = export(&bytes, &options(RevisionView::Accepted));
    let BlockKind::ListItem { list, .. } = &paragraph(&content, "20000001").content else {
        panic!("a numbered paragraph stays a list item");
    };
    assert_eq!((list.level, list.marker.as_deref()), (8, None));
    assert!(content.diagnostics.iter().any(|diagnostic| {
        diagnostic.code == DiagnosticCode::UnsupportedNumbering
            && diagnostic.message.contains("outside 0..8")
    }));
    assert_eq!(markers(&content)[1].as_deref(), Some("1."));
}

fn tables(content: &DocxStructuredContent) -> Vec<&docx_edit::structured::TableData> {
    body(content)
        .iter()
        .filter_map(|block| match &block.content {
            BlockKind::Table { table } => Some(table),
            _ => None,
        })
        .collect()
}

fn table_xml(rows: usize, columns: usize, merged: bool) -> String {
    let grid = r#"<w:gridCol w:w="900"/>"#.repeat(columns);
    let mut xml = format!("<w:tbl><w:tblGrid>{grid}</w:tblGrid>");
    for row in 0..rows {
        xml.push_str("<w:tr>");
        for column in 0..columns {
            let merge = match (merged, row, column) {
                (true, 0, 0) => r#"<w:vMerge w:val="restart"/>"#,
                (true, _, 0) => "<w:vMerge/>",
                _ => "",
            };
            let id = format!("3{:07X}", row * columns + column);
            let content = para(&id, &run(&format!("R{row}C{column}")));
            xml.push_str(&format!("<w:tc><w:tcPr>{merge}</w:tcPr>{content}</w:tc>"));
        }
        xml.push_str("</w:tr>");
    }
    xml.push_str("</w:tbl>");
    xml
}

fn around_table(table: &str) -> Vec<u8> {
    Package::new(&format!(
        "{}{table}{}",
        para("31000000", &run("Before")),
        para("31000001", &run("After"))
    ))
    .bytes()
}

#[test]
fn the_byte_limit_keeps_the_longest_prefix_of_numbered_rows() {
    let cell: String = (0..40)
        .map(|index| {
            let color = if index % 2 == 0 { "FF0000" } else { "0000FF" };
            format!(r#"<w:r><w:rPr><w:color w:val="{color}"/></w:rPr><w:t>x</w:t></w:r>"#)
        })
        .collect();
    let row = format!(
        "<w:tr>{}</w:tr>",
        format!("<w:tc><w:p>{cell}</w:p></w:tc>").repeat(10)
    );
    let split = format!(
        "<w:tbl><w:tblGrid>{}</w:tblGrid>{}</w:tbl>",
        r#"<w:gridCol w:w="900"/>"#.repeat(10),
        row.repeat(200)
    );
    for table in [table_xml(200, 10, false), split] {
        assert_longest_prefix(&around_table(&table));
    }
}

fn assert_longest_prefix(bytes: &[u8]) {
    let full = export(bytes, &options(RevisionView::Accepted));
    let rows = &tables(&full)[0].rows;
    assert_eq!(rows.len(), 200);
    let limit = 1_048_576;
    let mut limited = ExportOptions {
        max_bytes: Some(limit),
        ..options(RevisionView::Accepted)
    };
    let mut cut = export(bytes, &limited);
    assert!(cut.truncated);
    assert_eq!(count(&cut, DiagnosticCode::Truncated), 1);
    assert_eq!(body(&cut).len(), 2);
    assert_eq!(body(&cut)[0], body(&full)[0]);
    let kept = tables(&cut)[0].rows.len();
    assert!((1..200).contains(&kept));
    assert_eq!(tables(&cut)[0].rows, rows[..kept]);
    let size = serde_json::to_vec(&cut).unwrap().len();
    assert!(size <= limit as usize);
    limited.max_bytes = Some(size as u32);
    assert_eq!(export(bytes, &limited), cut);
    let BlockKind::Table { table } = &mut cut.stories[0].blocks[1].content else {
        panic!("expected the table after Before");
    };
    table.rows.push(rows[kept].clone());
    assert!(serde_json::to_vec(&cut).unwrap().len() > limit as usize);
}

#[test]
fn a_span_past_the_last_row_does_not_cost_the_table_its_rows() {
    let mut content = export(
        &around_table(&table_xml(2, 2, true)),
        &options(RevisionView::Accepted),
    );
    content.stories[0].blocks.truncate(2);
    let BlockKind::Table { table } = &mut content.stories[0].blocks[1].content else {
        panic!("expected the table after Before");
    };
    table.rows[1].cells[1].row_span = 2;
    let BlockKind::Paragraph { paragraph } = &mut table.rows[1].cells[1].blocks[0].content else {
        panic!("expected the paragraph of the cell");
    };
    paragraph.inlines[0].content = InlineKind::Text {
        text: "x".repeat(2_000),
        display_text: None,
    };
    let full = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    let limit = MarkdownOptions {
        max_bytes: Some(full.markdown.len() as u32 - 1),
        ..Default::default()
    };
    let cut = render_docx_markdown(&content, &limit).unwrap();
    assert!(cut.truncated && cut.markdown.contains("R0C1"));
}

#[test]
fn a_hidden_break_does_not_count_against_the_block_limit() {
    let body = para("34000010", &run("Before")) + &para("34000011", &run("After"));
    let doc = open(&Package::new(&body).bytes());
    let deleted = RawOp::InsertEmbed {
        index: doc.paragraph_mark_position("34000010").unwrap().index + 1,
        kind: "pageBreak".to_owned(),
        payload: Vec::new(),
        attrs: [("del".into(), yrs::Any::from("1"))].into_iter().collect(),
    };
    doc.apply_raw_ops("body", vec![deleted], &EditCtx::local("", ""))
        .unwrap();
    for (view, truncated) in [
        (RevisionView::Accepted, false),
        (RevisionView::Markup, true),
    ] {
        let limited = ExportOptions {
            max_blocks: Some(2),
            ..options(view)
        };
        let content = doc.export_structured(&limited).unwrap().content;
        assert_eq!(content.truncated, truncated);
    }
}

#[test]
fn markdown_that_fits_its_limit_exactly_is_whole() {
    let long = para("34000000", &run(&"x".repeat(2_000)));
    for xml in [
        long.clone(),
        long.clone() + &para("34000002", ""),
        long + &table_xml(3, 2, false),
        table_xml(40, 2, true),
        numbered("34000001", 1, 0, &"y".repeat(2_000)),
    ] {
        let content = export(
            &Package::new(&xml).bytes(),
            &options(RevisionView::Accepted),
        );
        for block_markers in [None, Some(false)] {
            let render = |max_bytes: Option<usize>| {
                let options = MarkdownOptions {
                    max_bytes: max_bytes.map(|max_bytes| max_bytes as u32),
                    block_markers,
                };
                render_docx_markdown(&content, &options).unwrap()
            };
            let full = render(None);
            assert!(!full.truncated);
            assert_eq!(full.anchors.is_empty(), block_markers.is_some());
            assert_eq!(render(Some(full.markdown.len())), full);
            let cut = render(Some(full.markdown.len() - 1));
            assert!(cut.truncated && cut.markdown.len() < full.markdown.len());
        }
    }
}

#[test]
fn markdown_keeps_a_table_whose_json_exceeds_the_byte_limit() {
    let bytes = around_table(&table_xml(200, 10, false));
    let base = options(RevisionView::Accepted);
    let limited = ExportOptions {
        max_bytes: Some(1_048_576),
        ..base.clone()
    };
    let full = export_docx_markdown(&bytes, &base).unwrap();
    assert!(!full.truncated && full.markdown.ends_with("After\n"));
    assert_eq!(export_docx_markdown(&bytes, &limited).unwrap(), full);
    let json =
        free::export_docx_markdown_json(&bytes, &serde_json::to_string(&limited).unwrap()).unwrap();
    let result: serde_json::Value = serde_json::from_str(&json).unwrap();
    assert_eq!(result["content"], serde_json::to_value(&full).unwrap());

    let doc = open(&bytes);
    let full = doc.export_markdown(&base).unwrap();
    assert!(!full.content.truncated && full.content.markdown.ends_with("After\n"));
    assert_eq!(doc.export_markdown(&limited).unwrap(), full);
}

#[test]
fn markdown_limits_match_rendering_the_whole_export() {
    let mut xml = numbered("32000000", 1, 0, "Item");
    xml.push_str(&numbered("32000001", 1, 0, &"\u{2003}".repeat(8_000)));
    xml.push_str(&table_xml(40, 2, true));
    for index in 0..100 {
        xml.push_str(&para(&format!("33{index:06X}"), &run(&"é*".repeat(80))));
    }
    let bytes = around_table(&xml);
    let base = options(RevisionView::Accepted);
    let full = export(&bytes, &base);
    assert!(!full.truncated);
    assert_eq!(markers(&full).len(), 2);
    for (limit, block_markers) in [1_024, 4_096, 20_000]
        .into_iter()
        .flat_map(|limit| [None, Some(false)].map(|block_markers| (limit, block_markers)))
    {
        let markdown = MarkdownOptions {
            max_bytes: Some(limit),
            block_markers,
        };
        let expected = render_docx_markdown(&full, &markdown).unwrap();
        let actual = export_docx_markdown_with_options(&bytes, &base, &markdown).unwrap();
        let either = export_docx_markdown_with_options(
            &bytes,
            &ExportOptions {
                max_bytes: Some(limit),
                ..base.clone()
            },
            &MarkdownOptions {
                max_bytes: Some(limit * 2),
                block_markers,
            },
        )
        .unwrap();
        assert_eq!(actual, either, "the smaller limit applies");
        assert_eq!(actual.markdown, expected.markdown);
        assert_eq!(actual.anchors, expected.anchors);
        assert_eq!(actual.truncated, expected.truncated);
        let notes = |diagnostics: &[Diagnostic]| -> Vec<Diagnostic> {
            let cut = |note: &&Diagnostic| note.code == DiagnosticCode::Truncated;
            diagnostics.iter().filter(cut).cloned().collect()
        };
        assert_eq!(notes(&actual.diagnostics), notes(&expected.diagnostics));
    }
}

const UNMARKED: MarkdownOptions = MarkdownOptions {
    max_bytes: None,
    block_markers: Some(false),
};

/// The lines of `markdown` that hold more than block markers.
fn shown_lines(markdown: &str) -> Vec<String> {
    let mut parts = markdown.split("<!-- docx-export:");
    let mut text = parts.next().unwrap_or_default().to_owned();
    for part in parts {
        text.push_str(part.split_once(" -->").unwrap().1);
    }
    text.lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect()
}

#[test]
fn markdown_without_block_markers_keeps_every_other_line() {
    let bytes = fixture::principal_docx();
    for view in [
        RevisionView::Accepted,
        RevisionView::Original,
        RevisionView::Markup,
    ] {
        let mut base = ExportOptions::new(view);
        base.stories = Some(vec![
            StorySelection::Body,
            StorySelection::Headers,
            StorySelection::Footers,
            StorySelection::Footnotes,
            StorySelection::Endnotes,
            StorySelection::Comments,
        ]);
        let marked = export_docx_markdown(&bytes, &base).unwrap();
        let unmarked = export_docx_markdown_with_options(&bytes, &base, &UNMARKED).unwrap();
        assert!(!marked.anchors.is_empty() && unmarked.anchors.is_empty());
        assert!(!unmarked.markdown.contains("docx-export:"));
        assert!(unmarked.markdown.contains("<!-- docx-story: body body -->"));
        // A number that does not follow the one before it starts a list of its own.
        let signed = marked.markdown.replace("\n7. Over", "\n7) Over");
        assert_eq!(shown_lines(&unmarked.markdown), shown_lines(&signed));
        assert_eq!(unmarked.diagnostics, marked.diagnostics);

        let content = export(&bytes, &base);
        assert_eq!(render_docx_markdown(&content, &UNMARKED).unwrap(), unmarked);
        let json = free::export_docx_markdown_json_with_options(
            &bytes,
            &serde_json::to_string(&base).unwrap(),
            r#"{"blockMarkers":false}"#,
        )
        .unwrap();
        let result: serde_json::Value = serde_json::from_str(&json).unwrap();
        assert_eq!(result["content"], serde_json::to_value(&unmarked).unwrap());
        let doc = open(&bytes);
        let live = doc.export_markdown_with_options(&base, &UNMARKED).unwrap();
        assert_eq!(live.content, unmarked);
    }
}

#[test]
fn lists_keep_their_numbers_and_levels_without_block_markers() {
    let abstracts = concat!(
        r#"<w:abstractNum w:abstractNumId="0">"#,
        r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#,
        r#"<w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl>"#,
        r#"<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>"#,
        r#"</w:abstractNum><w:abstractNum w:abstractNumId="1">"#,
        r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>"#,
        r#"</w:abstractNum>"#
    );
    let restart = r#"<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>"#;
    let instances = format!(
        r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/>{restart}</w:num><w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>"#
    );
    let xml = [
        numbered("36000001", 1, 0, "One"),
        numbered("36000002", 1, 1, "Starts at three"),
        numbered("36000003", 1, 1, "Goes on"),
        numbered("36000004", 1, 2, ""),
        numbered("36000005", 1, 2, "Bullet"),
        numbered("36000006", 1, 0, "Two"),
        para("36000007", ""),
        numbered("36000008", 1, 0, "Three"),
        numbered("36000009", 2, 0, "Restarts"),
        para("3600000A", &run("  Indented")),
        numbered("3600000B", 2, 0, "After text"),
        para("3600000C", &run("Text")),
        numbered("3600000D", 1, 0, "Four"),
        para("3600000E", ""),
        numbered("3600000F", 3, 0, "Bullets after numbers"),
        para("36000010", ""),
        numbered("36000011", 3, 0, "Bullets after bullets"),
        table_xml(2, 2, false),
    ]
    .concat();
    let bytes = Package::new(&xml)
        .numbering(&numbering_part(abstracts, &instances))
        .bytes();
    let base = options(RevisionView::Accepted);
    let unmarked = export_docx_markdown_with_options(&bytes, &base, &UNMARKED)
        .unwrap()
        .markdown;
    assert_eq!(
        unmarked.split("| R0C0").next().unwrap(),
        concat!(
            "<!-- docx-story: body body -->\n\n",
            "1. One\n\n",
            "    3. Starts at three\n",
            "    4. Goes on\n\n",
            "        - \n",
            "        - Bullet\n",
            "2. Two\n",
            "3. Three\n",
            "1) Restarts\n\n",
            "Indented\n\n",
            "2. After text\n\n",
            "Text\n\n",
            "4. Four\n",
            "* Bullets after numbers\n",
            "- Bullets after bullets\n\n",
        )
    );
}

#[test]
fn hidden_text_and_its_notes_do_not_count_against_the_markdown_limit() {
    let secret = "secret".repeat(1_000);
    let hidden = |content: &str| format!("<w:r><w:rPr><w:vanish/></w:rPr>{content}</w:r>");
    let body = para(
        "35000000",
        &[
            hidden(&format!("<w:t>{secret}</w:t>")),
            hidden(r#"<w:footnoteReference w:id="1"/>"#),
            run("Shown"),
        ]
        .concat(),
    ) + &para("35000001", &run("After"));
    let notes = format!(
        r#"<w:footnotes {}><w:footnote w:id="1">{}</w:footnote></w:footnotes>"#,
        fixture::NS,
        para("35000002", &run(&secret))
    );
    let bytes = Package::new(&body)
        .part(
            "footnotes.xml",
            "rIdNotes",
            "footnotes",
            "footnotes",
            &notes,
        )
        .bytes();
    let base = ExportOptions {
        stories: Some(vec![StorySelection::Body, StorySelection::Footnotes]),
        ..options(RevisionView::Accepted)
    };
    assert_eq!(export(&bytes, &base).stories.len(), 2);
    let full = export_docx_markdown(&bytes, &base).unwrap();
    assert!(!full.truncated && full.markdown.ends_with("After\n"));
    assert!(!full.markdown.contains("secret"), "{}", full.markdown);
    let limited = ExportOptions {
        max_bytes: Some(1_024),
        ..base
    };
    assert_eq!(export_docx_markdown(&bytes, &limited).unwrap(), full);
}

#[test]
fn markdown_refuses_out_of_range_byte_limits() {
    let bytes = around_table(&table_xml(1, 1, false));
    let doc = open(&bytes);
    for (limit, code) in [
        (16, ExportFailureCode::InvalidOptions),
        (MAX_BYTES_LIMIT + 1, ExportFailureCode::LimitExceeded),
    ] {
        let options = ExportOptions {
            max_bytes: Some(limit),
            ..options(RevisionView::Accepted)
        };
        let failure = doc.export_markdown(&options).unwrap_err().failure;
        assert_eq!(failure.code, code);
        assert_eq!(
            export_docx_markdown(&bytes, &options),
            Err(ExportError::Refused(failure))
        );
    }
}

#[test]
fn the_default_block_limit_counts_before_the_table_and_each_cell_paragraph() {
    let bytes = around_table(&table_xml(1_000, 10, false));
    let content = export(&bytes, &options(RevisionView::Accepted));
    assert!(content.truncated);
    assert_eq!(body(&content).len(), 2);
    let rows = &tables(&content)[0].rows;
    assert_eq!(rows.len(), 999);
    assert_eq!(labels(&rows[998].cells[9].blocks[0]), ["R998C9"]);
}

#[test]
fn markdown_keeps_complete_pipe_and_html_rows_with_their_markers() {
    for merged in [false, true] {
        let bytes = around_table(&table_xml(50, 2, merged));
        let mut content = export(&bytes, &options(RevisionView::Accepted));
        let BlockKind::Table { table } = &mut content.stories[0].blocks[1].content else {
            panic!("expected a table");
        };
        if merged {
            table.rows[49].grid_after = 1;
        }
        let rendered = render_docx_markdown(
            &content,
            &MarkdownOptions {
                max_bytes: Some(1_024),
                ..Default::default()
            },
        )
        .unwrap();
        let text = &rendered.markdown;
        assert!(rendered.truncated && text.len() <= 1_024, "{text}");
        assert!(text.contains("R0C1") && !text.contains("After"), "{text}");
        let kept = if merged {
            assert!(text.ends_with("</tr>\n</table>\n"), "{text}");
            let rows = text.matches("<tr>").count();
            assert!(text.contains(&format!("rowspan=\"{rows}\"")), "{text}");
            assert_eq!(rendered.anchors.len(), 3 + rows);
            rows
        } else {
            assert!(text.contains("| --- | --- |\n") && text.ends_with(" |\n"));
            let rows = text.lines().filter(|line| line.starts_with('|')).count() - 1;
            assert_eq!(rendered.anchors.len(), 2 + 2 * rows);
            rows
        };
        assert!(text.contains(&format!("R{}C1", kept - 1)));
        assert!(!text.contains(&format!("R{kept}C1")));
        assert_eq!(
            text.matches("<!-- docx-export:").count(),
            rendered.anchors.len()
        );
        for anchor in &rendered.anchors {
            assert!(text.contains(&format!("<!-- {} -->", anchor.marker)));
        }
        assert!(
            !rendered
                .diagnostics
                .iter()
                .any(|note| note.code == DiagnosticCode::MarkdownLossy)
        );
        let mut prefix = content.clone();
        prefix.stories[0].blocks.truncate(2);
        let BlockKind::Table { table } = &mut prefix.stories[0].blocks[1].content else {
            panic!("expected a table");
        };
        table.rows.truncate(kept + 1);
        if merged {
            table.rows[0].cells[0].row_span = (kept + 1) as u32;
        }
        let next = render_docx_markdown(&prefix, &MarkdownOptions::default()).unwrap();
        assert!(next.markdown.len() > 1_024);
        let exact = MarkdownOptions {
            max_bytes: Some(next.markdown.len() as u32),
            ..Default::default()
        };
        let cut = render_docx_markdown(&content, &exact).unwrap();
        assert_eq!(cut.markdown, next.markdown);
        assert_eq!(cut.anchors, next.anchors);
    }
}

#[test]
fn a_cut_clips_vertical_merges_on_the_source_grid_and_in_the_stream() {
    let bytes = around_table(&table_xml(12, 2, true));
    let limited = ExportOptions {
        max_blocks: Some(5),
        ..options(RevisionView::Accepted)
    };
    let source = export(&bytes, &limited);
    let replica = EditingDoc::new(9090);
    replica
        .apply_update_v1(&open(&bytes).encode_state_as_update_v1())
        .unwrap();
    let stream = replica.export_structured(&limited).unwrap().content;
    for content in [&source, &stream] {
        assert!(content.truncated);
        let rows = &tables(content)[0].rows;
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].cells[0].row_span, 2);
        let continuation = &rows[1].cells[0];
        assert_eq!(continuation.vertical_merge, VerticalMerge::Continue);
        assert_eq!(continuation.row_span, 0);
        let origin = continuation.merge_origin.unwrap();
        assert_eq!((origin.row, origin.column), (0, 0));
    }
    let omitted: Vec<_> = source
        .diagnostics
        .iter()
        .filter(|note| note.code == DiagnosticCode::MergeContinuationContentOmitted)
        .collect();
    assert_eq!(omitted.len(), 1);
    assert!(omitted[0].message.contains("row 1, column 0"));
    let exact = ExportOptions {
        max_bytes: Some(serde_json::to_vec(&source).unwrap().len() as u32),
        ..options(RevisionView::Accepted)
    };
    assert_eq!(export(&bytes, &exact), source);
}

#[test]
fn the_first_row_must_fit_and_a_control_must_fit_in_full() {
    let table = table_xml(50, 2, false);
    let control = format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="6"/></w:sdtPr><w:sdtContent>{table}</w:sdtContent></w:sdt>"#
    );
    let before = "<!-- docx-story: body body -->\n\n<!-- docx-export:0 -->\nBefore\n";
    let wide = table_xml(2, 40, false);
    for (xml, blocks, fits) in [(&table, 3, true), (&wide, 3, false), (&control, 6, false)] {
        let bytes = around_table(xml);
        let rendered = export_docx_markdown(
            &bytes,
            &ExportOptions {
                max_blocks: Some(blocks),
                ..options(RevisionView::Accepted)
            },
        )
        .unwrap();
        assert!(rendered.truncated);
        assert_eq!(rendered.markdown, before);
        assert_eq!(rendered.anchors.len(), 1);
        let content = export(&bytes, &options(RevisionView::Accepted));
        let rendered = render_docx_markdown(
            &content,
            &MarkdownOptions {
                max_bytes: Some(1_024),
                ..Default::default()
            },
        )
        .unwrap();
        assert!(rendered.truncated);
        if fits {
            assert!(rendered.markdown.contains("R0C1"));
        } else {
            assert_eq!(rendered.markdown, before);
            assert_eq!(rendered.anchors.len(), 1);
        }
    }
}

#[test]
fn vertical_merges_follow_the_source_grid() {
    let cell = |properties: &str, content: &str| {
        format!(r#"<w:tc><w:tcPr>{properties}</w:tcPr>{content}</w:tc>"#)
    };
    let column = concat!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p w14:paraId="30000001"><w:r><w:t>Top</w:t></w:r></w:p></w:tc></w:tr>"#,
        r#"<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p w14:paraId="30000002"><w:r><w:t>Hidden</w:t></w:r></w:p></w:tc></w:tr>"#,
        r#"</w:tbl>"#
    );
    let shifted = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{}{}</w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>{}</w:tr></w:tbl>"#,
        cell("", &para("30000003", &run("Left"))),
        cell(
            r#"<w:vMerge w:val="restart"/>"#,
            &para("30000004", &run("Right"))
        ),
        cell(r#"<w:vMerge/>"#, &para("30000005", "")),
    );
    let xml = format!(
        "{column}{}{shifted}{}",
        para("30000006", ""),
        para("30000007", "")
    );
    let content = export(
        &Package::new(&xml).bytes(),
        &options(RevisionView::Accepted),
    );
    let found = tables(&content);
    type Grid = Vec<Vec<(u32, u32, VerticalMerge, Option<(u32, u32)>)>>;
    let summary = |table: &docx_edit::structured::TableData| -> Grid {
        table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| {
                        (
                            cell.column,
                            cell.row_span,
                            cell.vertical_merge,
                            cell.merge_origin.map(|origin| (origin.row, origin.column)),
                        )
                    })
                    .collect()
            })
            .collect()
    };
    assert_eq!(
        summary(found[0]),
        [
            vec![(0, 2, VerticalMerge::Restart, None)],
            vec![(0, 0, VerticalMerge::Continue, Some((0, 0)))],
        ]
    );
    assert_eq!(
        summary(found[1]),
        [
            vec![
                (0, 1, VerticalMerge::None, None),
                (1, 2, VerticalMerge::Restart, None)
            ],
            vec![(1, 0, VerticalMerge::Continue, Some((0, 1)))],
        ]
    );
    assert_eq!(found[1].rows[1].grid_before, 1);
    assert_eq!(
        count(&content, DiagnosticCode::MergeContinuationContentOmitted),
        1,
        "the fully continuing row's text is omitted and diagnosed"
    );
}

#[test]
fn moves_and_tracked_drawings_follow_every_view() {
    let xml = format!(
        r#"<w:p w14:paraId="40000001">{}<w:moveFrom w:id="31" w:author="Ann" w:date="2026-02-01T00:00:00Z"><w:r><w:delText>moved</w:delText></w:r></w:moveFrom><w:moveTo w:id="32" w:author="Ann" w:date="2026-02-01T00:00:00Z"><w:r><w:t>placed</w:t></w:r></w:moveTo><w:del w:id="33" w:author="Bob" w:date="2026-02-02T00:00:00Z">{}</w:del></w:p>"#,
        run("Keep "),
        image("rIdImage", "Removed picture")
    );
    let bytes = Package::new(&xml)
        .rel("rIdImage", "image", "media/image1.png")
        .bytes();
    let view = |view| labels(&body(&export(&bytes, &options(view)))[0]);
    assert_eq!(view(RevisionView::Accepted), ["Keep placed"]);
    assert_eq!(view(RevisionView::Original), ["Keep moved", "<image>"]);
    let markup = export(&bytes, &options(RevisionView::Markup));
    let attributed: Vec<(String, Vec<RevisionKind>)> = inlines(&body(&markup)[0])
        .iter()
        .map(|inline| {
            (
                label(inline),
                inline
                    .revisions
                    .iter()
                    .map(|revision| revision.kind)
                    .collect(),
            )
        })
        .collect();
    assert_eq!(
        attributed,
        [
            ("Keep ".to_owned(), vec![]),
            ("moved".to_owned(), vec![RevisionKind::MoveFrom]),
            ("placed".to_owned(), vec![RevisionKind::MoveTo]),
            ("<image>".to_owned(), vec![RevisionKind::Deletion]),
        ]
    );
    let session = open(&bytes);
    let live = session
        .export_structured(&options(RevisionView::Accepted))
        .unwrap()
        .content;
    assert_eq!(labels(&body(&live)[0]), ["Keep placed"]);
}

fn field_results(block: &Block) -> Vec<(String, CachedResult)> {
    inlines(block)
        .iter()
        .filter_map(|inline| match &inline.content {
            InlineKind::Field {
                field_type,
                cached_result,
                ..
            } => Some((field_type.clone(), cached_result.clone())),
            _ => None,
        })
        .collect()
}

fn field_anchor(block: &Block) -> Anchor {
    inlines(block)
        .iter()
        .find(|inline| matches!(inline.content, InlineKind::Field { .. }))
        .unwrap()
        .anchor
        .clone()
}

fn complex_field(instruction: &str, result: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

fn form_field(kind: &str, data: &str, result: &str) -> String {
    complex_field(kind, result).replace(
        r#"<w:fldChar w:fldCharType="begin"/>"#,
        &format!(r#"<w:fldChar w:fldCharType="begin"><w:ffData>{data}</w:ffData></w:fldChar>"#),
    )
}

fn checkbox(state: &str, result: &str) -> String {
    form_field(
        "FORMCHECKBOX",
        &format!("<w:checkBox>{state}</w:checkBox>"),
        result,
    )
}

fn form_paragraph(content: &str) -> String {
    para("0E810001", &format!("{}{content}{}", run("L"), run("R")))
}

fn form_markdown(xml: &str, expected: &str, notes: &[DiagnosticCode]) {
    let bytes = Package::new(xml).bytes();
    let result = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    assert!(result.markdown.contains(expected), "{}", result.markdown);
    let fields: Vec<_> = result
        .diagnostics
        .iter()
        .map(|note| note.code)
        .filter(|code| {
            matches!(
                code,
                DiagnosticCode::FieldCachedResult | DiagnosticCode::MissingFieldResult
            )
        })
        .collect();
    assert_eq!(fields, notes);
}

#[test]
fn markdown_shows_legacy_checkboxes_without_results() {
    let checked = checkbox("<w:checked/>", "");
    let unchecked = checkbox("", "");
    let no_separator = checked.replace(r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#, "");
    let grid = r#"<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#;
    let cell = form_paragraph(&checked);
    let table = format!("<w:tbl>{grid}<w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>");
    let default = r#"<w:default w:val="1"/>"#;
    let off = format!(r#"{default}<w:checked w:val="0"/>"#);
    let own = checkbox(default, &run("Yes"));
    let cached: &[DiagnosticCode] = &[DiagnosticCode::FieldCachedResult];
    for (xml, expected, notes) in [
        (form_paragraph(&own), "LYesR", cached),
        (form_paragraph(&checked), "L☒R", &[]),
        (form_paragraph(&checkbox(default, &run(" "))), "L☒R", &[]),
        (form_paragraph(&checkbox(default, "")), "L☒R", &[]),
        (form_paragraph(&checkbox(&off, "")), "L☐R", &[]),
        (form_paragraph(&unchecked), "L☐R", &[]),
        (form_paragraph(&no_separator), "L☒R", &[]),
        (table, "L☒R |", &[]),
        (
            form_paragraph(&format!("{checked}{unchecked}")),
            "L☒☐R",
            &[],
        ),
    ] {
        form_markdown(&xml, expected, notes);
    }
}

#[test]
fn markdown_keeps_hidden_form_results_hidden() {
    let hidden = |item: &str| {
        let run = format!("<w:r><w:rPr><w:vanish/></w:rPr>{item}</w:r>");
        form_paragraph(&checkbox("<w:checked/>", &run))
    };
    let cached = &[DiagnosticCode::FieldCachedResult];
    form_markdown(&hidden("<w:t>Hidden</w:t>"), "LR", cached);

    let xml = hidden(r#"<w:footnoteReference w:id="1"/>"#);
    let notes = format!(
        r#"<w:footnotes {}><w:footnote w:id="1">{}</w:footnote></w:footnotes>"#,
        fixture::namespaces(),
        para("0E810002", &run("Hidden note"))
    );
    let bytes = Package::new(&xml)
        .part(
            "footnotes.xml",
            "rIdNotes",
            "footnotes",
            "footnotes",
            &notes,
        )
        .bytes();
    let options = with_stories(
        RevisionView::Accepted,
        &[StorySelection::Body, StorySelection::Footnotes],
    );
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(result.markdown.contains("LR"), "{}", result.markdown);
    assert!(!result.markdown.contains("Hidden note"));
    assert_note(&result, OMITTED_NOTE);
}

#[test]
fn markdown_preserves_a_nested_checkbox_result_and_its_notes() {
    let field = checkbox("<w:checked/>", &checkbox("", ""));
    let bytes = Package::new(&form_paragraph(&field)).bytes();
    let options = options(RevisionView::Accepted);
    let content = export(&bytes, &options);
    let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    assert_eq!(export_docx_markdown(&bytes, &options).unwrap(), rendered);
    assert!(rendered.markdown.contains("LR"));
}

#[test]
fn markdown_omits_bold_delimiters_around_a_checkbox_before_a_letter() {
    let bold = "<w:r><w:rPr><w:b/></w:rPr>";
    let field = checkbox("<w:checked/>", "").replacen("<w:r>", bold, 1);
    form_markdown(&form_paragraph(&field), "L☒R", &[]);
}

#[test]
fn markdown_shows_the_selected_form_list_entry() {
    let entries = r#"<w:listEntry w:val="One"/><w:listEntry w:val="*Two*"/>"#;
    let default = r#"<w:default w:val="1"/>"#;
    let selected = r#"<w:result w:val="1"/><w:default w:val="0"/>"#;
    let cached: &[DiagnosticCode] = &[DiagnosticCode::FieldCachedResult];
    let missing = &[
        DiagnosticCode::FieldCachedResult,
        DiagnosticCode::MissingFieldResult,
    ];
    let own = run("Own");
    for (state, list, result, expected, notes) in [
        (default, entries, own.as_str(), "LOwnR", cached),
        (selected, entries, "", r"L\*Two\*R", &[]),
        (default, entries, "", r"L\*Two\*R", &[]),
        ("", entries, "", "LOneR", &[]),
        (r#"<w:result w:val="2"/>"#, entries, "", "LR", missing),
        ("", "", "", "LR", missing),
    ] {
        let list = format!("<w:ddList>{state}{list}</w:ddList>");
        let field = form_field("FORMDROPDOWN", &list, result).replacen(
            "<w:r>",
            r#"<w:r><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>"#,
            1,
        );
        form_markdown(&form_paragraph(&field), expected, notes);
    }
}

#[test]
fn markdown_keeps_only_the_cached_result_of_a_form_text_field() {
    let data = r#"<w:textInput><w:default w:val="Default"/></w:textInput>"#;
    for (result, expected) in [(run("Own"), "LOwnR"), (String::new(), "LR")] {
        let field = form_field("FORMTEXT", data, &result);
        let bytes = Package::new(&form_paragraph(&field)).bytes();
        let options = options(RevisionView::Accepted);
        let content = export(&bytes, &options);
        let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
        assert_eq!(export_docx_markdown(&bytes, &options).unwrap(), rendered);
        assert!(rendered.markdown.contains(expected));
    }
}

fn form_control(properties: &str, content: &str) -> String {
    let props = format!(r#"<w:sdtPr><w:id w:val="1"/>{properties}</w:sdtPr>"#);
    format!("<w:sdt>{props}<w:sdtContent>{content}</w:sdtContent></w:sdt>")
}

#[test]
fn markdown_shows_only_empty_checkbox_controls() {
    let checked = r#"<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>"#;
    let unchecked = r#"<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>"#;
    let inline = |kind, content| form_paragraph(&form_control(kind, content));
    let empty = para("0E810002", "");
    let filled = para("0E810003", &run("Yes"));
    let heading = para("0E810004", r#"<w:pPr><w:outlineLvl w:val="0"/></w:pPr>"#);
    let item = numbered("0E810005", 1, 0, "");
    for (xml, expected) in [
        (inline(checked, ""), "L☒R"),
        (inline(unchecked, ""), "L☐R"),
        (inline(checked, &run("✓")), "L✓R"),
        (form_control(checked, &empty), "\n☒\n"),
        (form_control(checked, &heading), "\n# ☒\n"),
        (form_control(checked, &item), "\n- ☒\n"),
        (form_control(checked, &filled), "\nYes\n"),
        (inline("<w:dropDownList/>", ""), "LR"),
    ] {
        form_markdown(&xml, expected, &[]);
    }
    let multiple = form_control(checked, &format!("{empty}{filled}"));
    let bytes = Package::new(&multiple).bytes();
    let result = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    assert!(!result.markdown.contains('☒'));
}

#[test]
fn markdown_does_not_restore_revised_checkbox_content() {
    let checked = r#"<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>"#;
    for (tag, text, excluded) in [
        ("del", "delText", RevisionView::Accepted),
        ("ins", "t", RevisionView::Original),
    ] {
        let revision = format!(
            r#"<w:{tag} w:id="1" w:author="Ann"><w:r><w:{text}>☒</w:{text}></w:r></w:{tag}>"#
        );
        for xml in [
            form_paragraph(&form_control(checked, &revision)),
            form_control(checked, &para("0E810002", &revision)),
        ] {
            let bytes = Package::new(&xml).bytes();
            for view in [
                RevisionView::Accepted,
                RevisionView::Original,
                RevisionView::Markup,
            ] {
                let markdown = export_docx_markdown(&bytes, &options(view))
                    .unwrap()
                    .markdown;
                assert_eq!(
                    markdown.matches('☒').count(),
                    usize::from(view != excluded),
                    "{markdown}"
                );
                if view == RevisionView::Markup {
                    assert!(markdown.contains(&format!(">☒</{tag}>")), "{markdown}");
                }
            }
        }
    }
}

#[test]
fn structured_form_fields_and_controls_still_render_without_state() {
    let snapshot = |state| {
        let field = checkbox(&format!(r#"<w:checked w:val="{state}"/>"#), "");
        let props = format!(r#"<w14:checkbox><w14:checked w14:val="{state}"/></w14:checkbox>"#);
        let control = form_control(&props, "");
        let bytes = Package::new(&form_paragraph(&format!("{field}{control}"))).bytes();
        export(&bytes, &options(RevisionView::Accepted))
    };
    let content = snapshot(1);
    let json = serde_json::to_string(&content).unwrap();
    assert_eq!(json, serde_json::to_string(&snapshot(0)).unwrap());
    assert!(!json.contains(['☒', '☐']));
    assert_eq!(count(&content, DiagnosticCode::FieldCachedResult), 1);
    assert_eq!(count(&content, DiagnosticCode::MissingFieldResult), 1);
    let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    assert!(rendered.markdown.contains("LR"));
    assert!(!rendered.markdown.contains(['☒', '☐']));
}

#[test]
fn edited_markdown_shows_form_fields_and_authored_checkbox_values() {
    let control = form_control("<w14:checkbox/>", "");
    let field = checkbox("<w:checked/>", "");
    let bytes = Package::new(&para("0E810003", &format!("{control}{field}"))).bytes();
    let doc = open(&bytes);
    let value = yrs::Any::from_json(r#"{"kind":"checkbox","checked":true}"#).unwrap();
    doc.set_embed_attrs(
        &EditCtx::local("", ""),
        docx_edit::Position::new("body", 0),
        vec![("value".to_owned(), value)],
    )
    .unwrap();
    let options = options(RevisionView::Accepted);
    let result = doc.export_markdown(&options).unwrap().content;
    assert!(result.markdown.contains("☒☒"), "{}", result.markdown);
    assert!(
        !result
            .diagnostics
            .iter()
            .any(|note| note.code == DiagnosticCode::LegacyControlValue)
    );
}

#[test]
fn markdown_leaves_out_a_hidden_checkbox() {
    let hidden = "<w:r><w:rPr><w:vanish/></w:rPr>";
    let field = checkbox("<w:checked/>", "").replacen("<w:r>", hidden, 1);
    let bytes = Package::new(&form_paragraph(&field)).bytes();
    for options in visibility_options() {
        let result = export_docx_markdown(&bytes, &options).unwrap();
        assert!(result.markdown.contains("LR"), "{}", result.markdown);
    }
}

#[test]
fn structured_field_results_keep_runs_tabs_and_images() {
    let xml = [
        para(
            "50000001",
            &complex_field(
                " REF _Ref1 \\h ",
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r><w:r><w:tab/><w:t>plain</w:t></w:r>"#,
            ),
        ),
        para(
            "50000002",
            &complex_field(" INCLUDEPICTURE \"x\" ", &image("rIdImage", "Pictured")),
        ),
    ]
    .concat();
    let bytes = Package::new(&xml)
        .rel("rIdImage", "image", "media/image1.png")
        .bytes();
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        open(&bytes)
            .export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        let first = paragraph(&content, "50000001");
        let anchor = field_anchor(first);
        let results = field_results(first);
        let [(_, CachedResult::Inline { inlines })] = results.as_slice() else {
            panic!("an inline cached result");
        };
        let result: Vec<(String, Option<Vec<FormattingMark>>)> = inlines
            .iter()
            .map(|inline| (label(inline), inline.marks.clone()))
            .collect();
        assert_eq!(
            result,
            [
                ("Bold".to_owned(), Some(vec![FormattingMark::Bold])),
                ("<tab>".to_owned(), Some(vec![])),
                ("plain".to_owned(), Some(vec![])),
            ]
        );
        assert!(inlines.iter().all(|inline| inline.anchor == anchor));
        let second = paragraph(&content, "50000002");
        let results = field_results(second);
        let [(_, CachedResult::Inline { inlines })] = results.as_slice() else {
            panic!("an inline cached result");
        };
        assert!(matches!(
            &inlines[0].content,
            InlineKind::Image { alt_text: Some(alt), part: Some(part), .. }
                if alt == "Pictured" && part == "word/media/image1.png"
        ));
        let anchor = field_anchor(second);
        assert!(content.diagnostics.iter().any(|diagnostic| {
            diagnostic.code == DiagnosticCode::ImageDataOmitted
                && diagnostic.anchor.as_ref() == Some(&anchor)
        }));
    }
}

#[test]
fn numeric_field_result_blocks_stay_inside_their_field() {
    let xml = [
        para(
            "51000001",
            &format!(
                r#"{}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> 7 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>first</w:t></w:r>"#,
                run("Lead ")
            ),
        ),
        para("51000002", &run("second")),
        para("51000003", r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#),
        para("51000004", &run("after")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let content = export(&bytes, &options(RevisionView::Accepted));
    let owner = paragraph(&content, "51000001");
    let anchor = field_anchor(owner);
    let results = field_results(owner);
    let [(_, CachedResult::Blocks { blocks })] = results.as_slice() else {
        panic!("a block cached result: {:?}", field_results(owner));
    };
    let texts: Vec<String> = blocks.iter().map(|block| labels(block).concat()).collect();
    assert_eq!(texts, ["first", "second", ""]);
    assert!(blocks.iter().all(|block| block.anchor == anchor));
    assert!(
        body(&content)
            .iter()
            .all(|block| !matches!(&block.anchor, Anchor::Paragraph { para_id, .. } if para_id == "51000002")),
        "result blocks are not exported twice"
    );
    let markdown = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    let lead = markdown.markdown.find("Lead").unwrap();
    let second = markdown.markdown.find("second").unwrap();
    let after = markdown.markdown.find("after").unwrap();
    assert!(lead < second && second < after, "{}", markdown.markdown);
    assert_eq!(
        markdown.anchors.len(),
        markdown.markdown.matches("<!-- docx-export:").count()
    );
    assert!(markdown.anchors.iter().any(|entry| entry.anchor == anchor));
}

fn comment_package(done: bool) -> Package {
    let xml = para(
        "60000001",
        &format!(
            r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
            run("Annotated")
        ),
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann" w:date="2026-03-01T00:00:00Z"{}>{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        if done { r#" w:done="1""# } else { "" },
        para("60000002", &run("Resolved remark"))
    );
    Package::new(&xml).part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
}

fn comment_metadata(content: &DocxStructuredContent) -> docx_edit::structured::CommentMetadata {
    content
        .stories
        .iter()
        .find_map(|story| story.comment.clone())
        .unwrap()
}

#[test]
fn comment_zero_is_anchored_like_any_other() {
    let xml = para(
        "60000011",
        &format!(
            r#"<w:commentRangeStart w:id="0"/>{}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>"#,
            run("Annotated")
        ),
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="0" w:author="Ann">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("60000012", &run("Remark"))
    );
    let doc = open(
        &Package::new(&xml)
            .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
            .bytes(),
    );
    let span = |doc: &EditingDoc| {
        let anchors = doc.resolve_comment("0").unwrap();
        (anchors[0].story.clone(), anchors[0].start, anchors[0].end)
    };
    assert_eq!(span(&doc), ("body".to_owned(), 0, 9));
    doc.set_comment_ranges("0", &[StoryRange::new("body", 2, 5)])
        .unwrap();
    assert_eq!(span(&doc), ("body".to_owned(), 2, 5));
}

#[test]
fn current_comment_values_win_over_the_source() {
    let bytes = comment_package(true).bytes();
    let options = with_stories(RevisionView::Accepted, &[StorySelection::Comments]);
    assert!(comment_metadata(&export(&bytes, &options)).resolved);
    let doc = open(&bytes);
    let read =
        |doc: &EditingDoc| comment_metadata(&doc.export_structured(&options).unwrap().content);
    let seeded = read(&doc);
    assert!(seeded.resolved, "an unwritten store field reads the source");
    assert_eq!(seeded.author.as_deref(), Some("Ann"));
    {
        let mut txn = doc.yrs_doc().transact_mut();
        let comments = txn.get_map("comments").unwrap();
        let comment: MapRef = comments.get(&txn, "1").unwrap().cast().unwrap();
        comment.insert(&mut txn, "done", false);
        comment.insert(&mut txn, "author", "");
        comment.insert(&mut txn, "date", "2027-01-01T00:00:00Z");
    }
    let current = read(&doc);
    assert!(
        !current.resolved,
        "a reopened comment is no longer resolved"
    );
    assert_eq!(current.author, None, "a cleared author stays cleared");
    assert_eq!(current.date.as_deref(), Some("2027-01-01T00:00:00Z"));
    let unresolved = open(&comment_package(false).bytes());
    {
        let mut txn = unresolved.yrs_doc().transact_mut();
        let comments = txn.get_map("comments").unwrap();
        let comment: MapRef = comments.get(&txn, "1").unwrap().cast().unwrap();
        comment.insert(&mut txn, "done", true);
    }
    assert!(read(&unresolved).resolved);
}

#[test]
fn shared_paragraph_ids_never_look_like_edit_targets() {
    let xml = [
        para("70000001", &run("First twin")),
        para("70000001", &run("Second twin")),
        para("70000002", &run("Unique")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let content = export(&bytes, &options(RevisionView::Accepted));
    let ids: Vec<String> = body(&content)
        .iter()
        .map(|block| match &block.anchor {
            Anchor::Paragraph { para_id, .. } => para_id.clone(),
            other => panic!("{other:?}"),
        })
        .collect();
    assert_eq!(ids[0], "70000001");
    assert_ne!(
        ids[1], "70000001",
        "a repeated Word paragraph id opens with a session key of its own"
    );
    assert_eq!(count(&content, DiagnosticCode::AmbiguousIdentity), 0);
    let doc = open(&bytes);
    fixture::share_key(&doc, "body", &ids[1], "70000001");
    let content = doc
        .export_structured(&options(RevisionView::Accepted))
        .unwrap()
        .content;
    let unlocated = Anchor::Unlocated {
        story: "body".to_owned(),
        reason: UnlocatedReason::DuplicateParagraphId,
    };
    assert_eq!(
        serde_json::to_value(&unlocated).unwrap(),
        serde_json::json!({"kind": "unlocated", "story": "body", "reason": "duplicate-paragraph-id"})
    );
    for block in &body(&content)[..2] {
        assert_eq!(block.anchor, unlocated);
        assert!(
            inlines(block)
                .iter()
                .all(|inline| inline.anchor == unlocated)
        );
    }
    assert!(
        matches!(&body(&content)[2].anchor, Anchor::Paragraph { para_id, .. } if para_id == "70000002")
    );
    assert_eq!(count(&content, DiagnosticCode::AmbiguousIdentity), 2);
    let markdown = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    let cited: Vec<&Anchor> = markdown.anchors.iter().map(|entry| &entry.anchor).collect();
    assert_eq!(cited[..2], [&unlocated, &unlocated]);
    assert!(
        cited.iter().all(
            |anchor| !matches!(anchor, Anchor::Paragraph { para_id, .. } if para_id.is_empty())
        )
    );
}

#[test]
fn content_without_a_location_says_why() {
    let body_xml = [
        para(
            "71000001",
            &format!(
                r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
                run("Annotated")
            ),
        ),
        para("71000002", &run(&"x".repeat(2_000_000))),
    ]
    .concat();
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("71000003", &run("Check"))
    );
    let bytes = Package::new(&body_xml)
        .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
        .bytes();
    let content = export(
        &bytes,
        &ExportOptions {
            max_bytes: Some(65_536),
            ..with_stories(RevisionView::Accepted, &[StorySelection::Comments])
        },
    );
    assert_eq!(
        comment_metadata(&content).anchors,
        [Anchor::Unlocated {
            story: "body".to_owned(),
            reason: UnlocatedReason::StoryTooLarge,
        }]
    );

    let control = format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        para("71000011", &run("Inside"))
    );
    let xml = [
        para("71000010", &run("Before")),
        control,
        para("71000012", &run("After")),
    ]
    .concat();
    let doc = open(&Package::new(&xml).bytes());
    let before = doc.paragraph_mark_position("71000010").unwrap();
    doc.apply_raw_ops(
        "body",
        vec![RawOp::SetEmbedAttr {
            index: before.index + 1,
            key: "story".to_owned(),
            value: yrs::Any::from("gone"),
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    let content = doc
        .export_structured(&options(RevisionView::Accepted))
        .unwrap()
        .content;
    let BlockKind::ContentControl { blocks, .. } = &body(&content)[1].content else {
        panic!("{:?}", body(&content)[1]);
    };
    assert_eq!(
        blocks[0].anchor,
        Anchor::Unlocated {
            story: "gone".to_owned(),
            reason: UnlocatedReason::MissingStory,
        }
    );

    let xml = [
        para("71000020", &run("Before")),
        r#"<bofx:block bofx:value="opaque"/>"#.to_owned(),
        para("71000021", &run("After")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let (envelope, parts) = docx_parse::parse_docx_s9_wire_parts_with_limits(
        &bytes,
        docx_parse::S9ParseOptions::default(),
        &docx_parse::ParseLimits::default(),
    )
    .unwrap();
    let parts: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(name, data)| {
            let data = if name == "word/document.xml" {
                String::from_utf8(data)
                    .unwrap()
                    .replace(r#"bofx:value="opaque""#, r#"bofx:value="edited""#)
                    .into_bytes()
            } else {
                data
            };
            (name, data)
        })
        .collect();
    let content =
        export_package_structured(envelope, &parts, &options(RevisionView::Accepted)).unwrap();
    let raw = body(&content)
        .iter()
        .find(|block| matches!(&block.content, BlockKind::Unsupported { element } if element == "bofx:block"))
        .unwrap();
    assert_eq!(
        raw.anchor,
        Anchor::Unlocated {
            story: "body".to_owned(),
            reason: UnlocatedReason::ProvenanceUnavailable,
        }
    );
}

fn field_comment_package(runs: &str) -> Package {
    let xml = para(
        "61000001",
        &format!(
            r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
            run("Annotated")
        ),
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann"><w:p w14:paraId="61000002">
            <w:fldSimple w:instr=" REF Summary ">{runs}</w:fldSimple>
        </w:p></w:comment></w:comments>"#,
        fixture::namespaces()
    );
    Package::new(&xml).part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
}

#[test]
fn multi_run_fields_inside_comments_export() {
    let (sender, receiver) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let runs = r#"<w:r><w:rPr><w:b/></w:rPr><w:t>First</w:t></w:r>
            <w:r><w:t>Second</w:t></w:r>"#;
        let bytes = field_comment_package(runs).bytes();
        let options = with_stories(RevisionView::Accepted, &[StorySelection::Comments]);
        sender
            .send([
                export(&bytes, &options),
                open(&bytes).export_structured(&options).unwrap().content,
            ])
            .unwrap();
    });
    let exports = receiver
        .recv_timeout(std::time::Duration::from_secs(60))
        .expect("both exports finish");
    for content in exports {
        let story = content
            .stories
            .iter()
            .find(|story| story.kind == StoryKind::Comment)
            .unwrap();
        let results = field_results(&story.blocks[0]);
        let [(_, CachedResult::Inline { inlines })] = results.as_slice() else {
            panic!("an inline cached result: {results:?}");
        };
        let result: Vec<(String, Option<Vec<FormattingMark>>)> = inlines
            .iter()
            .map(|inline| (label(inline), inline.marks.clone()))
            .collect();
        assert_eq!(
            result,
            [
                ("First".to_owned(), Some(vec![FormattingMark::Bold])),
                ("Second".to_owned(), Some(vec![])),
            ]
        );
    }
}

#[test]
fn markdown_keeps_comment_field_text_with_tracked_formatting() {
    let runs = r#"<w:r><w:rPr><w:vanish/>
        <w:rPrChange w:id="71" w:author="Ann"><w:rPr/></w:rPrChange>
    </w:rPr><w:t>Result</w:t></w:r>"#;
    let bytes = field_comment_package(runs).bytes();
    for mut options in visibility_options() {
        options.stories = Some(vec![StorySelection::Comments]);
        let exported = export_docx_markdown(&bytes, &options).unwrap();
        assert_eq!(
            exported.markdown.contains("Result"),
            options.revision_view != RevisionView::Accepted,
            "{options:?}"
        );
    }
}

#[test]
fn comment_bodies_keep_their_omissions() {
    let marker = r#"<bofx:mark bofx:value="kept"/>"#;
    let xml = para(
        "80000001",
        &format!(
            r#"<w:commentRangeStart w:id="4"/>{}<w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="4"/></w:r>"#,
            run("Noted")
        ),
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="4" w:author="Ann"><bofx:block bofx:value="opaque"/>{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("80000002", &format!("{}{marker}", run("See ")))
    );
    let bytes = Package::new(&xml)
        .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
        .bytes();
    let options = with_stories(RevisionView::Accepted, &[StorySelection::Comments]);
    for content in [
        export(&bytes, &options),
        open(&bytes).export_structured(&options).unwrap().content,
    ] {
        let story = content
            .stories
            .iter()
            .find(|story| story.kind == StoryKind::Comment)
            .unwrap();
        assert!(matches!(
            &story.blocks[0],
            Block { content: BlockKind::Unsupported { element }, anchor: Anchor::SourcePart { part, path, .. }, .. }
                if element == "bofx:block" && part == "word/comments.xml" && path == &[0, 0]
        ));
        assert_eq!(labels(&story.blocks[1]), ["See ", "<bofx:mark>"]);
        assert_eq!(count(&content, DiagnosticCode::UnsupportedContent), 2);
    }
}

#[test]
fn images_resolve_against_the_part_that_owns_them() {
    let header = format!(
        r#"<w:hdr {}>{}</w:hdr>"#,
        fixture::namespaces(),
        para("90000001", &image("rIdLogo", "Header logo"))
    );
    let xml = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>"#,
        para("90000002", &image("rIdMissing", "Lost"))
    );
    let bytes = Package::new(&xml)
        .part("header1.xml", "rIdHeader", "header", "header", &header)
        .part_rel("header1.xml", "rIdLogo", "image", "media/image1.png")
        .bytes();
    let content = export(
        &bytes,
        &with_stories(
            RevisionView::Accepted,
            &[StorySelection::Body, StorySelection::Headers],
        ),
    );
    let image_part = |block: &Block| {
        inlines(block)
            .iter()
            .find_map(|inline| match &inline.content {
                InlineKind::Image { part, .. } => Some(part.clone()),
                _ => None,
            })
    };
    let header = content
        .stories
        .iter()
        .find(|story| story.kind == StoryKind::Header)
        .unwrap();
    assert_eq!(
        image_part(&header.blocks[0]),
        Some(Some("word/media/image1.png".to_owned()))
    );
    assert_eq!(image_part(&body(&content)[0]), Some(None));
    assert!(content.diagnostics.iter().any(|diagnostic| {
        diagnostic.code == DiagnosticCode::UnresolvedReference
            && diagnostic.message.contains("rIdMissing")
    }));
}

#[test]
fn story_parts_resolve_wherever_the_package_keeps_them() {
    let header = |id: &str| {
        format!(
            r#"<w:hdr {}><bofx:block bofx:value="opaque"/>{}</w:hdr>"#,
            fixture::namespaces(),
            para(id, &image("rIdLogo", "Header logo"))
        )
    };
    let rels = |target: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{target}"/></Relationships>"#
        )
    };
    let xml = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rIdOutside"/><w:headerReference w:type="even" r:id="rIdCased"/></w:sectPr>"#,
        para("91000001", &run("Body"))
    );
    let mut parts = Package::new(&xml)
        .rel("rIdOutside", "header", "../custom/header1.xml")
        .rel("rIdCased", "header", "Header2.xml")
        .parts();
    for (name, xml) in [
        ("custom/header1.xml", header("91000002")),
        (
            "custom/_rels/header1.xml.rels",
            rels("../word/media/image1.png"),
        ),
        ("word/header2.xml", header("91000003")),
        ("word/_rels/header2.xml.rels", rels("media/image1.png")),
    ] {
        parts.push((name.to_owned(), xml.into_bytes()));
    }
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let options = with_stories(RevisionView::Accepted, &[StorySelection::Headers]);
    for content in [
        export(&bytes, &options),
        open(&bytes).export_structured(&options).unwrap().content,
    ] {
        let located: Vec<(&str, Option<&str>, Option<&str>)> = content
            .stories
            .iter()
            .map(|story| {
                let source = match &story.blocks[0].anchor {
                    Anchor::SourcePart { part, .. } => Some(part.as_str()),
                    _ => None,
                };
                let image =
                    inlines(&story.blocks[1])
                        .iter()
                        .find_map(|inline| match &inline.content {
                            InlineKind::Image { part, .. } => part.as_deref(),
                            _ => None,
                        });
                (story.story.as_str(), source, image)
            })
            .collect();
        assert_eq!(
            located,
            [
                (
                    "hf:rIdOutside",
                    Some("custom/header1.xml"),
                    Some("word/media/image1.png")
                ),
                (
                    "hf:rIdCased",
                    Some("word/Header2.xml"),
                    Some("word/media/image1.png")
                ),
            ]
        );
    }
}

fn page_break() -> &'static str {
    r#"<w:r><w:br w:type="page"/></w:r>"#
}

#[test]
fn page_and_column_breaks_stay_where_the_source_has_them() {
    let cell = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        para(
            "0A000004",
            &format!("{}{}{}", run("Cell"), page_break(), run("text"))
        )
    );
    let xml = [
        para(
            "0A000001",
            &format!("{}{}{}", run("Before"), page_break(), run("After")),
        ),
        para("0A000002", &format!("{}{}", page_break(), run("Leading"))),
        para(
            "0A000003",
            &format!(
                "{}{}",
                run("Column"),
                r#"<w:r><w:br w:type="column"/></w:r>"#
            ),
        ),
        cell,
        para(
            "0A000005",
            &format!(
                r#"{}<w:ins w:id="51" w:author="Ann"><w:r><w:br w:type="page"/></w:r></w:ins>{}"#,
                run("Tracked"),
                run("break")
            ),
        ),
        para("0A000006", &run("End")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let doc = open(&bytes);
    for content in [
        export(&bytes, &options(RevisionView::Markup)),
        doc.export_structured(&options(RevisionView::Markup))
            .unwrap()
            .content,
    ] {
        assert_eq!(
            labels(paragraph(&content, "0A000001")),
            ["Before", "<Page>", "After"]
        );
        assert_eq!(
            labels(paragraph(&content, "0A000002")),
            ["<Page>", "Leading"]
        );
        assert_eq!(
            labels(paragraph(&content, "0A000003")),
            ["Column", "<Column>"]
        );
        assert!(
            body(&content)
                .iter()
                .all(|block| !matches!(block.content, BlockKind::Break { .. })),
            "relocated breaks are not exported again between blocks"
        );
        let table = tables(&content)[0];
        assert_eq!(
            labels(&table.rows[0].cells[0].blocks[0]),
            ["Cell", "<Page>", "text"]
        );
        let tracked = inlines(paragraph(&content, "0A000005"));
        assert_eq!(
            tracked[1]
                .revisions
                .iter()
                .map(|revision| revision.kind)
                .collect::<Vec<_>>(),
            [RevisionKind::Insertion]
        );
    }
    assert_eq!(
        labels(paragraph(
            &export(&bytes, &options(RevisionView::Original)),
            "0A000005"
        )),
        ["Trackedbreak"]
    );
    let relocated = {
        let read = doc
            .read_paragraphs(&docx_edit::ReadParagraphsRequest {
                story: Some("body".to_owned()),
                para_ids: Some(vec!["0A000001".to_owned()]),
                view: docx_edit::EditTextView::Accepted,
            })
            .unwrap();
        assert_eq!(read.paragraphs[0].text, "BeforeAfter");
        doc.paragraph_mark_position("0A000001").unwrap().index + 1
    };
    doc.apply_raw_ops(
        "body",
        vec![RawOp::Delete {
            index: relocated,
            len: 1,
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    let edited = doc
        .export_structured(&options(RevisionView::Accepted))
        .unwrap()
        .content;
    assert_eq!(
        labels(paragraph(&edited, "0A000001")),
        ["BeforeAfter"],
        "a break deleted in the session is gone"
    );
}

#[test]
fn ordinary_breaks_stay_in_place_beside_nested_deleted_breaks() {
    docx_parse::xml::read_fields_in_changes(true);
    let gone = "<w:r><w:delText>gone</w:delText></w:r>";
    let column_break = r#"<w:r><w:br w:type="column"/></w:r>"#;
    let nested_page = format!(
        r#"<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob">{gone}{}</w:del></w:ins>"#,
        page_break()
    );
    let nested_column = format!(
        r#"<w:ins w:id="14" w:author="Alice"><w:del w:id="15" w:author="Bob">{gone}{column_break}</w:del></w:ins>"#
    );
    let control_nested = format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="16"/></w:sdtPr><w:sdtContent>{}{nested_page}{}</w:sdtContent></w:sdt>"#,
        run("In"),
        run("Sdt")
    );
    let xml = [
        para(
            "0A000011",
            &format!("{}{}{}{nested_page}", run("A"), page_break(), run("B")),
        ),
        para(
            "0A000012",
            &format!("{}{column_break}{}{nested_column}", run("A"), run("B")),
        ),
        para(
            "0A000013",
            &format!("{}{}{}{control_nested}", run("X"), page_break(), run("Y")),
        ),
        para("0A000014", &run("End")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let doc = open(&bytes);
    for content in [
        export(&bytes, &options(RevisionView::Markup)),
        doc.export_structured(&options(RevisionView::Markup))
            .unwrap()
            .content,
    ] {
        assert_eq!(
            labels(paragraph(&content, "0A000011")),
            ["A", "<Page>", "B", "gone", "<Page>"]
        );
        let page_inlines = inlines(paragraph(&content, "0A000011"));
        assert!(page_inlines[1].revisions.is_empty());
        assert_eq!(
            page_inlines[4]
                .revisions
                .iter()
                .map(|revision| (revision.kind, revision.author.as_deref()))
                .collect::<Vec<_>>(),
            [
                (RevisionKind::Insertion, Some("Alice")),
                (RevisionKind::Deletion, Some("Bob"))
            ]
        );
        assert_eq!(
            labels(paragraph(&content, "0A000012")),
            ["A", "<Column>", "B", "gone", "<Column>"]
        );
        assert_eq!(
            control_tree(inlines(paragraph(&content, "0A000013"))),
            ["X", "<Page>", "Y", "[In gone <Page> Sdt]"]
        );
        assert!(
            body(&content)
                .iter()
                .all(|block| !matches!(block.content, BlockKind::Break { .. })),
            "ordinary and nested deleted breaks do not spill after their paragraphs"
        );
    }
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        doc.export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        assert_eq!(
            labels(paragraph(&content, "0A000011")),
            ["A", "<Page>", "B"]
        );
        assert_eq!(
            labels(paragraph(&content, "0A000012")),
            ["A", "<Column>", "B"]
        );
        assert_eq!(
            control_tree(inlines(paragraph(&content, "0A000013"))),
            ["X", "<Page>", "Y", "[InSdt]"]
        );
        assert!(
            body(&content)
                .iter()
                .all(|block| !matches!(block.content, BlockKind::Break { .. })),
            "accepted view keeps ordinary breaks inline and drops deleted breaks"
        );
    }
    doc.accept_change(
        &EditCtx::local("Reviewer", "2026-01-01T00:00:00Z"),
        &ChangeTarget::Revision("13".to_owned()),
    )
    .unwrap();
    doc.accept_change(
        &EditCtx::local("Reviewer", "2026-01-01T00:00:00Z"),
        &ChangeTarget::Revision("15".to_owned()),
    )
    .unwrap();
    let after_accept = doc
        .export_structured(&options(RevisionView::Markup))
        .unwrap()
        .content;
    assert_eq!(
        labels(paragraph(&after_accept, "0A000011")),
        ["A", "<Page>", "B"]
    );
    assert_eq!(
        labels(paragraph(&after_accept, "0A000012")),
        ["A", "<Column>", "B"]
    );
    assert!(
        body(&after_accept)
            .iter()
            .all(|block| !matches!(block.content, BlockKind::Break { .. })),
        "accepting nested deleted breaks drops them cleanly while keeping ordinary breaks in place"
    );
}

#[test]
fn unreconstructable_history_becomes_anchored_placeholders() {
    let bold_change = r#"<w:r><w:rPr><w:b/><w:rPrChange w:id="61" w:author="Ann"><w:rPr/></w:rPrChange></w:rPr><w:t>Now bold</w:t></w:r>"#;
    let colour_change = r#"<w:r><w:rPr><w:color w:val="FF0000"/><w:rPrChange w:id="62" w:author="Ann"><w:rPr/></w:rPrChange></w:rPr><w:t>Now red</w:t></w:r>"#;
    let deleted_cell = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc><w:tc><w:tcPr><w:cellDel w:id="63" w:author="Ann"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
        para("0B000003", &run("Kept")),
        para("0B000004", &run("Cut"))
    );
    let inserted_row = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:ins w:id="64" w:author="Ann"/></w:trPr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        para("0B000005", &run("New row"))
    );
    let xml = [
        para("0B000001", bold_change),
        para("0B000002", colour_change),
        deleted_cell,
        para("0B000006", ""),
        inserted_row,
        para("0B000007", &run("End")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let placeholder = |content: &DocxStructuredContent, para_id: &str| {
        body(content).iter().any(|block| {
            matches!(&block.anchor, Anchor::Paragraph { para_id: id, .. } if id == para_id)
                && matches!(&block.content, BlockKind::Unsupported { element } if element == "w:p")
        })
    };
    let accepted = export(&bytes, &options(RevisionView::Accepted));
    assert!(matches!(
        inlines(paragraph(&accepted, "0B000001"))[0]
            .marks
            .as_deref(),
        Some([FormattingMark::Bold])
    ));
    let original = export(&bytes, &options(RevisionView::Original));
    assert!(placeholder(&original, "0B000001"));
    assert_eq!(labels(paragraph(&original, "0B000002")), ["Now red"]);
    let without_marks = export(
        &bytes,
        &ExportOptions {
            include_formatting: Some(false),
            ..options(RevisionView::Original)
        },
    );
    assert_eq!(labels(paragraph(&without_marks, "0B000001")), ["Now bold"]);
    let table_placeholders = |content: &DocxStructuredContent| {
        body(content)
            .iter()
            .filter(|block| matches!(&block.content, BlockKind::Unsupported { element } if element == "w:tbl"))
            .count()
    };
    assert_eq!(
        table_placeholders(&accepted),
        1,
        "a deleted cell cannot be removed"
    );
    assert_eq!(
        table_placeholders(&export(&bytes, &options(RevisionView::Markup))),
        2,
        "the markup view cannot attribute cell or row changes"
    );
    assert!(count(&original, DiagnosticCode::UnsupportedRevision) >= 2);
}

#[test]
fn html_tables_escape_text_and_mark_every_nested_block() {
    let nested = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}"#,
        para("0C000004", &run("Inner")),
        para("0C000005", "")
    );
    let link = r#"<w:hyperlink r:id="rIdScript"><w:r><w:t>click</w:t></w:r></w:hyperlink>"#;
    let holder = para("0C000003", &run("Holder"));
    let xml = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>{}</w:tc></w:tr><w:tr><w:tc>{}</w:tc><w:tc>{holder}{nested}</w:tc></w:tr></w:tbl>{}"#,
        para(
            "0C000001",
            &format!(
                "{}<w:r><w:rPr><w:b/></w:rPr><w:t>Strong</w:t></w:r>",
                run("&lt;script&gt;alert(1)&lt;/script&gt; &amp; **not bold** ")
            )
        ),
        para("0C000002", link),
        para("0C000006", &run("After"))
    );
    let bytes = Package::new(&xml)
        .rel(
            "rIdScript",
            "hyperlink\" TargetMode=\"External",
            "javascript:alert(1)",
        )
        .bytes();
    let markdown = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    let text = &markdown.markdown;
    assert!(
        text.contains(
            "&lt;script&gt;alert(1)&lt;/script&gt; &amp; **not bold** <strong>Strong</strong>"
        ),
        "{text}"
    );
    assert!(
        !text.contains("<script>") && !text.contains("\\*"),
        "{text}"
    );
    assert!(!text.contains("javascript:"), "{text}");
    assert_eq!(text.matches("<table>").count(), 2, "{text}");
    assert_eq!(
        text.matches("<!-- docx-export:").count(),
        markdown.anchors.len()
    );
    let content = export(&bytes, &options(RevisionView::Accepted));
    let mut nested_blocks = 0;
    fn visit(block: &Block, count: &mut usize) {
        *count += 1;
        match &block.content {
            BlockKind::Table { table } => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    for block in &cell.blocks {
                        visit(block, count);
                    }
                }
            }
            BlockKind::ContentControl { blocks, .. } => {
                for block in blocks {
                    visit(block, count);
                }
            }
            _ => {}
        }
    }
    for block in body(&content) {
        visit(block, &mut nested_blocks);
    }
    assert_eq!(
        markdown.anchors.len(),
        nested_blocks,
        "every block has a marker"
    );
    let mut scripted = content.clone();
    let BlockKind::Table { table } = &mut scripted.stories[0].blocks[0].content else {
        panic!("a table first");
    };
    let BlockKind::Paragraph { paragraph } = &mut table.rows[1].cells[0].blocks[0].content else {
        panic!("a paragraph in the cell");
    };
    paragraph.inlines[0].link = Some(docx_edit::structured::Link {
        href: "java\tscript:alert(1)".to_owned(),
        title: Some("\"><img onerror=x>".to_owned()),
    });
    let copy = table.rows[1].cells[0].blocks[0].clone();
    scripted.stories[0].blocks.push(copy);
    let rendered = render_docx_markdown(&scripted, &MarkdownOptions::default()).unwrap();
    assert!(
        !rendered.markdown.contains("script:"),
        "{}",
        rendered.markdown
    );
    assert!(rendered.diagnostics.iter().any(|diagnostic| {
        diagnostic.code == DiagnosticCode::MarkdownLossy
            && diagnostic.message.contains("are not linked")
    }));
    paragraph_link_is_attribute_escaped();
}

fn paragraph_link_is_attribute_escaped() {
    let xml = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>{}</w:tc></w:tr></w:tbl>{}"#,
        para(
            "0C000007",
            r#"<w:hyperlink r:id="rIdQuote" w:tooltip="say &quot;hi&quot; &lt;b&gt;"><w:r><w:t>quoted</w:t></w:r></w:hyperlink>"#
        ),
        para("0C000008", "")
    );
    let bytes = Package::new(&xml)
        .rel(
            "rIdQuote",
            "hyperlink\" TargetMode=\"External",
            "https://example.com/?a=1&amp;b=%22x%22",
        )
        .bytes();
    let markdown = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    assert!(
        markdown
            .markdown
            .contains(r#"<a href="https://example.com/?a=1&amp;b=%22x%22" title="say &quot;hi&quot; &lt;b&gt;">quoted</a>"#),
        "{}",
        markdown.markdown
    );
}

#[test]
fn tooltips_and_encoded_script_targets_stay_inert() {
    let xml = [
        para(
            "0C100001",
            r#"<w:hyperlink r:id="rIdSafe" w:tooltip="tip&#10;&#10;&lt;img src=x onerror=alert(1)&gt;&#10;&#10;"><w:r><w:t>tip</w:t></w:r></w:hyperlink>"#,
        ),
        para(
            "0C100002",
            r#"<w:hyperlink r:id="rIdScript"><w:r><w:t>click</w:t></w:r></w:hyperlink>"#,
        ),
    ]
    .concat();
    let bytes = Package::new(&xml)
        .rel(
            "rIdSafe",
            "hyperlink\" TargetMode=\"External",
            "https://example.com",
        )
        .rel(
            "rIdScript",
            "hyperlink\" TargetMode=\"External",
            "javascript&amp;#58;alert(1)",
        )
        .bytes();
    let markdown = export_docx_markdown(&bytes, &options(RevisionView::Accepted))
        .unwrap()
        .markdown;
    assert!(
        markdown.contains(r#"[tip](https://example.com "tip  \<img src=x onerror=alert(1)\>  ")"#),
        "{markdown}"
    );
    assert!(markdown.contains("\nclick\n"), "{markdown}");
    assert!(!markdown.contains("javascript"), "{markdown}");
}

#[test]
fn shared_header_parts_are_exported_once() {
    let header = format!(
        r#"<w:hdr {}>{}</w:hdr>"#,
        fixture::namespaces(),
        para("0D000001", &run("Shared header"))
    );
    let xml = format!(
        r#"<w:p w14:paraId="0D000002"><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdA"/></w:sectPr></w:pPr>{}</w:p>{}<w:sectPr><w:headerReference w:type="default" r:id="rIdB"/></w:sectPr>"#,
        run("One"),
        para("0D000003", &run("Two"))
    );
    let bytes = Package::new(&xml)
        .part("header1.xml", "rIdA", "header", "header", &header)
        .rel("rIdB", "header", "header1.xml")
        .bytes();
    let content = export(
        &bytes,
        &with_stories(RevisionView::Accepted, &[StorySelection::Headers]),
    );
    let headers: Vec<(String, Vec<u32>)> = content
        .stories
        .iter()
        .filter(|story| story.kind == StoryKind::Header)
        .map(|story| {
            (
                story.story.clone(),
                story.uses.iter().map(|used| used.section_index).collect(),
            )
        })
        .collect();
    assert_eq!(headers, [("hf:rIdA".to_owned(), vec![0, 1])]);
    let doc = open(&bytes);
    let story = |doc: &EditingDoc| {
        doc.export_structured(&with_stories(
            RevisionView::Accepted,
            &[StorySelection::Headers],
        ))
        .unwrap()
        .content
    };
    assert_eq!(story(&doc).stories.len(), 1);
    doc.toggle_format(
        &EditCtx::local("", ""),
        docx_edit::StoryRange::new("hf:rIdB", 0, 6),
        docx_edit::SimpleFormat::Bold,
    )
    .unwrap();
    let diverged = story(&doc);
    assert_eq!(
        diverged
            .stories
            .iter()
            .map(|story| story.story.as_str())
            .collect::<Vec<_>>(),
        ["hf:rIdA", "hf:rIdB"],
        "a formatting edit to one alias keeps both"
    );
    assert!(diverged.diagnostics.iter().any(|diagnostic| {
        diagnostic.code == DiagnosticCode::AmbiguousIdentity
            && diagnostic.severity == docx_edit::structured::Severity::Warning
    }));
    let named = open(&bytes);
    for alias in ["hf:rIdA", "hf:rIdB"] {
        named
            .insert_text(
                &EditCtx::local("", ""),
                docx_edit::Position::new(alias, 0),
                alias,
                docx_edit::FormatPolicy::Inherit,
            )
            .unwrap();
    }
    assert_eq!(
        story(&named)
            .stories
            .iter()
            .map(|story| story.story.as_str())
            .collect::<Vec<_>>(),
        ["hf:rIdA", "hf:rIdB"],
        "aliases whose text names their own story still differ"
    );
}

#[test]
fn huge_paragraphs_stop_without_losing_the_prefix() {
    let huge = "x".repeat(2_000_000);
    let xml = [
        para("0E000001", &run("Small")),
        para("0E000002", &run(&huge)),
        para("0E000003", &run("After")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    let within = |max_bytes: u32| {
        export(
            &bytes,
            &ExportOptions {
                max_bytes: Some(max_bytes),
                ..options(RevisionView::Accepted)
            },
        )
    };
    let content = within(1_048_576);
    assert!(content.truncated);
    assert_eq!(body(&content).len(), 1);
    assert_eq!(labels(&body(&content)[0]), ["Small"]);
    assert!(serde_json::to_vec(&content).unwrap().len() <= 1_048_576);
    let refused = within(4_096);
    assert!(refused.truncated);
    assert_eq!(
        body(&refused)
            .iter()
            .map(|block| labels(block).concat())
            .collect::<Vec<_>>(),
        ["Small"],
        "the leading block that fits is kept"
    );
    assert!(
        refused
            .diagnostics
            .last()
            .is_some_and(|diagnostic| diagnostic.message.contains("too large to project")),
        "the paragraph past the projection budget is never read"
    );
    let mut kept = 0;
    for max_bytes in [4_096, 65_536, 262_144, 524_288, 1_048_576, 4_194_304] {
        let content = within(max_bytes);
        let blocks: Vec<String> = body(&content)
            .iter()
            .map(|block| labels(block).concat())
            .collect();
        assert!(blocks.len() >= kept, "{max_bytes} bytes kept fewer blocks");
        assert!(blocks.first().is_none_or(|first| first == "Small"));
        kept = blocks.len();
    }
    assert_eq!(kept, 3);
}

#[test]
fn a_long_manual_keeps_its_title_within_a_small_budget() {
    let manual: String = (0..1_200)
        .map(|index| {
            para(
                &format!("{:08X}", 0x0E70_0000 + index),
                &run(&"m".repeat(1_000)),
            )
        })
        .collect();
    let xml = format!(
        r#"{}{manual}"#,
        para(
            "0E6F0001",
            &format!(
                r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
                run("Manual")
            ),
        )
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("0E6F0002", &run("Check"))
    );
    let bytes = Package::new(&xml)
        .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
        .bytes();
    let options = ExportOptions {
        max_bytes: Some(4_096),
        ..options(RevisionView::Accepted)
    };
    for content in [
        export(&bytes, &options),
        open(&bytes).export_structured(&options).unwrap().content,
    ] {
        assert!(content.truncated);
        assert_eq!(labels(&body(&content)[0])[0], "Manual");
        assert!(serde_json::to_vec(&content).unwrap().len() <= 4_096);
    }
}

#[test]
fn a_leading_table_is_kept_before_a_paragraph_past_the_projection_budget() {
    let xml = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}"#,
        para("0E800001", &run("Manual")),
        para("0E800002", &run(&"d".repeat(2_000_000)))
    );
    let bytes = Package::new(&xml).bytes();
    let options = ExportOptions {
        max_bytes: Some(4_096),
        ..options(RevisionView::Accepted)
    };
    for content in [
        export(&bytes, &options),
        open(&bytes).export_structured(&options).unwrap().content,
    ] {
        assert!(content.truncated);
        assert_eq!(body(&content).len(), 1);
        let table = tables(&content)[0];
        assert_eq!(labels(&table.rows[0].cells[0].blocks[0]), ["Manual"]);
        assert!(
            content
                .diagnostics
                .last()
                .is_some_and(|diagnostic| diagnostic.message.contains("too large to project"))
        );
    }
}

#[test]
fn simple_field_results_with_tabs_and_breaks_open_and_export() {
    let xml = [
        r#"<w:p w14:paraId="0E900001"><w:fldSimple w:instr=" REF Summary "><w:r><w:t>First</w:t><w:tab/><w:br w:type="page"/><w:t>Second</w:t></w:r></w:fldSimple></w:p>"#.to_owned(),
        r#"<w:p w14:paraId="0E900002"><w:r><w:t>Lead</w:t></w:r><w:fldSimple w:instr=" REF Summary "><w:r><w:t>A</w:t><w:tab/><w:br w:type="page"/><w:t>B</w:t></w:r></w:fldSimple><w:r><w:br w:type="page"/><w:t>Tail</w:t></w:r></w:p>"#.to_owned(),
        para("0E900003", &run("After")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        open(&bytes)
            .export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        assert_eq!(field_results(paragraph(&content, "0E900001")).len(), 1);
        let second = paragraph(&content, "0E900002");
        assert_eq!(field_results(second).len(), 1);
        let texts = labels(second);
        assert_eq!(texts.first().map(String::as_str), Some("Lead"));
        assert_eq!(texts.last().map(String::as_str), Some("Tail"));
        assert_eq!(labels(paragraph(&content, "0E900003")), ["After"]);
    }
}

#[test]
fn an_oversized_field_payload_stops_after_the_prefix() {
    let huge = "z".repeat(2_000_000);
    let xml = [
        para("0E200001", &run("Small")),
        para(
            "0E200002",
            &complex_field(" REF _Ref1 \\h ", &format!("{}{}", run(&huge), run("tail"))),
        ),
        para("0E200003", &run("After")),
    ]
    .concat();
    let content = export(
        &Package::new(&xml).bytes(),
        &ExportOptions {
            max_bytes: Some(65_536),
            ..options(RevisionView::Accepted)
        },
    );
    assert!(content.truncated);
    assert_eq!(
        body(&content)
            .iter()
            .map(|block| labels(block).concat())
            .collect::<Vec<_>>(),
        ["Small"]
    );
    assert!(
        content
            .diagnostics
            .last()
            .is_some_and(|diagnostic| diagnostic.message.contains("too large to project"))
    );
}

#[test]
fn an_oversized_comment_body_is_refused_before_it_is_read() {
    let huge = "c".repeat(2_000_000);
    let xml = para(
        "0E400001",
        &format!(
            r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
            run("Annotated")
        ),
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("0E400002", &run(&huge))
    );
    let bytes = Package::new(&xml)
        .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
        .bytes();
    let options = ExportOptions {
        max_bytes: Some(65_536),
        ..with_stories(
            RevisionView::Accepted,
            &[StorySelection::Body, StorySelection::Comments],
        )
    };
    for content in [
        export(&bytes, &options),
        open(&bytes).export_structured(&options).unwrap().content,
    ] {
        assert!(content.truncated);
        assert_eq!(labels(&body(&content)[0])[0], "Annotated");
        assert!(
            content
                .stories
                .iter()
                .filter(|story| story.kind == StoryKind::Comment)
                .all(|story| story.blocks.is_empty())
        );
        assert!(
            content
                .diagnostics
                .last()
                .is_some_and(|diagnostic| diagnostic.message.contains("too large to project"))
        );
    }
}

#[test]
fn field_result_wrappers_do_not_count_as_blocks() {
    let xml = para(
        "0E500001",
        &complex_field(
            " REF _Ref1 \\h ",
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r><w:r><w:t xml:space="preserve"> plain</w:t></w:r>"#,
        ),
    );
    let bytes = Package::new(&xml).bytes();
    let options = ExportOptions {
        max_blocks: Some(1),
        ..options(RevisionView::Accepted)
    };
    for content in [
        export(&bytes, &options),
        open(&bytes).export_structured(&options).unwrap().content,
    ] {
        assert!(!content.truncated);
        assert_eq!(body(&content).len(), 1);
        assert!(matches!(
            field_results(&body(&content)[0]).as_slice(),
            [(_, CachedResult::Inline { inlines })] if inlines.len() == 2
        ));
    }
}

fn box_shape(id: u32, blocks: &str) -> String {
    format!(
        r#"<wps:wsp><wps:cNvPr id="{id}" name="Box"/><wps:cNvSpPr txBox="1"/>
        <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
        <a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>{blocks}</w:txbxContent>
        </wps:txbx><wps:bodyPr/></wps:wsp>"#
    )
}

fn drawing(id: u32, kind: &str, shape: &str) -> String {
    format!(
        r#"<w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>
        <wp:docPr id="{id}" name="Box"/><a:graphic>
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessing{kind}">
        {shape}</a:graphicData></a:graphic></wp:inline></w:drawing>"#
    )
}

fn box_run(id: u32, blocks: &str) -> String {
    let shape = drawing(id, "Shape", &box_shape(id, blocks));
    format!("<w:r>{shape}</w:r>")
}

fn box_text(id: u32, text: &str) -> String {
    box_run(id, &format!("<w:p>{}</w:p>", run(text)))
}

fn vml_box(blocks: &str) -> String {
    format!(
        r#"<w:pict xmlns:v="urn:schemas-microsoft-com:vml">
        <v:shape style="width:72pt;height:72pt"><v:textbox><w:txbxContent>{blocks}</w:txbxContent>
        </v:textbox></v:shape></w:pict>"#
    )
}

fn box_markdown(xml: &str) -> MarkdownContent {
    export_docx_markdown(&Package::new(xml).bytes(), &options(RevisionView::Accepted)).unwrap()
}

fn assert_box_marker(result: &MarkdownContent, element: &str) {
    let marker = format!("<!-- docx-unsupported: {element} -->");
    let message = format!("{element} is not represented");
    assert!(result.markdown.contains(&marker));
    assert!(result.diagnostics.iter().any(|note| {
        note.code == DiagnosticCode::UnsupportedContent && note.message.contains(&message)
    }));
}

#[test]
fn only_direct_markdown_quotes_a_box_once_instead_of_its_fallback() {
    let blocks = format!("<w:p>{}</w:p><w:p>{}</w:p>", run("First"), run("Second"));
    let choice = drawing(1, "Shape", &box_shape(1, &blocks));
    let fallback = vml_box(&blocks);
    let xml = format!(
        r#"<w:p>{}<w:r><mc:AlternateContent
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <mc:Choice Requires="wps">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback>
        </mc:AlternateContent></w:r>{}</w:p>"#,
        run("Before"),
        run("After")
    );
    let bytes = Package::new(&xml).bytes();
    let options = options(RevisionView::Accepted);
    let direct = export_docx_markdown(&bytes, &options).unwrap();
    assert!(
        direct
            .markdown
            .ends_with("BeforeAfter\n\n> First\n>\n> Second\n")
    );
    assert_eq!(direct.markdown.matches("First").count(), 1);
    assert_eq!(direct.anchors.len(), 1);
    assert!(!direct.markdown.contains("docx-unsupported"));
    assert!(
        !direct
            .diagnostics
            .iter()
            .any(|note| note.code == DiagnosticCode::UnsupportedContent)
    );

    let content = export(&bytes, &options);
    assert_eq!(
        labels(&body(&content)[0]),
        ["Before", "<wps:txbx>", "After"]
    );
    assert_eq!(count(&content, DiagnosticCode::UnsupportedContent), 1);
    assert!(!serde_json::to_string(&content).unwrap().contains("First"));
    let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    assert!(
        rendered
            .markdown
            .contains("<!-- docx-unsupported: wps:txbx -->Box")
    );
    assert!(!rendered.markdown.contains("First"));
}

#[test]
fn markdown_joins_bold_text_across_a_quoted_box() {
    let bold = |text| format!("<w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r>");
    let runs = format!("{}{}{}", bold("A"), box_text(2, "Inner"), bold("B"));
    let paragraph = format!("<w:p>{runs}</w:p>");
    let heading = format!(r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{runs}</w:p>"#);
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr><w:tc>{paragraph}</w:tc></w:tr></w:tbl>"#
    );
    let cell = "<strong>AB</strong></p><blockquote><p>Inner</p>";
    for (xml, expected, nested) in [
        (&paragraph, "\n**AB**\n\n> Inner", "> **AB**\n>\n> > Inner"),
        (&heading, "# **AB**\n\n> Inner", "> # **AB**\n>\n> > Inner"),
        (&table, cell, cell),
    ] {
        let result = box_markdown(xml);
        assert!(result.markdown.contains(expected), "{}", result.markdown);
        let result = box_markdown(&para("0E820009", &box_run(1, xml)));
        assert!(result.markdown.contains(nested), "{}", result.markdown);
    }

    let blocks = format!("<w:p>{}{}{}</w:p>", bold("C"), page_break(), bold("D"));
    let result = box_markdown(&para("0E82000A", &box_run(1, &blocks)));
    assert!(result.markdown.ends_with("> **CD**\n"));
}

#[test]
fn single_boxes_in_links_and_insertions_stay_opaque() {
    let shape = box_text(1, "Inside");
    for runs in [
        format!(r#"<w:hyperlink w:anchor="target">{shape}</w:hyperlink>"#),
        format!(r#"<w:ins w:id="1" w:author="Ann">{shape}</w:ins>"#),
    ] {
        let result = box_markdown(&para("0E82000B", &runs));
        assert_box_marker(&result, "w:drawing");
        assert!(!result.markdown.contains("Inside"));
    }
}

#[test]
fn quoted_equations_are_written_beside_text_and_alone() {
    let math = "<m:oMath><m:r><m:t>x_*&lt;y</m:t></m:r></m:oMath>";
    let mixed = format!(
        "<w:p>{}{math}<m:oMath/>{}</w:p>",
        run("Area is "),
        run(" today")
    );
    let alone = format!("<w:p>{math}</w:p>");
    let boxes = format!("<w:p>{}{}</w:p>", box_run(1, &mixed), box_run(2, &alone));
    let result = box_markdown(&boxes);
    assert!(
        result
            .markdown
            .ends_with("> Area is $x\\text{\\_}\\ast< y$ today\n\n> $x\\text{\\_}\\ast< y$\n")
    );
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr><w:tc>{boxes}</w:tc></w:tr></w:tbl>"#
    );
    let result = box_markdown(&table);
    assert!(result.markdown.contains(concat!(
        r"<blockquote><p>Area is $x\text{\_}\ast&lt; y$ today</p></blockquote>",
        r"<blockquote><p>$x\text{\_}\ast&lt; y$</p></blockquote>"
    )));
}

#[test]
fn vml_and_drawingml_boxes_follow_the_same_heading_in_order() {
    let vml = vml_box(&format!("<w:p>{}</w:p>", run("Legacy")));
    let shape = box_text(2, "Modern").replace(r#" txBox="1""#, "");
    let xml = format!(
        r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{}<w:r>{vml}</w:r>{shape}</w:p>"#,
        run("Title")
    );
    let result = box_markdown(&xml);
    assert!(
        result
            .markdown
            .ends_with("# Title\n\n> Legacy\n\n> Modern\n")
    );
    assert_eq!(result.anchors.len(), 1);
}

#[test]
fn vml_group_keeps_its_marker_and_quotes_the_first_box() {
    let member = |text| {
        format!(
            r#"<v:shape style="width:500;height:500"><v:textbox><w:txbxContent>
            <w:p>{}</w:p></w:txbxContent></v:textbox></v:shape>"#,
            run(text)
        )
    };
    let xml = format!(
        r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">
        <v:group style="width:72pt;height:72pt">{}{}</v:group></w:pict></w:r></w:p>"#,
        member("First"),
        member("Second")
    );
    let result = box_markdown(&xml);
    assert_box_marker(&result, "w:pict");
    assert!(result.markdown.ends_with("> First\n"));
    assert!(!result.markdown.contains("Second"));
}

const GROUP_PROPERTIES: &str = r#"<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>
    <a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>
    <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></wpg:grpSpPr>"#;

fn group_run(id: u32, members: &str) -> String {
    let group = format!(
        r#"<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
        {GROUP_PROPERTIES}{members}</wpg:wgp>"#
    );
    format!("<w:r>{}</w:r>", drawing(id, "Group", &group))
}

#[test]
fn nested_group_keeps_its_marker_and_quotes_its_members() {
    let members = format!(
        "{}<wpg:grpSp>{GROUP_PROPERTIES}{}</wpg:grpSp>",
        box_shape(2, &format!("<w:p>{}</w:p>", run("One"))),
        box_shape(3, &format!("<w:p>{}</w:p>", run("Two")))
    );
    let xml = format!("<w:p>{}</w:p>", group_run(1, &members));
    let result = box_markdown(&xml);
    assert_box_marker(&result, "wps:wsp");
    assert!(result.markdown.ends_with("> One\n\n> Two\n"));
    assert_eq!(result.anchors.len(), 1);
}

#[test]
fn boxes_stay_in_their_cell_and_header() {
    let xml = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>{}{}</w:p>
        </w:tc></w:tr></w:tbl>
        <w:sectPr><w:headerReference w:type="default" r:id="rIdA"/></w:sectPr>"#,
        run("Cell"),
        box_text(1, "&lt;inner&gt;")
    );
    let header = format!(
        "<w:hdr {}><w:p>{}{}</w:p></w:hdr>",
        fixture::namespaces(),
        run("Top"),
        box_text(2, "Header box")
    );
    let bytes = Package::new(&xml)
        .part("header1.xml", "rIdA", "header", "header", &header)
        .bytes();
    let options = with_stories(
        RevisionView::Accepted,
        &[StorySelection::Body, StorySelection::Headers],
    );
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(
        result
            .markdown
            .contains("<p>Cell</p><blockquote><p>&lt;inner&gt;</p></blockquote></td>")
    );
    let (_, header) = result.markdown.split_once(" header -->").unwrap();
    assert!(header.contains("Top\n\n> Header box"));
}

#[test]
fn comment_paragraphs_with_the_same_anchor_keep_their_own_boxes() {
    let xml = format!(
        r#"<w:p><w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/>
        <w:r><w:commentReference w:id="1"/></w:r></w:p>"#,
        run("Body")
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann">
        <w:p>{}{}</w:p><w:p>{}{}</w:p></w:comment></w:comments>"#,
        fixture::namespaces(),
        run("One"),
        box_text(1, "First"),
        run("Two"),
        box_text(2, "Second")
    );
    let bytes = Package::new(&xml)
        .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
        .bytes();
    let options = with_stories(RevisionView::Accepted, &[StorySelection::Comments]);
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(
        result
            .markdown
            .contains("One\n\n> First\n\n<!-- docx-export:1 -->")
    );
    assert!(result.markdown.ends_with("Two\n\n> Second\n"));
    assert_eq!(result.anchors.len(), 2);
}

#[test]
fn a_box_in_a_list_has_its_own_numbering_and_table() {
    let numbering = numbering_part(
        r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>
        <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#,
        r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#,
    );
    let blocks = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr><w:tc><w:p>{}</w:p></w:tc></w:tr></w:tbl>"#,
        numbered("0E820001", 1, 0, "Inner"),
        run("Grid")
    );
    let first = numbered("0E820002", 1, 0, "Outer")
        .replace("</w:p>", &format!("{}</w:p>", box_run(1, &blocks)));
    let xml = first + &numbered("0E820003", 1, 0, "Next");
    let bytes = Package::new(&xml).numbering(&numbering).bytes();
    let result = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    assert!(result.markdown.ends_with(concat!(
        "1. Outer\n   > 1. Inner\n   >\n   > | Grid |\n   > | --- |\n",
        "<!-- docx-export:1 -->\n2. Next\n"
    )));
    assert_eq!(result.anchors.len(), 2);
}

#[test]
fn list_items_keep_their_quotes_at_each_level_inside_and_outside_boxes() {
    let first = numbered("0E820010", 1, 0, "Parent").replace(
        "</w:p>",
        &format!("{}{}</w:p>", box_text(1, "One"), box_text(2, "Two")),
    );
    let child = numbered("0E820011", 1, 1, "Child")
        .replace("</w:p>", &format!("{}</w:p>", box_text(3, "Three")));
    let items = first + &child + &numbered("0E820012", 1, 0, "Next");
    let result = box_markdown(&items);
    assert!(result.markdown.contains(concat!(
        "- Parent\n  > One\n\n  > Two\n",
        "    <!-- docx-export:1 -->\n    - Child\n      > Three\n",
        "<!-- docx-export:2 -->\n- Next"
    )));
    let nested = box_markdown(&para("0E820013", &box_run(4, &items)));
    assert!(nested.markdown.ends_with(concat!(
        "> - Parent\n>   > One\n>\n>   > Two\n",
        ">     - Child\n>       > Three\n> - Next\n"
    )));
}

#[test]
fn lists_in_a_text_box_keep_the_indent_of_their_levels() {
    let level = |level: u32, number: u32| {
        format!(
            r#"<w:lvl w:ilvl="{level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%{number}."/></w:lvl>"#
        )
    };
    let numbering = numbering_part(
        &format!(
            r#"<w:abstractNum w:abstractNumId="0">{}{}</w:abstractNum>"#,
            level(0, 1),
            level(1, 2)
        ),
        r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#,
    );
    let quoted = |blocks: &str| {
        let outer = numbered("0E820014", 1, 0, "Outer")
            .replace("</w:p>", &format!("{}</w:p>", box_run(5, blocks)));
        let xml = outer + &numbered("0E820015", 1, 1, "Below");
        let bytes = Package::new(&xml).numbering(&numbering).bytes();
        export_docx_markdown(&bytes, &options(RevisionView::Accepted))
            .unwrap()
            .markdown
    };
    let below = "    <!-- docx-export:1 -->\n    1. Below\n";
    let parent = numbered("0E820016", 1, 0, "Parent");
    let child = numbered("0E820019", 1, 1, "Child");
    let tab = format!("{}<w:r><w:tab/></w:r>{}", run(" "), run("continued"));
    for between in ["", &para("0E82001A", ""), &para("0E82001A", &tab)] {
        let markdown = quoted(&format!("{parent}{between}{child}"));
        let expected = format!("   >     1. Child\n{below}");
        assert!(markdown.ends_with(&expected), "{markdown}");
    }
    let markdown = quoted(&(child + &parent));
    let expected = format!("   >     1. Child\n   > 1. Parent\n{below}");
    assert!(markdown.ends_with(&expected), "{markdown}");
}

#[test]
fn quotes_start_below_the_text_of_long_and_empty_numbered_items() {
    let numbering = numbering_part(
        r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="100"/>
        <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#,
        r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#,
    );
    let item = |id, text| {
        numbered(id, 1, 0, text).replace("</w:p>", &format!("{}</w:p>", box_text(1, "Box")))
    };
    let xml = item("0E820017", "Item") + &item("0E820018", "");
    let bytes = Package::new(&xml).numbering(&numbering).bytes();
    let result = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    assert!(result.markdown.ends_with(concat!(
        "100. Item\n     > Box\n",
        "<!-- docx-export:1 -->\n101. \n     > Box\n"
    )));

    let numbering = numbering
        .replace("decimal", "lowerLetter")
        .replace("%1.", " (%1)");
    let bytes = Package::new(&xml).numbering(&numbering).bytes();
    let result = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    assert!(result.markdown.contains(" Item\n   > Box\n"));
}

#[test]
fn quoted_images_read_as_in_the_body_but_make_no_quote_alone() {
    let picture = image("rIdMissing", "");
    let mixed = para("0E82001B", &format!("{}{picture}", run("Logo")));
    let result = box_markdown(&para("0E82001C", &box_run(1, &mixed)));
    assert!(result.markdown.ends_with("\n\n> Logo![image]()\n"));

    let alone = para("0E82001D", &picture);
    let result = box_markdown(&para("0E82001E", &box_run(1, &alone)));
    assert_box_marker(&result, "wps:txbx");
    assert!(!result.markdown.contains("\n>"));
}

#[test]
fn quotes_leave_out_the_names_and_notes_of_shapes_without_text() {
    let shape = box_run(2, "<w:p/>");
    let blocks = format!("<w:p>{}{shape}</w:p>", run("Total"));
    let result = box_markdown(&para("0E820019", &box_run(1, &blocks)));
    assert!(result.markdown.ends_with("\n\n> Total\n"));

    let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
    let empty = box_run(1, &format!("<w:p>{shape}</w:p>"));
    let result = box_markdown(&para("0E82001A", &format!("{math}{empty}")));
    assert_box_marker(&result, "wps:txbx");
    assert!(!result.markdown.contains("\n>"));
    let unsupported = result
        .diagnostics
        .iter()
        .filter(|note| note.code == DiagnosticCode::UnsupportedContent)
        .map(|note| note.message.as_str());
    assert!(unsupported.eq(["An inline wps:txbx is not represented in the export."]));
}

#[test]
fn box_paragraphs_follow_visibility_and_revision_view() {
    let blocks = format!(
        r#"<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r></w:p>
        <w:p><w:del w:id="1" w:author="Ann"><w:r><w:delText>Old</w:delText></w:r></w:del></w:p>
        <w:p>{}</w:p>"#,
        run("Shown")
    );
    let bytes = Package::new(&para("0E820004", &box_run(1, &blocks))).bytes();
    for options in visibility_options() {
        let result = export_docx_markdown(&bytes, &options).unwrap();
        assert!(result.markdown.contains("> Shown"));
        assert!(!result.markdown.contains("Secret"));
        assert_eq!(
            result.markdown.contains("Old"),
            options.revision_view != RevisionView::Accepted
        );
        assert_eq!(
            result.markdown.contains("Old</del>"),
            options.revision_view == RevisionView::Markup
        );
        assert_note(&result, OMITTED_NOTE);
    }
}

#[test]
fn quoted_text_inherits_box_revisions_once_in_markup() {
    let blocks = format!(
        r#"<w:p>{}<w:del w:id="3" w:author="Eve"><w:r><w:delText>Old</w:delText></w:r></w:del>
        </w:p><w:p><w:ins w:id="1" w:author="Ann">{}</w:ins></w:p>"#,
        run("New"),
        run("Same")
    );
    let xml = format!(
        r#"<w:p>{}<w:ins w:id="1" w:author="Ann">{}</w:ins>
        <w:del w:id="2" w:author="Bob">{}</w:del></w:p>"#,
        run("Body"),
        group_run(1, &box_shape(3, &blocks)),
        group_run(2, &box_shape(4, &format!("<w:p>{}</w:p>", run("Removed"))))
    );
    let bytes = Package::new(&xml).bytes();
    let render = |view| {
        export_docx_markdown(&bytes, &options(view))
            .unwrap()
            .markdown
    };
    assert!(render(RevisionView::Accepted).ends_with("\n\n> New\n>\n> Same\n"));
    assert!(render(RevisionView::Original).ends_with("\n\n> Removed\n"));
    assert!(render(RevisionView::Markup).ends_with(concat!(
        "\n\n> <ins data-author=\"Ann\">New</ins>",
        "<ins data-author=\"Ann\"><del data-author=\"Eve\">Old</del></ins>\n>\n",
        "> <ins data-author=\"Ann\">Same</ins>\n\n",
        "> <del data-author=\"Bob\">Removed</del>\n"
    )));
}

#[test]
fn quoted_groups_inherit_control_and_field_revisions_only_inside_the_box() {
    let group = group_run(1, &box_shape(2, &format!("<w:p>{}</w:p>", run("Inside"))));
    let tracked = format!(r#"<w:del w:id="2" w:author="Bob">{group}</w:del>"#);
    let field = format!(r#"<w:fldSimple w:instr=" AUTHOR ">{group}</w:fldSimple>"#);
    let insert = |content| format!(r#"<w:ins w:id="1" w:author="Ann">{content}</w:ins>"#);
    for (runs, expected) in [
        (
            insert(form_control("", &format!("{}{tracked}", run("Outside")))),
            r#"<ins data-author="Ann"><del data-author="Bob">Inside</del></ins>"#,
        ),
        (
            form_control("", &insert(field)),
            r#"<ins data-author="Ann">Inside</ins>"#,
        ),
    ] {
        let bytes = Package::new(&para("0E820014", &runs)).bytes();
        let options = options(RevisionView::Markup);
        let result = export_docx_markdown(&bytes, &options).unwrap();
        let content = export(&bytes, &options);
        let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
        assert_eq!(
            result.markdown,
            format!("{}\n\n> {expected}\n", rendered.markdown.trim_end())
        );
        assert_eq!(rendered.markdown.matches("<ins ").count(), 1);
    }
}

#[test]
fn hidden_shapes_keep_their_markers_and_skip_their_text() {
    let blocks = format!("<w:p>{}</w:p>", run("Secret"));
    let member = box_shape(2, &blocks);
    for (drawing, element) in [
        (box_run(1, &blocks), "wps:txbx"),
        (group_run(1, &member), "wps:wsp"),
    ] {
        let hidden = drawing.replace("<wp:docPr ", r#"<wp:docPr hidden="1" "#);
        let result = box_markdown(&para("0E820015", &hidden));
        assert_box_marker(&result, element);
        assert!(!result.markdown.contains("\n>"));
    }
    let hidden = member.replace("<wps:cNvPr ", r#"<wps:cNvPr hidden="1" "#);
    let shown = box_shape(3, &format!("<w:p>{}</w:p>", run("Shown")));
    let result = box_markdown(&para("0E820016", &group_run(1, &(hidden + &shown))));
    assert!(!result.markdown.contains("Secret"));
    assert!(result.markdown.ends_with("> Shown\n"));
}

#[test]
fn hidden_and_empty_boxes_add_no_quote() {
    let hidden = box_text(1, "Secret").replacen("<w:r>", "<w:r><w:rPr><w:vanish/></w:rPr>", 1);
    let result = box_markdown(&para("0E820005", &hidden));
    assert!(!result.markdown.contains("Secret"));
    assert!(!result.markdown.contains("docx-unsupported"));
    assert_note(&result, OMITTED_NOTE);
    let empty = box_markdown(&para("0E820006", &box_run(2, "<w:p/>")));
    assert!(empty.markdown.contains("<!-- docx-unsupported: wps:"));
    assert!(!empty.markdown.contains("\n>"));
}

#[test]
fn nested_boxes_escape_line_starts_and_show_form_states() {
    let blocks = format!(
        "<w:p><w:r><w:t># title</w:t><w:br/><w:t>1. entry</w:t></w:r>{}</w:p><w:p>{}</w:p>",
        box_text(2, "- nested"),
        checkbox("<w:checked/>", "")
    );
    let result = box_markdown(&para("0E820007", &box_run(1, &blocks)));
    assert!(result.markdown.contains("> \\# title\\\n> 1\\. entry"));
    assert!(result.markdown.contains("> > \\- nested"));
    assert!(result.markdown.contains("> ☒"));
    assert_eq!(result.anchors.len(), 1);
}

#[test]
fn a_box_is_visible_even_when_all_the_heading_runs_are_hidden() {
    let blocks = r#"<w:p><w:hyperlink w:anchor="target">
        <w:r><w:sym w:font="Symbol" w:char="F061"/></w:r></w:hyperlink></w:p>"#;
    let xml = format!(
        r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>
        <w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r>{}</w:p>"#,
        box_run(1, blocks)
    );
    let result = box_markdown(&xml);
    assert!(
        result
            .markdown
            .ends_with("<!-- docx-export:0 -->\n\n> [α](#target)\n")
    );
    assert_eq!(result.anchors.len(), 1);
    assert_note(&result, OMITTED_NOTE);
}

#[test]
fn a_reference_inside_a_box_keeps_a_note_with_a_hidden_body_reference() {
    let reference = r#"<w:footnoteReference w:id="1"/>"#;
    let hidden = format!("<w:r><w:rPr><w:vanish/></w:rPr>{reference}</w:r>");
    let boxed = box_run(1, &format!("<w:p><w:r>{reference}</w:r></w:p>"));
    let notes = format!(
        r#"<w:footnotes {}><w:footnote w:id="1"><w:p>{}</w:p></w:footnote></w:footnotes>"#,
        fixture::namespaces(),
        run("Note text")
    );
    let bytes = Package::new(&format!("<w:p>{hidden}{boxed}</w:p>"))
        .part(
            "footnotes.xml",
            "rIdNotes",
            "footnotes",
            "footnotes",
            &notes,
        )
        .bytes();
    let options = with_stories(
        RevisionView::Accepted,
        &[StorySelection::Body, StorySelection::Footnotes],
    );
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(result.markdown.contains("> [^fn-1]"));
    assert!(result.markdown.contains("[^fn-1]: Note text"));
}

fn note_export(kind: &str, props: &str, blocks: &str) -> MarkdownContent {
    let (part, story) = match kind {
        "footnote" => ("footnotes", StorySelection::Footnotes),
        _ => ("endnotes", StorySelection::Endnotes),
    };
    let notes = format!(
        r#"<w:{part} {}><w:{kind} w:id="1">{blocks}</w:{kind}></w:{part}>"#,
        fixture::namespaces()
    );
    let body =
        format!(r#"<w:p><w:r><w:rPr>{props}</w:rPr><w:{kind}Reference w:id="1"/></w:r></w:p>"#);
    let bytes = Package::new(&body)
        .part(&format!("{part}.xml"), "rIdNotes", part, part, &notes)
        .bytes();
    let options = with_stories(RevisionView::Accepted, &[StorySelection::Body, story]);
    export_docx_markdown(&bytes, &options).unwrap()
}

fn note_markdown(kind: &str, blocks: &str) -> String {
    note_export(kind, "", blocks).markdown
}

#[test]
fn a_box_in_a_note_is_quoted_inside_the_note() {
    let two = format!("<w:p>{}</w:p><w:p>{}</w:p>", run("One"), run("Two"));
    let mark = "<w:r><w:footnoteRef/></w:r>".to_owned();
    for (content, expected) in [
        (
            run("Note") + &box_run(1, &two),
            "Note\n\n    > One\n    >\n    > Two\n",
        ),
        (
            mark + &run(" ") + &box_run(1, &two),
            "> One\n    >\n    > Two\n",
        ),
        (run("    ") + &box_run(1, &two), "> One\n    >\n    > Two\n"),
        (
            box_text(1, "One") + &box_text(2, "Two"),
            "> One\n\n    > Two\n",
        ),
    ] {
        for (kind, label) in [("footnote", "fn"), ("endnote", "en")] {
            let markdown = note_markdown(kind, &format!("<w:p>{content}</w:p>"));
            let expected = format!("\n[^{label}-1]: {expected}");
            assert!(markdown.ends_with(&expected), "{markdown}");
        }
    }
    let heading = r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>"#;
    let markdown = note_markdown(
        "footnote",
        &format!("{heading}{}</w:p>", box_text(1, "Box")),
    );
    assert!(markdown.ends_with("\n[^fn-1]: > Box\n"), "{markdown}");
    let item = numbered("0E820020", 1, 0, "Item")
        .replace("</w:p>", &format!("{}</w:p>", box_text(1, "Box")));
    let markdown = note_markdown("footnote", &item);
    assert!(markdown.ends_with("\n[^fn-1]: - Item\n      > Box\n"));
    let later = format!(
        "<w:p>{}</w:p>{}",
        run("Note"),
        para("0E820021", &box_text(1, "Box"))
    );
    assert!(note_markdown("footnote", &later).ends_with(" -->\n\n> Box\n"));
}

#[test]
fn a_box_and_its_owner_fit_or_stop_together() {
    let xml = format!(
        "<w:p>{}</w:p><w:p>{}{}</w:p>",
        run("Prefix"),
        run("Owner"),
        box_text(1, &"x".repeat(8192))
    );
    let bytes = Package::new(&xml).bytes();
    for (max_bytes, max_blocks) in [(Some(4096), None), (None, Some(2))] {
        let options = ExportOptions {
            max_bytes,
            max_blocks,
            ..options(RevisionView::Accepted)
        };
        let result = export_docx_markdown(&bytes, &options).unwrap();
        assert!(result.truncated);
        assert!(result.markdown.ends_with("Prefix\n"));
        assert_eq!(result.anchors.len(), 1);
        assert!(
            result
                .diagnostics
                .iter()
                .any(|note| note.code == DiagnosticCode::Truncated)
        );
    }
    let options = ExportOptions {
        max_blocks: Some(3),
        ..options(RevisionView::Accepted)
    };
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(!result.truncated);
    assert!(result.markdown.contains("Owner\n\n> xxxx"));
    let bytes = Package::new(&format!("{xml}<w:p>{}</w:p>", run("After"))).bytes();
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(result.truncated);
    assert!(result.markdown.contains("Owner\n\n> xxxx"));
    assert!(!result.markdown.contains("After"));
}

#[test]
fn a_cut_table_keeps_the_boxes_of_its_kept_rows() {
    let rows: String = (1..=40)
        .map(|row| {
            let cell = run(&format!("Row {row}."));
            let boxed = box_text(row, &format!("Box {row}. {}", "x".repeat(60)));
            format!("<w:tr><w:tc><w:p>{cell}{boxed}</w:p></w:tc></w:tr>")
        })
        .collect();
    let table = |rows: &str| {
        let grid = r#"<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#;
        Package::new(&format!("<w:tbl>{grid}{rows}</w:tbl>")).bytes()
    };
    let bytes = table(&rows);
    let full = export_docx_markdown(&bytes, &options(RevisionView::Accepted)).unwrap();
    for (max_bytes, max_blocks) in [(Some(2_048), None), (None, Some(20))] {
        let options = ExportOptions {
            max_bytes,
            max_blocks,
            ..options(RevisionView::Accepted)
        };
        let cut = export_docx_markdown(&bytes, &options).unwrap();
        assert!(cut.truncated);
        let rows = cut.markdown.strip_suffix("</table>\n").unwrap();
        assert!(full.markdown.starts_with(rows));
        let kept = rows.matches("<tr>").count();
        assert!((1..40).contains(&kept));
        assert_eq!(rows.matches("<blockquote>").count(), kept);
        if max_blocks.is_some() {
            assert_eq!(kept, 9);
        }
    }

    let boxed = group_run(1, &box_shape(2, &format!("<w:p>{}</w:p>", run("Inside"))));
    let field = format!(r#"<w:fldSimple w:instr=" AUTHOR ">{boxed}</w:fldSimple>"#);
    let rows = [field, run("Next")]
        .map(|cell| format!("<w:tr><w:tc><w:p>{cell}</w:p></w:tc></w:tr>"))
        .concat();
    let options = ExportOptions {
        max_blocks: Some(3),
        ..options(RevisionView::Accepted)
    };
    let cut = export_docx_markdown(&table(&rows), &options).unwrap();
    assert!(cut.markdown.contains("Inside") && !cut.markdown.contains("Next"));
}

#[test]
fn the_markdown_limit_counts_symbols_as_shown() {
    let brackets = format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>{}</w:t></w:r>"#,
        "\u{f028}".repeat(1_000)
    );
    let xml = para("0E820010", &brackets) + &para("0E820011", &run("After"));
    let options = ExportOptions {
        max_bytes: Some(2_048),
        ..options(RevisionView::Accepted)
    };
    let result = export_docx_markdown(&Package::new(&xml).bytes(), &options).unwrap();
    assert!(!result.truncated);
    assert!(result.markdown.contains(&"(".repeat(1_000)));
    assert!(result.markdown.ends_with("After\n"));
}

#[test]
fn edited_markdown_still_quotes_boxes() {
    let bytes = Package::new(&para("0E820008", &box_text(1, "Inside"))).bytes();
    let doc = open(&bytes);
    doc.insert_text(
        &EditCtx::local("", ""),
        docx_edit::Position::new("body", 0),
        "Edited",
        docx_edit::FormatPolicy::Inherit,
    )
    .unwrap();
    let options = options(RevisionView::Accepted);
    let result = doc.export_markdown(&options).unwrap().content;
    assert!(result.markdown.ends_with("Edited\n\n> Inside\n"));
}

#[test]
fn empty_headings_only_write_their_marker_in_both_markdown_calls() {
    let options = options(RevisionView::Accepted);
    for (runs, expected) in [
        ("", "<!-- docx-export:0 -->\n"),
        (
            page_break(),
            "<!-- docx-export:0 -->\n<!-- docx-break: page -->\n",
        ),
    ] {
        let xml = format!(r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{runs}</w:p>"#);
        let bytes = Package::new(&xml).bytes();
        let content = export(&bytes, &options);
        assert!(matches!(
            body(&content)[0].content,
            BlockKind::Heading { .. }
        ));
        for result in [
            export_docx_markdown(&bytes, &options).unwrap(),
            render_docx_markdown(&content, &MarkdownOptions::default()).unwrap(),
        ] {
            assert!(result.markdown.ends_with(expected));
            assert_eq!(result.anchors.len(), 1);
        }
    }
}

const VISIBLE_NOTE: &str = "Hidden text is rendered as visible text.";
const OMITTED_NOTE: &str = "Hidden text is left out.";

fn assert_note(result: &MarkdownContent, message: &str) {
    let notes = result
        .diagnostics
        .iter()
        .filter(|note| note.code == DiagnosticCode::MarkdownLossy && note.message == message);
    assert_eq!(notes.count(), 1, "{result:?}");
}

const SYMBOL_NOTE: &str =
    "Symbol characters without a known Unicode character are written as stored.";

fn symbol_export(bytes: &[u8]) -> (DocxStructuredContent, MarkdownContent) {
    let options = options(RevisionView::Accepted);
    let content = export(bytes, &options);
    let json = serde_json::to_string(&content).unwrap();
    let restored = serde_json::from_str(&json).unwrap();
    let rendered = render_docx_markdown(&restored, &MarkdownOptions::default()).unwrap();
    let exported = export_docx_markdown(bytes, &options).unwrap();
    assert_eq!(rendered.markdown, exported.markdown);
    (content, exported)
}

fn assert_text(block: &Block, stored: &str, shown: &str) {
    let [inline] = inlines(block) else {
        panic!("one text inline expected");
    };
    let json = serde_json::to_value(inline).unwrap();
    assert_eq!(json["text"], stored);
    if stored == shown {
        assert!(json.get("displayText").is_none());
    } else {
        assert_eq!(json["displayText"], shown);
    }
    let Anchor::Range(range) = &inline.anchor else {
        panic!("text range expected");
    };
    assert_eq!(range.start.offset, 0);
    assert_eq!(range.end.offset, stored.encode_utf16().count() as u32);
}

#[test]
fn symbol_elements_keep_their_slots_and_export_known_characters() {
    for (font, code, shown) in [
        ("Symbol", 0xf061, "α"),
        ("Wingdings", 0xf0fc, "✓"),
        ("Wingdings", 0xf0fb, "✗"),
        ("Wingdings", 0xf0e0, "→"),
        ("Wingdings", 0xf0fe, "☑"),
        ("Wingdings", 0xf0a8, "☐"),
        ("Wingdings", 0xf06f, "☐"),
        ("Wingdings", 0xf0fd, "☒"),
        ("Arial", 0x2713, "✓"),
        ("Unknown", 0xf034, "\u{f034}"),
        ("Symbol", 0xf0e6, "\u{f0e6}"),
    ] {
        let xml = format!(r#"<w:r><w:sym w:font="{font}" w:char="{code:04X}"/></w:r>"#);
        let bytes = Package::new(&para("0E700001", &xml)).bytes();
        let (content, result) = symbol_export(&bytes);
        let stored = char::from_u32(code).unwrap().to_string();
        assert_text(&body(&content)[0], &stored, shown);
        assert!(result.markdown.lines().any(|line| line == shown));
        if code >= 0xf000 && stored == shown {
            assert_note(&result, SYMBOL_NOTE);
        } else {
            assert!(result.diagnostics.iter().all(|d| d.message != SYMBOL_NOTE));
        }
    }
}

#[test]
fn symbol_runs_use_the_character_slot_and_keep_stored_offsets() {
    for (fonts, stored, shown) in [
        (r#"w:ascii="Symbol""#, "a+b", "α+β"),
        (r#"w:hAnsi="Symbol""#, "\u{f0b3}", "≥"),
        (r#"w:hAnsi="Wingdings""#, "ü", "✓"),
        (r#"w:hAnsi="Symbol""#, "a", "a"),
        (r#"w:ascii="Wingdings""#, "ü", "ü"),
        (r#"w:ascii="Symbol""#, "aé", "αé"),
        (r#"w:ascii="Symbol" w:hAnsi="Arial""#, "aü", "αü"),
        (r#"w:eastAsia="Symbol""#, "ab", "ab"),
        (r#"w:ascii="Symbol" w:asciiTheme="minorHAnsi""#, "ab", "ab"),
        (r#"w:ascii="Wingdings""#, "!", "\u{1f589}"),
        (r#"w:ascii="Wingdings 2""#, "P", "✓"),
        (r#"w:ascii="Wingdings 3""#, "g", "→"),
        (r#"w:ascii="Webdings""#, "a", "✔"),
    ] {
        let xml = format!(r#"<w:r><w:rPr><w:rFonts {fonts}/></w:rPr><w:t>{stored}</w:t></w:r>"#);
        let bytes = Package::new(&para("0E700002", &xml)).bytes();
        let (content, result) = symbol_export(&bytes);
        assert_text(&body(&content)[0], stored, shown);
        assert!(result.markdown.lines().any(|line| line == shown));
    }
}

#[test]
fn unknown_symbols_are_noted_once_however_they_are_stored() {
    let symbols = |font: &str, text: &str, props: &str| {
        let fonts = format!(r#"<w:rFonts w:ascii="{font}" w:hAnsi="{font}"/>"#);
        format!("<w:r><w:rPr>{fonts}{props}</w:rPr><w:t>{text}</w:t></w:r>")
    };
    let unknown = symbols("Wingdings", "\u{ff}", "");
    let slot =
        r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Symbol"/></w:rPr><w:t>aæ</w:t></w:r>"#;
    let field = format!(r#"<w:fldSimple w:instr=" QUOTE x ">{unknown}</w:fldSimple>"#);
    let control = format!("<w:sdt><w:sdtContent>{unknown}</w:sdtContent></w:sdt>");
    let boxed = box_run(1, &format!("<w:p>{unknown}</w:p>"));
    let joined = run("Text") + &unknown;
    let both = unknown.clone() + &symbols("Wingdings", "\u{f0ff}", "");
    let note = para("0E700011", &unknown);
    let hidden = note_export("footnote", "<w:vanish/>", &note);
    assert!(hidden.diagnostics.iter().all(|d| d.message != SYMBOL_NOTE));
    assert_note(&note_export("footnote", "", &note), SYMBOL_NOTE);
    let long = para("0E700012", &(run(&"x".repeat(2_000)) + &unknown));
    let limited = ExportOptions {
        max_bytes: Some(1_024),
        ..options(RevisionView::Accepted)
    };
    let cut = export_docx_markdown(&Package::new(&long).bytes(), &limited).unwrap();
    assert!(cut.truncated && cut.diagnostics.iter().all(|d| d.message != SYMBOL_NOTE));
    let doc = open(&Package::new(&para("0E700013", &joined)).bytes());
    doc.insert_text(
        &EditCtx::local("", ""),
        docx_edit::Position::new("body", 0),
        "Edited",
        docx_edit::FormatPolicy::Inherit,
    )
    .unwrap();
    let edited = doc.export_markdown(&options(RevisionView::Accepted));
    assert_note(&edited.unwrap().content, SYMBOL_NOTE);
    for (runs, noted) in [
        (unknown.clone(), true),
        (joined, true),
        (boxed.clone() + &unknown, true),
        (slot.to_owned(), true),
        (field, true),
        (control, true),
        (boxed, true),
        (both, true),
        (symbols("Wingdings", "\u{fc}", ""), false),
        (symbols("Arial", "\u{ff}", ""), false),
        (symbols("Wingdings", "\u{ff}", "<w:vanish/>"), false),
    ] {
        let bytes = Package::new(&para("0E700010", &runs)).bytes();
        let options = options(RevisionView::Accepted);
        let result = export_docx_markdown(&bytes, &options).unwrap();
        if noted {
            assert_note(&result, SYMBOL_NOTE);
        } else {
            assert!(result.diagnostics.iter().all(|d| d.message != SYMBOL_NOTE));
        }
        let structure = export(&bytes, &options);
        let mut notes = structure.diagnostics.iter();
        assert!(notes.all(|d| d.message != SYMBOL_NOTE));
        let json = serde_json::to_string(&structure).unwrap();
        assert!(!json.contains(r#""id":"symbol""#));
    }
}

#[test]
fn rtl_symbol_runs_use_only_the_complex_script_font() {
    for (fonts, shown) in [
        (r#"w:ascii="Arial" w:cs="Symbol""#, "α≥"),
        (r#"w:ascii="Symbol" w:hAnsi="Symbol""#, "a³"),
    ] {
        let xml = format!(r#"<w:r><w:rPr><w:rFonts {fonts}/><w:rtl/></w:rPr><w:t>a³</w:t></w:r>"#);
        let bytes = Package::new(&para("0E70000E", &xml)).bytes();
        let (content, result) = symbol_export(&bytes);
        assert_text(&body(&content)[0], "a³", shown);
        assert!(result.markdown.lines().any(|line| line == shown));
    }
}

#[test]
fn live_symbol_slots_honor_the_east_asian_hint_without_formatting_marks() {
    let doc = open(&Package::new(&para("0E70000D", &run("aü"))).bytes());
    let fonts = yrs::Any::from_json(
        r#"{"ascii":"Symbol","hAnsi":"Arial","eastAsia":"Wingdings","hint":"eastAsia"}"#,
    )
    .unwrap();
    doc.format_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, 2),
        &InlineFormatDelta {
            other: [("fontFamily".to_owned(), Some(fonts))].into(),
            ..Default::default()
        },
    )
    .unwrap();
    let options = ExportOptions {
        include_formatting: Some(false),
        ..options(RevisionView::Accepted)
    };
    let content = doc.export_structured(&options).unwrap().content;
    assert_text(&body(&content)[0], "aü", "α✓");
    let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    assert_eq!(doc.export_markdown(&options).unwrap().content, rendered);
    assert!(rendered.markdown.contains("α✓"));
}

fn symbol_styles() -> String {
    format!(
        r#"<w:styles {}>
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
            <w:style w:type="character" w:styleId="GreekChar">
                <w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="Latin">
                <w:rPr><w:rFonts w:ascii="Arial"/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="GreekPara">
                <w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>
            </w:style>
            <w:style w:type="table" w:styleId="GreekTable">
                <w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>
            </w:style>
        </w:styles>"#,
        fixture::namespaces()
    )
}

#[test]
fn symbol_fonts_from_styles_reach_paragraphs_and_both_table_formats() {
    let xml = r#"
        <w:p w14:paraId="0E700003">
            <w:r><w:rPr><w:rStyle w:val="GreekChar"/></w:rPr><w:t>a+b</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E700004"><w:pPr><w:pStyle w:val="GreekPara"/></w:pPr>
            <w:r><w:t>a+b</w:t></w:r>
        </w:p>
        <w:tbl><w:tblPr><w:tblStyle w:val="GreekTable"/></w:tblPr>
            <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>
                <w:p w14:paraId="0E700005"><w:r><w:t>a+b</w:t></w:r></w:p>
            </w:tc></w:tr>
        </w:tbl>
        <w:p w14:paraId="0E700006"/>
        <w:tbl><w:tblPr><w:tblStyle w:val="GreekTable"/></w:tblPr>
            <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>
                <w:p w14:paraId="0E700007"><w:r><w:t>a+b</w:t></w:r></w:p>
                <w:p w14:paraId="0E700008">
                    <w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>
                    <w:r><w:sym w:font="Unknown" w:char="F034"/></w:r>
                    <w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Symbol" w:char="F0E6"/></w:r>
                </w:p>
            </w:tc></w:tr>
        </w:tbl>"#;
    let (content, result) = symbol_export(&Package::new(xml).styles(&symbol_styles()).bytes());
    for block in &body(&content)[..2] {
        assert_text(block, "a+b", "α+β");
    }
    for table in tables(&content) {
        assert_text(&table.rows[0].cells[0].blocks[0], "a+b", "α+β");
    }
    assert_eq!(result.markdown.matches("α+β").count(), 4);
    assert!(result.markdown.contains("α+β |"));
    assert!(result.markdown.contains("<p>α+β</p>"));
    assert!(result.markdown.contains("<strong>✓</strong>"));
    assert_note(&result, SYMBOL_NOTE);
}

#[test]
fn single_run_fields_use_the_font_of_the_stored_result() {
    let xml = r#"
        <w:p w14:paraId="0E70000F">
            <w:fldSimple w:instr=" REF x ">
                <w:r><w:rPr><w:rStyle w:val="GreekChar"/></w:rPr><w:t>a</w:t></w:r>
            </w:fldSimple>
        </w:p>
        <w:p w14:paraId="0E700010"><w:pPr><w:pStyle w:val="GreekPara"/></w:pPr>
            <w:fldSimple w:instr=" REF x ">
                <w:r><w:rPr><w:rStyle w:val="Latin"/></w:rPr><w:t>a</w:t></w:r>
            </w:fldSimple>
        </w:p>
        <w:p w14:paraId="0E700011">
            <w:r><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr>
                <w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText> REF x </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>a</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
        <w:p w14:paraId="0E700012">
            <w:fldSimple w:instr=" REF x ">
                <w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="eastAsia"/></w:rPr>
                    <w:t>³</w:t></w:r>
            </w:fldSimple>
        </w:p>"#;
    let (content, result) = symbol_export(&Package::new(xml).styles(&symbol_styles()).bytes());
    let expected = [("a", Some("α")), ("a", None), ("a", None), ("³", Some("≥"))];
    for (block, (stored, shown)) in body(&content).iter().zip(expected) {
        let fields = field_results(block);
        let [(_, CachedResult::Inline { inlines })] = fields.as_slice() else {
            panic!("one inline field result expected");
        };
        let InlineKind::Text { text, display_text } = &inlines[0].content else {
            panic!("text expected");
        };
        assert_eq!(text, stored);
        assert_eq!(display_text.as_deref(), shown);
    }
    assert_eq!(result.markdown.matches("\nα\n").count(), 1);
    assert_eq!(result.markdown.matches("\na\n").count(), 2);
}

#[test]
fn symbol_text_survives_joins_formatting_and_inline_containers() {
    let greek = r#"<w:r><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr><w:t>a</w:t></w:r>"#;
    let xml = format!(
        r#"<w:p w14:paraId="0E700009">
            <w:r><w:t>left</w:t></w:r>{greek}<w:r><w:t>right</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E70000A">
            <w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>
            <w:hyperlink w:anchor="target">{greek}</w:hyperlink>
            <w:fldSimple w:instr=" REF x ">{greek}</w:fldSimple>
            <w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr>
                <w:sdtContent>{greek}</w:sdtContent>
            </w:sdt>
        </w:p>
        <w:p w14:paraId="0E70000B"><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{greek}</w:p>"#
    );
    let (content, result) = symbol_export(&Package::new(&xml).bytes());
    assert_text(&body(&content)[0], "leftaright", "leftαright");
    assert!(result.markdown.contains("leftαright"));
    assert!(result.markdown.contains("✓[α](#target)αα"));
    assert!(result.markdown.contains("# α"));
}

#[test]
fn markdown_omits_emphasis_delimiters_around_symbols_only() {
    let xml = r#"<w:p w14:paraId="0E700012">
        <w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>
        <w:r><w:t>Yes</w:t></w:r>
        <w:hyperlink w:anchor="target">
            <w:r><w:rPr><w:i/><w:strike/></w:rPr><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>
        </w:hyperlink>
        <w:r><w:rPr><w:rFonts w:ascii="Symbol"/><w:b/></w:rPr><w:t>a</w:t></w:r>
    </w:p>"#;
    let (_, result) = symbol_export(&Package::new(xml).bytes());
    assert!(result.markdown.contains("\n✓Yes[☑](#target)**α**\n"));
}

#[test]
fn omitting_a_hidden_run_joins_the_visible_symbol_text() {
    let xml = r#"<w:p w14:paraId="0E70000C">
        <w:r><w:rPr><w:rFonts w:ascii="Symbol"/><w:b/></w:rPr><w:t>a</w:t></w:r>
        <w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r>
        <w:r><w:rPr><w:rFonts w:ascii="Symbol"/><w:b/></w:rPr><w:t>b</w:t></w:r>
    </w:p>"#;
    let bytes = Package::new(xml).bytes();
    let options = options(RevisionView::Accepted);
    let result = export_docx_markdown(&bytes, &options).unwrap();
    assert!(result.markdown.contains("**αβ**"));
    let content = export(&bytes, &options);
    let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
    assert!(rendered.markdown.contains("**α**hidden**β**"));
}

fn visibility_options() -> impl Iterator<Item = ExportOptions> {
    [
        RevisionView::Accepted,
        RevisionView::Original,
        RevisionView::Markup,
    ]
    .into_iter()
    .flat_map(|view| {
        [true, false].map(|formatting| ExportOptions {
            include_formatting: Some(formatting),
            ..options(view)
        })
    })
}

fn hidden_text(content: &DocxStructuredContent) -> Vec<String> {
    let mut runs: Vec<&Inline> = Vec::new();
    for block in body(content) {
        if let BlockKind::Table { table } = &block.content {
            for cell in table.rows.iter().flat_map(|row| &row.cells) {
                runs.extend(cell.blocks.iter().flat_map(inlines));
            }
        } else if paragraph_like(block) {
            runs.extend(inlines(block));
        }
    }
    let mut hidden = Vec::new();
    for run in runs {
        let children = match &run.content {
            InlineKind::Field {
                cached_result: CachedResult::Inline { inlines },
                ..
            } => inlines.as_slice(),
            _ => &[],
        };
        for inline in std::iter::once(run).chain(children) {
            assert_eq!(inline.marks.is_some(), content.include_formatting);
            if let InlineKind::Text { text, .. } = &inline.content
                && inline
                    .marks
                    .as_ref()
                    .is_some_and(|marks| marks.contains(&FormattingMark::Hidden))
            {
                hidden.push(text.clone());
            }
        }
    }
    hidden
}

fn hidden_styles() -> String {
    format!(
        r#"<w:styles {}>
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
            <w:style w:type="character" w:styleId="SecretChar">
                <w:rPr><w:vanish/></w:rPr>
            </w:style>
            <w:style w:type="paragraph" w:styleId="SecretPara">
                <w:rPr><w:vanish/></w:rPr>
            </w:style>
            <w:style w:type="table" w:styleId="SecretTable">
                <w:rPr><w:vanish/></w:rPr>
            </w:style>
            <w:style w:type="table" w:styleId="SecretRow">
                <w:tblStylePr w:type="firstRow">
                    <w:rPr><w:vanish/></w:rPr>
                </w:tblStylePr>
            </w:style>
            <w:style w:type="table" w:styleId="DerivedTable">
                <w:basedOn w:val="SecretRow"/>
                <w:tblStylePr w:type="firstRow">
                    <w:rPr><w:vanish w:val="0"/></w:rPr>
                </w:tblStylePr>
            </w:style>
        </w:styles>"#,
        fixture::namespaces()
    )
}

#[test]
fn markdown_omits_hidden_runs_only_on_export() {
    let xml = r#"
        <w:p w14:paraId="0E610001">
            <w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r>
            <w:r><w:rPr><w:b/><w:vanish/></w:rPr><w:t>Direct</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E610002">
            <w:r><w:rPr><w:rStyle w:val="SecretChar"/></w:rPr><w:t>Character</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E610003">
            <w:pPr><w:pStyle w:val="SecretPara"/></w:pPr>
            <w:r><w:t>Inherited</w:t></w:r>
            <w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Override</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E610004"><w:r><w:rPr><w:webHidden/></w:rPr><w:t>Web</w:t></w:r></w:p>
        <w:p w14:paraId="0E610005">
            <w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>
            <w:r><w:t>Mark</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E610006">
            <w:ins w:id="61" w:author="Ann">
                <w:r><w:rPr><w:vanish/></w:rPr><w:t>Inserted</w:t></w:r>
            </w:ins>
            <w:del w:id="62" w:author="Ann">
                <w:r><w:rPr><w:vanish/></w:rPr><w:delText>Deleted</w:delText></w:r>
            </w:del>
        </w:p>"#;
    let bytes = Package::new(xml).styles(&hidden_styles()).bytes();
    for options in visibility_options() {
        let content = export(&bytes, &options);
        let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
        let exported = export_docx_markdown(&bytes, &options).unwrap();
        let json = serde_json::to_string(&options).unwrap();
        for (result, expected) in [
            (
                free::export_docx_structured_json(&bytes, &json),
                serde_json::to_value(&content).unwrap(),
            ),
            (
                free::export_docx_markdown_json(&bytes, &json),
                serde_json::to_value(&exported).unwrap(),
            ),
        ] {
            let snapshot: serde_json::Value = serde_json::from_str(&result.unwrap()).unwrap();
            assert_eq!(snapshot["content"], expected);
        }
        let mut hidden = vec!["Direct", "Character", "Inherited"];
        if options.revision_view != RevisionView::Original {
            hidden.push("Inserted");
        }
        if options.revision_view != RevisionView::Accepted {
            hidden.push("Deleted");
        }
        if content.include_formatting {
            assert_eq!(hidden_text(&content), hidden);
            assert_note(&rendered, VISIBLE_NOTE);
        } else {
            assert!(hidden_text(&content).is_empty());
            assert_eq!(labels(&body(&content)[0]), ["BoldDirect"]);
        }
        assert_note(&exported, OMITTED_NOTE);
        for word in hidden {
            assert!(rendered.markdown.contains(word), "{}", rendered.markdown);
            assert!(!exported.markdown.contains(word), "{}", exported.markdown);
        }
        for word in ["Bold", "Override", "Web", "Mark"] {
            assert!(exported.markdown.contains(word), "{}", exported.markdown);
        }
    }
}

#[test]
fn markdown_keeps_hidden_text_when_one_style_hides_and_another_turns_hidden_off() {
    let hide = "<w:rPr><w:vanish/></w:rPr>";
    let show = r#"<w:rPr><w:vanish w:val="0"/></w:rPr>"#;
    let styles = |defaults: &str, normal: &str, secret: &str, shown: &str| {
        format!(
            r#"<w:styles {}>
                <w:docDefaults><w:rPrDefault>{defaults}</w:rPrDefault></w:docDefaults>
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal">{normal}</w:style>
                <w:style w:type="paragraph" w:styleId="SecretPara">{secret}</w:style>
                <w:style w:type="character" w:styleId="ShowChar">{shown}</w:style>
            </w:styles>"#,
            fixture::namespaces()
        )
    };
    let props = r#"<w:rPr><w:rStyle w:val="ShowChar"/></w:rPr>"#;
    let picture = image("rIdImage", "Chart").replacen("<w:r>", &format!("<w:r>{props}"), 1);
    let xml = format!(
        r#"<w:p w14:paraId="0E690001">
            <w:pPr><w:pStyle w:val="SecretPara"/></w:pPr>
            <w:r>{props}<w:t>Plain</w:t></w:r>
            {picture}
            <w:fldSimple w:instr=" REF x "><w:r>{props}<w:t>Result</w:t></w:r></w:fldSimple>
        </w:p>
        <w:p w14:paraId="0E690002"><w:r><w:t>Body</w:t></w:r></w:p>
        <w:p w14:paraId="0E690003"><w:r>{hide}<w:t>Direct</w:t></w:r></w:p>"#
    );
    for (styles, doubtful) in [
        (styles("", "", hide, show), true),
        (styles(hide, show, "", ""), true),
        (styles("", "", hide, ""), false),
        (styles("", "", "", show), false),
    ] {
        let bytes = Package::new(&xml)
            .styles(&styles)
            .rel("rIdImage", "image", "media/image1.png")
            .bytes();
        for options in visibility_options() {
            let exported = export_docx_markdown(&bytes, &options).unwrap();
            assert_eq!(exported.markdown.contains("Direct"), doubtful);
            if doubtful {
                let rendered =
                    render_docx_markdown(&export(&bytes, &options), &MarkdownOptions::default());
                assert_eq!(exported.markdown, rendered.unwrap().markdown);
                assert_note(&exported, VISIBLE_NOTE);
            } else {
                assert_note(&exported, OMITTED_NOTE);
            }
        }
    }
}

#[test]
fn markdown_keeps_cell_text_and_field_results_when_the_table_style_hides_text() {
    for style in ["SecretTable", "SecretRow", "DerivedTable"] {
        let xml = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/><w:tblLook w:firstRow="1"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
                <w:tr><w:tc><w:p w14:paraId="0E680001">
                    <w:r><w:t>Plain</w:t></w:r>
                    <w:fldSimple w:instr=" REF x ">
                        <w:r><w:rPr><w:vanish/></w:rPr><w:t>Result</w:t></w:r>
                    </w:fldSimple>
                    <w:r><w:rPr><w:rStyle w:val="SecretChar"/></w:rPr><w:t>Cancelled</w:t></w:r>
                </w:p></w:tc></w:tr>
            </w:tbl>"#
        );
        let bytes = Package::new(&xml).styles(&hidden_styles()).bytes();
        for options in visibility_options() {
            let exported = export_docx_markdown(&bytes, &options).unwrap();
            for word in ["Plain", "Result", "Cancelled"] {
                assert!(exported.markdown.contains(word), "{style} lost {word}");
            }
        }
    }
}

#[test]
fn pending_formatting_preserves_every_word_the_view_can_reconstruct() {
    let xml = r#"
        <w:p w14:paraId="0E670001">
            <w:r><w:rPr><w:vanish/>
                <w:rPrChange w:id="71" w:author="Ann"><w:rPr/></w:rPrChange>
            </w:rPr><w:t>Run</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E670002">
            <w:pPr><w:pStyle w:val="SecretPara"/>
                <w:pPrChange w:id="72" w:author="Ann">
                    <w:pPr><w:pStyle w:val="Normal"/></w:pPr>
                </w:pPrChange>
            </w:pPr>
            <w:r><w:t>Paragraph</w:t></w:r>
            <w:fldSimple w:instr=" REF x ">
                <w:r><w:rPr><w:vanish/></w:rPr><w:t>Nested</w:t></w:r>
                <w:r><w:rPr><w:i/></w:rPr><w:t>Result</w:t></w:r>
            </w:fldSimple>
        </w:p>
        <w:p w14:paraId="0E670003">
            <w:r><w:rPr><w:vanish/></w:rPr><w:t>Neighbour</w:t></w:r>
            <w:r><w:rPr><w:b/>
                <w:rPrChange w:id="73" w:author="Ann"><w:rPr/></w:rPrChange>
            </w:rPr><w:t>Bold</w:t></w:r>
        </w:p>
        <w:p w14:paraId="0E670004">
            <w:r><w:rPr><w:rStyle w:val="SecretChar"/>
                <w:rPrChange w:id="74" w:author="Ann"><w:rPr/></w:rPrChange>
            </w:rPr><w:t>Character</w:t></w:r>
        </w:p>
        <w:tbl><w:tblPr>
            <w:tblPrChange w:id="75" w:author="Ann">
                <w:tblPr><w:jc w:val="center"/></w:tblPr>
            </w:tblPrChange>
        </w:tblPr>
            <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr><w:tc><w:p w14:paraId="0E670005">
                <w:r><w:rPr><w:vanish/></w:rPr><w:t>Cell</w:t></w:r>
            </w:p></w:tc></w:tr>
        </w:tbl>"#;
    let bytes = Package::new(xml).styles(&hidden_styles()).bytes();
    for options in visibility_options() {
        let content = export(&bytes, &options);
        let hidden = hidden_text(&content);
        if !content.include_formatting {
            assert!(hidden.is_empty());
        } else if options.revision_view == RevisionView::Accepted {
            assert_eq!(
                hidden,
                [
                    "Run",
                    "Paragraph",
                    "Nested",
                    "Result",
                    "Neighbour",
                    "Character",
                    "Cell"
                ]
            );
        }
        let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
        let exported = export_docx_markdown(&bytes, &options).unwrap();
        assert_eq!(exported.markdown, rendered.markdown, "{options:?}");
        assert!(exported.markdown.contains("Cell"));
        assert_note(&exported, VISIBLE_NOTE);
    }
}

fn set_hidden(doc: &EditingDoc, ctx: &EditCtx, id: &str, hidden: bool) {
    let end = doc.paragraph_mark_position(id).unwrap().index;
    doc.format_range(
        ctx,
        StoryRange::new("body", 0, end),
        &InlineFormatDelta {
            other: [("hidden".to_owned(), hidden.then_some(yrs::Any::Bool(true)))].into(),
            ..Default::default()
        },
    )
    .unwrap();
}

#[test]
fn session_markdown_keeps_text_hidden_by_an_edit_or_suggestion() {
    let bytes = Package::new(&para("0E630001", &run("Secret"))).bytes();
    for suggesting in [false, true] {
        let doc = open(&bytes);
        let edit = EditCtx::local("Ann", "2026-11-10T12:00:00Z");
        let edit = if suggesting { edit.suggesting() } else { edit };
        set_hidden(&doc, &edit, "0E630001", true);
        for options in visibility_options() {
            let content = doc.export_structured(&options).unwrap().content;
            let rendered = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
            assert!(rendered.markdown.contains("Secret"));
            if content.include_formatting {
                assert_eq!(hidden_text(&content), ["Secret"]);
                assert_note(&rendered, VISIBLE_NOTE);
            } else {
                assert!(hidden_text(&content).is_empty());
            }
            let exported = doc.export_markdown(&options).unwrap().content;
            assert_eq!(exported, rendered);
        }
    }
}

#[test]
fn edited_field_results_render_like_the_live_structure() {
    let xml = r#"<w:p w14:paraId="0E660001">
        <w:fldSimple w:instr=" REF x ">
            <w:r><w:rPr><w:vanish/></w:rPr><w:t>Sin</w:t><w:t>gle</w:t></w:r>
        </w:fldSimple>
        <w:fldSimple w:instr=" REF y ">
            <w:r><w:rPr><w:vanish/></w:rPr><w:t>First</w:t></w:r>
            <w:r><w:rPr><w:vanish/><w:i/></w:rPr><w:t>Second</w:t></w:r>
        </w:fldSimple>
    </w:p>"#;
    let words = ["Single", "First", "Second"];
    let visible = xml.replace("<w:vanish/>", "");
    for (body_xml, stored_hidden) in [(xml, true), (visible.as_str(), false)] {
        let bytes = Package::new(body_xml).bytes();
        let doc = open(&bytes);
        set_hidden(&doc, &EditCtx::local("", ""), "0E660001", !stored_hidden);
        for options in visibility_options() {
            let content = export(&bytes, &options);
            if stored_hidden && content.include_formatting {
                assert_eq!(hidden_text(&content), words);
            } else {
                assert!(hidden_text(&content).is_empty());
            }
            let exported = export_docx_markdown(&bytes, &options).unwrap();
            let live = doc.export_structured(&options).unwrap().content;
            let fields = inlines(&body(&live)[0]);
            assert_eq!(fields.len(), 2);
            if live.include_formatting {
                for field in fields {
                    let marks = field.marks.as_ref().unwrap();
                    assert_eq!(marks.contains(&FormattingMark::Hidden), !stored_hidden);
                }
            } else {
                assert!(hidden_text(&live).is_empty());
            }
            let edited = doc.export_markdown(&options).unwrap().content;
            for word in words {
                assert_eq!(exported.markdown.contains(word), !stored_hidden);
                assert!(edited.markdown.contains(word), "{}", edited.markdown);
            }
            if stored_hidden {
                assert_note(&exported, OMITTED_NOTE);
            }
            let rendered = render_docx_markdown(&live, &MarkdownOptions::default()).unwrap();
            assert_eq!(edited, rendered);
        }
    }
}

#[test]
fn projected_field_children_keep_their_own_hidden_marks() {
    let result = r#"
        <w:r><w:rPr><w:b/></w:rPr><w:t>Start</w:t></w:r>
        <w:hyperlink w:anchor="_Toc1">
            <w:r><w:rPr><w:vanish/></w:rPr><w:t>Projected</w:t></w:r>
        </w:hyperlink>
        <w:r><w:rPr><w:vanish/></w:rPr><w:t>Stored</w:t></w:r>"#;
    let bytes = Package::new(&para("0E620002", &complex_field(" TOC ", result))).bytes();
    for options in visibility_options() {
        let content = export(&bytes, &options);
        if content.include_formatting {
            assert_eq!(hidden_text(&content), ["Projected", "Stored"]);
        } else {
            assert!(hidden_text(&content).is_empty());
        }
        let exported = export_docx_markdown(&bytes, &options).unwrap();
        assert!(exported.markdown.contains("Start"));
        assert!(exported.markdown.contains("Stored"));
        assert!(!exported.markdown.contains("Projected"));
        assert_note(&exported, VISIBLE_NOTE);
        assert_note(&exported, OMITTED_NOTE);
    }
}

#[test]
fn a_hidden_field_code_does_not_hide_the_result() {
    let code = "<w:r><w:rPr><w:vanish/></w:rPr>";
    let field = complex_field(" REF x ", &run("Shown"))
        .replace("<w:r><w:fldChar", &format!("{code}<w:fldChar"))
        .replace("<w:r><w:instrText", &format!("{code}<w:instrText"));
    let bytes = Package::new(&para("0E620001", &field)).bytes();
    for options in visibility_options() {
        let content = export(&bytes, &options);
        if content.include_formatting {
            assert_eq!(hidden_text(&content), ["Shown"]);
        } else {
            assert!(hidden_text(&content).is_empty());
        }
        let exported = export_docx_markdown(&bytes, &options).unwrap();
        assert!(exported.markdown.contains("Shown"));
        assert_note(&exported, VISIBLE_NOTE);
    }
}

#[test]
fn simple_results_check_style_toggles_and_the_entire_display_text() {
    let xml = r#"
        <w:p w14:paraId="0E640001">
            <w:pPr><w:pStyle w:val="SecretPara"/></w:pPr>
            <w:fldSimple w:instr=" REF x ">
                <w:r><w:rPr><w:rStyle w:val="SecretChar"/></w:rPr><w:t>Cancelled</w:t></w:r>
            </w:fldSimple>
            <w:fldSimple w:instr=" REF y "><w:r><w:t>Inherited</w:t></w:r></w:fldSimple>
        </w:p>
        <w:p w14:paraId="0E640002">
            <w:fldSimple w:instr=" REF z ">
                <w:r><w:rPr><w:vanish/></w:rPr><w:t>Outer</w:t></w:r>
                <w:fldSimple w:instr=" REF inner "><w:r><w:t>Visible</w:t></w:r></w:fldSimple>
            </w:fldSimple>
        </w:p>
        <w:tbl><w:tblPr><w:tblStyle w:val="SecretTable"/></w:tblPr>
            <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr><w:tc><w:p w14:paraId="0E640003">
                <w:fldSimple w:instr=" REF x "><w:r><w:t>Cell</w:t></w:r></w:fldSimple>
            </w:p></w:tc></w:tr>
        </w:tbl>"#;
    let bytes = Package::new(xml).styles(&hidden_styles()).bytes();
    for options in visibility_options() {
        let content = export(&bytes, &options);
        if content.include_formatting {
            assert_eq!(
                hidden_text(&content),
                ["Cancelled", "Inherited", "OuterVisible", "Cell"]
            );
        } else {
            assert!(hidden_text(&content).is_empty());
        }
        let exported = export_docx_markdown(&bytes, &options).unwrap();
        for word in ["Cancelled", "OuterVisible", "Cell"] {
            assert!(exported.markdown.contains(word), "{}", exported.markdown);
        }
        assert!(!exported.markdown.contains("Inherited"));
        assert_note(&exported, VISIBLE_NOTE);
        assert_note(&exported, OMITTED_NOTE);
    }
}

#[test]
fn field_results_inherit_the_paragraph_style() {
    let styles = format!(
        r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/></w:rPr></w:style></w:styles>"#,
        fixture::namespaces()
    );
    let xml = format!(
        r#"<w:p w14:paraId="0E600001"><w:pPr><w:pStyle w:val="Loud"/></w:pPr>{}</w:p>"#,
        complex_field(
            " REF _Ref1 \\h ",
            r#"<w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>B</w:t></w:r>"#,
        )
    );
    let bytes = Package::new(&xml).styles(&styles).bytes();
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        open(&bytes)
            .export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        let results = field_results(&body(&content)[0]);
        let [(_, CachedResult::Inline { inlines })] = results.as_slice() else {
            panic!("an inline cached result");
        };
        let marks: Vec<(String, Option<Vec<FormattingMark>>)> = inlines
            .iter()
            .map(|inline| (label(inline), inline.marks.clone()))
            .collect();
        assert_eq!(
            marks,
            [
                ("A".to_owned(), Some(vec![FormattingMark::Bold])),
                (
                    "B".to_owned(),
                    Some(vec![FormattingMark::Bold, FormattingMark::Italic])
                ),
            ]
        );
    }
}

#[test]
fn a_completed_field_owner_is_kept_before_a_block_that_does_not_fit() {
    let xml = [
        para(
            "0E100001",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> 7 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>first</w:t></w:r>"#,
        ),
        para("0E100002", &run("second")),
        para("0E100003", r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#),
        para("0E100004", &run(&"y".repeat(100_000))),
    ]
    .concat();
    let content = export(
        &Package::new(&xml).bytes(),
        &ExportOptions {
            max_bytes: Some(16_384),
            ..options(RevisionView::Accepted)
        },
    );
    assert!(content.truncated);
    assert_eq!(body(&content).len(), 1);
    assert!(matches!(
        field_results(&body(&content)[0]).as_slice(),
        [(_, CachedResult::Blocks { blocks })] if blocks.len() == 3
    ));
}

#[test]
fn diagnostics_stay_capped() {
    let xml: String = (0..1_200)
        .map(|index| {
            para(
                &format!("1{index:07X}"),
                r#"<bofx:mark bofx:value="kept"/>"#,
            )
        })
        .collect();
    let content = export(
        &Package::new(&xml).bytes(),
        &options(RevisionView::Accepted),
    );
    assert!(content.diagnostics.len() <= 1_000);
    assert_eq!(count(&content, DiagnosticCode::UnsupportedContent), 100);
    assert!(content.diagnostics.iter().any(|diagnostic| {
        diagnostic.code == DiagnosticCode::UnsupportedContent && diagnostic.anchor.is_none()
    }));
    assert_eq!(body(&content).len(), 1_200);
}

#[test]
fn supported_table_depth_exports_its_innermost_paragraph() {
    let mut nested = para("01000000", &run("Deepest"));
    for level in 0..40 {
        nested = format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>{nested}{}</w:tc></w:tr></w:tbl>"#,
            para(&format!("02{level:06}"), "")
        );
    }
    let xml = format!("{nested}{}", para("03000000", &run("After")));
    let bytes = Package::new(&xml).bytes();
    let content = export(&bytes, &options(RevisionView::Accepted));
    let mut pending: Vec<&Block> = body(&content).iter().collect();
    let mut deepest = None;
    while let Some(block) = pending.pop() {
        match &block.content {
            BlockKind::Table { table } => {
                pending.extend(
                    table
                        .rows
                        .iter()
                        .flat_map(|row| &row.cells)
                        .flat_map(|cell| &cell.blocks),
                );
            }
            BlockKind::ContentControl { blocks, .. } => pending.extend(blocks),
            _ if paragraph_like(block)
                && matches!(
                    &block.anchor,
                    Anchor::Paragraph { para_id, .. } if para_id == "01000000"
                ) =>
            {
                deepest = Some(block);
            }
            _ => {}
        }
    }
    assert_eq!(labels(deepest.expect("no paragraph 01000000")), ["Deepest"]);
    assert_eq!(labels(paragraph(&content, "03000000")), ["After"]);
}

#[test]
fn session_headings_match_the_export() {
    let bytes = fixture::principal_docx();
    let doc = open(&bytes);
    let content = doc
        .export_structured(&options(RevisionView::Accepted))
        .unwrap()
        .content;
    let exported: Vec<(String, docx_edit::structured::HeadingInfo)> = body(&content)
        .iter()
        .filter_map(|block| {
            let heading = match &block.content {
                BlockKind::Heading { heading, .. } => heading.clone(),
                BlockKind::ListItem {
                    heading: Some(heading),
                    ..
                } => heading.clone(),
                _ => return None,
            };
            let Anchor::Paragraph { para_id, .. } = &block.anchor else {
                return None;
            };
            Some((para_id.clone(), heading))
        })
        .collect();
    assert!(exported.len() >= 4);
    assert_eq!(doc.paragraph_headings("body").unwrap(), exported);
}

#[test]
fn projected_field_results_stay_inside_their_field_in_result_order() {
    let result = concat!(
        r#"<w:r><w:t xml:space="preserve">A </w:t></w:r>"#,
        r#"<w:hyperlink w:anchor="_Toc1"><w:r><w:t>B</w:t></w:r></w:hyperlink>"#,
        r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>"#,
        r#"<w:r><w:t xml:space="preserve"> C</w:t></w:r>"#
    );
    let xml = [
        para(
            "0F100001",
            &(r#"<w:hyperlink w:anchor="_Toc1"><w:r><w:t>X</w:t></w:r></w:hyperlink>"#.to_owned()
                + &complex_field(" TOC \\o ", result)),
        ),
        para("0F100002", &run("After")),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        open(&bytes)
            .export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        let owner = paragraph(&content, "0F100001");
        assert_eq!(
            labels(owner),
            ["X", "<field>"],
            "no result content escapes the field"
        );
        let anchor = field_anchor(owner);
        let results = field_results(owner);
        let [(_, CachedResult::Inline { inlines })] = results.as_slice() else {
            panic!("an inline cached result: {results:?}");
        };
        let order: Vec<(String, bool)> = inlines
            .iter()
            .map(|inline| (label(inline), inline.link.is_some()))
            .collect();
        assert_eq!(
            order,
            [
                ("A ".to_owned(), false),
                ("B".to_owned(), true),
                ("<field>".to_owned(), false),
                (" C".to_owned(), false),
            ]
        );
        assert!(inlines.iter().all(|inline| inline.anchor == anchor));
    }
}

#[test]
fn breaks_inside_inline_controls_stay_at_their_offsets() {
    let control = format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="clause"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>{}<w:r><w:br w:type="page"/></w:r>{}</w:sdtContent></w:sdt>"#,
        run("Alpha"),
        run("Beta")
    );
    let xml = [
        para("0F200001", &format!("{}{control}", run("Before "))),
        para("0F200002", ""),
    ]
    .concat();
    let bytes = Package::new(&xml).bytes();
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        open(&bytes)
            .export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        let children: Vec<String> = inlines(paragraph(&content, "0F200001"))
            .iter()
            .find_map(|inline| match &inline.content {
                InlineKind::ContentControl { inlines, .. } => {
                    Some(inlines.iter().map(label).collect())
                }
                _ => None,
            })
            .unwrap();
        assert_eq!(children, ["Alpha", "<Page>", "Beta"]);
    }
}

fn control_tree(inlines: &[Inline]) -> Vec<String> {
    inlines
        .iter()
        .map(|inline| match &inline.content {
            InlineKind::ContentControl { inlines, .. } => {
                format!("[{}]", control_tree(inlines).join(" "))
            }
            _ => label(inline),
        })
        .collect()
}

#[test]
fn breaks_inside_nested_inline_controls_stay_in_the_inner_control() {
    let control = |id: &str, content: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:id w:val="{id}"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
        )
    };
    let inner = control("9", &format!("{}{}{}", run("A"), page_break(), run("B")));
    let outer = control("8", &format!("{}{inner}{}", run("X"), run("Y")));
    let xml = [para("0F210001", &outer), para("0F210002", "")].concat();
    let bytes = Package::new(&xml).bytes();
    for content in [
        export(&bytes, &options(RevisionView::Accepted)),
        open(&bytes)
            .export_structured(&options(RevisionView::Accepted))
            .unwrap()
            .content,
    ] {
        assert_eq!(
            control_tree(inlines(paragraph(&content, "0F210001"))),
            ["[X [A <Page> B] Y]"]
        );
    }
}

#[test]
fn original_view_style_changes_that_alter_marks_become_placeholders() {
    let styles = format!(
        r#"<w:styles {}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Spaced"><w:name w:val="Spaced"/><w:pPr><w:spacing w:after="400"/></w:pPr></w:style></w:styles>"#,
        fixture::namespaces()
    );
    let changed = |id: &str, style: &str, previous: &str, text: &str| {
        format!(
            r#"<w:p w14:paraId="{id}"><w:pPr><w:pStyle w:val="{style}"/><w:pPrChange w:id="81" w:author="Ann"><w:pPr>{previous}</w:pPr></w:pPrChange></w:pPr>{}</w:p>"#,
            run(text)
        )
    };
    let normal = r#"<w:pStyle w:val="Normal"/>"#;
    let xml = [
        changed("0F300001", "Loud", normal, "Now loud"),
        changed("0F300002", "Spaced", normal, "Now spaced"),
        changed("0F300003", "Spaced", "", "No earlier properties"),
    ]
    .concat();
    let bytes = Package::new(&xml).styles(&styles).bytes();
    let original = export(&bytes, &options(RevisionView::Original));
    assert!(matches!(
        &body(&original)[0].content,
        BlockKind::Unsupported { element } if element == "w:p"
    ));
    let spaced = &body(&original)[1];
    assert_eq!(labels(spaced), ["Now spaced"]);
    let BlockKind::Paragraph { paragraph } = &spaced.content else {
        panic!("a paragraph");
    };
    assert_eq!(
        paragraph.style_id.as_deref(),
        Some("Normal"),
        "the original view reads the earlier style"
    );
    assert!(matches!(
        &body(&original)[2].content,
        BlockKind::Unsupported { element } if element == "w:p"
    ));
    let accepted = export(&bytes, &options(RevisionView::Accepted));
    assert!(matches!(
        inlines(&body(&accepted)[0])[0].marks.as_deref(),
        Some([FormattingMark::Bold])
    ));
}

#[test]
fn numbers_a_format_cannot_write_are_diagnosed() {
    let abstracts = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="2000000000"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#;
    let xml = numbered("0F400001", 1, 0, "Huge");
    let bytes = Package::new(&xml)
        .numbering(&numbering_part(
            abstracts,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#,
        ))
        .bytes();
    let content = export(&bytes, &options(RevisionView::Accepted));
    assert_eq!(markers(&content), [None]);
    assert!(content.diagnostics.iter().any(|diagnostic| {
        diagnostic.code == DiagnosticCode::UnsupportedNumbering
            && diagnostic.message.contains("2000000000")
    }));
}

#[test]
fn comments_in_cells_and_block_controls_are_anchored() {
    let commented = |id: u32, text: &str| {
        format!(
            r#"<w:commentRangeStart w:id="{id}"/>{}<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#,
            run(text)
        )
    };
    let xml = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl><w:sdt><w:sdtPr><w:id w:val="6"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
        para("0F600000", &commented(1, "Body")),
        para("0F600001", &commented(1, "Cell")),
        para("0F600002", &commented(2, "Controlled")),
        para("0F600003", &run("Tail"))
    );
    let comments = format!(
        r#"<w:comments {}>{}</w:comments>"#,
        fixture::namespaces(),
        [1, 2]
            .map(|id| format!(
                r#"<w:comment w:id="{id}" w:author="Ann">{}</w:comment>"#,
                para(&format!("0F60001{id}"), &run("Remark"))
            ))
            .concat()
    );
    let doc = open(
        &Package::new(&xml)
            .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
            .bytes(),
    );
    let spans = |id: &str| {
        doc.resolve_comment(id)
            .unwrap()
            .into_iter()
            .map(|anchor| (anchor.story, anchor.start, anchor.end))
            .collect::<Vec<_>>()
    };
    assert_eq!(
        spans("1"),
        [("body".to_owned(), 0, 4), ("body:t0:r0c0".to_owned(), 0, 4)]
    );
    assert_eq!(spans("2"), [("body:sdt0".to_owned(), 0, 10)]);
}

#[test]
fn shared_ids_leave_cell_and_comment_anchors_without_a_location() {
    let xml = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}{}</w:tc></w:tr></w:tbl>{}"#,
        para("0F500001", &run("One")),
        para("0F500002", &run("Two")),
        para(
            "0F500003",
            &format!(
                r#"<w:commentRangeStart w:id="5"/>{}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>"#,
                run("Noted")
            )
        )
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="5" w:author="Ann">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("0F500004", &run("Remark"))
    );
    let bytes = Package::new(&format!("{xml}{}", para("0F500005", &run("Tail"))))
        .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
        .bytes();
    let doc = open(&bytes);
    let rename = |story: &str, para_id: &str, to: &str| {
        assert_eq!(doc.paragraph_mark_position(para_id).unwrap().story, story);
        fixture::share_key(&doc, story, para_id, to);
    };
    rename("body:t0:r0c0", "0F500002", "0F500001");
    rename("body", "0F500005", "0F500003");
    let content = doc
        .export_structured(&with_stories(
            RevisionView::Accepted,
            &[StorySelection::Body, StorySelection::Comments],
        ))
        .unwrap()
        .content;
    let table = tables(&content)[0];
    assert!(matches!(
        table.rows[0].cells[0].anchor,
        Anchor::Table { .. }
    ));
    let comment = comment_metadata(&content);
    assert!(matches!(
        comment.anchors.as_slice(),
        [Anchor::Unlocated {
            reason: UnlocatedReason::DuplicateParagraphId,
            ..
        }]
    ));
    assert!(count(&content, DiagnosticCode::AmbiguousIdentity) >= 3);
}

#[test]
fn removing_a_materialized_unanchored_source_comment_removes_its_export() {
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("60000012", &run("Reply"))
    );
    let doc = open(
        &Package::new(&para("60000011", &run("Body")))
            .part("comments.xml", "rIdComments", COMMENTS, COMMENTS, &comments)
            .bytes(),
    );
    let options = with_stories(RevisionView::Accepted, &[StorySelection::Comments]);
    assert_eq!(
        comment_metadata(&doc.export_structured(&options).unwrap().content).id,
        "1"
    );
    doc.apply_raw_ops(
        "body",
        vec![RawOp::SetComment {
            id: "1".to_owned(),
            ranges: vec![(0, 1)],
            author: "Ann".to_owned(),
            date: String::new(),
            body: yrs::Any::Null,
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    doc.apply_raw_ops(
        "body",
        vec![RawOp::RemoveComment { id: "1".to_owned() }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    assert!(
        doc.export_structured(&options)
            .unwrap()
            .content
            .stories
            .is_empty()
    );
}

mod equations {
    use super::*;
    use docx_edit::{AnchorResolution, ParagraphAnchor, ParagraphRef};

    fn tag(name: &str, body: &str) -> String {
        format!("<m:{name}>{body}</m:{name}>")
    }

    fn prop(name: &str, value: &str) -> String {
        format!(r#"<m:{name} m:val="{value}"/>"#)
    }

    fn node(name: &str, props: &str, body: &str) -> String {
        let properties = if props.is_empty() {
            String::new()
        } else {
            tag(&format!("{name}Pr"), props)
        };
        tag(name, &(properties + body))
    }

    fn styled(text: &str, props: &str) -> String {
        let t = format!(r#"<m:t xml:space="preserve">{text}</m:t>"#);
        node("r", props, &t)
    }

    fn r(text: &str) -> String {
        styled(text, "")
    }

    fn om(content: &str) -> String {
        tag("oMath", content)
    }

    fn p(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    fn equation(content: &str) -> String {
        p(&om(content))
    }

    fn frac(num: &str, den: &str, kind: &str) -> String {
        let props = if kind.is_empty() {
            String::new()
        } else {
            prop("type", kind)
        };
        node("f", &props, &(tag("num", num) + &tag("den", den)))
    }

    fn e(content: &str) -> String {
        tag("e", content)
    }

    fn sup(base: &str, index: &str) -> String {
        tag("sSup", &(e(base) + &tag("sup", index)))
    }

    fn sub(base: &str, index: &str) -> String {
        tag("sSub", &(e(base) + &tag("sub", index)))
    }

    fn nary(chr: Option<&str>, low: &str, high: &str, operand: &str) -> String {
        node(
            "nary",
            &chr.map(|c| prop("chr", c)).unwrap_or_default(),
            &(tag("sub", low) + &tag("sup", high) + &e(operand)),
        )
    }

    fn d(content: &str, left: &str, right: &str) -> String {
        let props = prop("begChr", left) + &prop("endChr", right);
        node("d", &props, &e(content))
    }

    fn matrix(rows: &[&[&str]]) -> String {
        let mut body = String::new();
        for row in rows {
            let mut cells = String::new();
            for cell in *row {
                let content = if cell.is_empty() {
                    String::new()
                } else {
                    r(cell)
                };
                cells += &e(&content);
            }
            body += &tag("mr", &cells);
        }
        tag("m", &body)
    }

    fn table_xml(first: &str, second: &str, merged: bool) -> String {
        let cell = |text: &str, span: &str| {
            format!(r#"<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{span}</w:tcPr>{text}</w:tc>"#)
        };
        let row = if merged {
            cell(first, r#"<w:gridSpan w:val="2"/>"#)
        } else {
            cell(&p(&run("area")), "") + &cell(first, "")
        };
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{row}</w:tr><w:tr>{}{}</w:tr></w:tbl>"#,
            cell(&p(&run("a")), ""),
            cell(second, "")
        )
    }

    fn markdown(xml: &str, view: RevisionView) -> String {
        let result = export_docx_markdown(&Package::new(xml).bytes(), &options(view)).unwrap();
        assert!(!result.truncated);
        let mut text = result
            .markdown
            .replace("<!-- docx-story: body body -->", "");
        for entry in result.anchors {
            text = text.replace(&format!("<!-- {} -->", entry.marker), "");
        }
        text.trim().to_owned()
    }

    #[test]
    fn equations_in_markdown() {
        let x = r("x");
        let y = r("y");
        let one = r("1");
        let two = r("2");
        let half = frac(&one, &two, "");
        let root = node(
            "rad",
            &prop("degHide", "1"),
            &(tag("deg", "") + &e(&(sup(&r("b"), &two) + &r("-4ac")))),
        );
        let quad = r("x=") + &frac(&(r("-b±") + &root), &r("2a"), "");
        let indices = |lo: &str, hi: &str| tag("sub", lo) + &tag("sup", hi);
        let upright = |s: &str| styled(s, &prop("sty", "p"));
        let stack = frac(&r("n"), &r("k"), "noBar");
        let round = |value: &str| tag("d", &e(value));
        let array = |a: &str, b: &str| tag("eqArr", &(e(&r(a)) + &e(&r(b))));
        let acc = |s: &str, c: &str| node("acc", &prop("chr", c), &e(s));
        let low = |s: &str, l: &str| tag("limLow", &(e(s) + &tag("lim", l)));
        let upp = |s: &str, l: &str| tag("limUpp", &(e(s) + &tag("lim", l)));
        let func = |name: &str, arg: &str| tag("func", &(tag("fName", name) + &e(arg)));
        let display = |s: &str| tag("oMathPara", &om(s));
        let interval = node(
            "d",
            &(prop("begChr", "[") + &prop("sepChr", ",") + &prop("endChr", ")")),
            &(e(&r("0")) + &e(&one)),
        );
        let over = node(
            "groupChr",
            &(prop("chr", "⏞") + &prop("pos", "top")),
            &e(&y),
        );
        let tracked = format!(
            r#"{}<w:del w:id="91" w:author="A" w:date="2026-01-01T00:00:00Z">{two}</w:del><w:ins w:id="92" w:author="A" w:date="2026-01-01T00:00:00Z">{}</w:ins>"#,
            r("x+"),
            r("3")
        );
        let cases = [
            (
                "quadratic",
                equation(&quad),
                r"$x=\frac{-b\pm\sqrt{b^{2}-4ac}}{2a}$",
            ),
            (
                "sum",
                equation(&nary(Some("∑"), &r("i=1"), &r("n"), &sup(&r("i"), &two))),
                r"$\sum_{i=1}^{n}i^{2}$",
            ),
            (
                "matrix",
                equation(&(r("A=") + &round(&matrix(&[&["a", "b"], &["c", "d"]])))),
                r"$A=\begin{pmatrix}a & b\\ c & d\end{pmatrix}$",
            ),
            (
                "display",
                p(&display(&quad)),
                r"$$x=\frac{-b\pm\sqrt{b^{2}-4ac}}{2a}$$",
            ),
            (
                "display-two",
                p(&tag("oMathPara", &(om(&r("x=1")) + &om(&r("y=2"))))),
                r"$$\begin{gathered}x=1\\ y=2\end{gathered}$$",
            ),
            (
                "nested-fraction",
                equation(&frac(&half, &r("3"), "")),
                r"$\frac{\frac{1}{2}}{3}$",
            ),
            (
                "linear-fraction",
                equation(&frac(&r("a+b"), &r("c"), "lin")),
                "${a+b}/c$",
            ),
            ("binomial", equation(&round(&stack)), r"$\binom{n}{k}$"),
            ("stack", equation(&stack), r"${n\atop k}$"),
            (
                "root-degree",
                equation(&tag("rad", &(tag("deg", &r("3")) + &e(&r("125"))))),
                r"$\sqrt[3]{125}$",
            ),
            (
                "indices",
                equation(
                    &(tag("sSubSup", &(e(&x) + &indices(&r("i"), &two)))
                        + &r(",")
                        + &sub(&y, &r("t+1"))
                        + &r(",")
                        + &sup(&r("10"), &r("3"))),
                ),
                "$x_{i}^{2},y_{t+1},10^{3}$",
            ),
            (
                "prescript",
                equation(&tag(
                    "sPre",
                    &(indices(&r("6"), &r("14")) + &e(&upright("C"))),
                )),
                r"${}_{6}^{14}\mathrm{C}$",
            ),
            (
                "empty-index",
                equation(&tag("sSubSup", &(e(&x) + &indices("", &two)))),
                "$x^{2}$",
            ),
            (
                "integral",
                equation(&nary(None, &r("0"), &one, &r("x dx"))),
                r"$\int_{0}^{1}{x\ dx}$",
            ),
            (
                "product-union",
                equation(
                    &(nary(Some("∏"), &r("i"), "", &sub(&x, &r("i")))
                        + &nary(Some("⋃"), "", "", &r("A"))),
                ),
                r"$\prod_{i}x_{i}\bigcup A$",
            ),
            (
                "sum-scope",
                equation(
                    &(nary(Some("∑"), "", "", &r("x+1"))
                        + &r(",")
                        + &nary(Some("∑"), "", "", &x)
                        + &r("+1")),
                ),
                r"$\sum{x+1},\sum x+1$",
            ),
            (
                "brackets",
                equation(&(interval + &d(&x, "|", "|") + &d(&y, "⌊", "⌋") + &d(&r("z"), "{", "}"))),
                r"$[0,1)\lvert x\rvert\lfloor y\rfloor\{z\}$",
            ),
            (
                "tall-brackets",
                equation(&round(&frac(&r("a"), &r("b"), ""))),
                r"$\left(\frac{a}{b}\right)$",
            ),
            (
                "cases",
                equation(&(r("f(x)=") + &d(&array("1&amp;,x&gt;0", "0&amp;,x≤0"), "{", ""))),
                r"$f(x)=\begin{cases}1&,x>0\\ 0&,x\le 0\end{cases}$",
            ),
            (
                "aligned",
                equation(&array("x+y&amp;=5", "x&amp;=1")),
                r"$\begin{aligned}x+y&=5\\ x&=1\end{aligned}$",
            ),
            (
                "matrices",
                equation(
                    &(matrix(&[&["1", "2"]])
                        + &d(&matrix(&[&["a", ""]]), "[", "]")
                        + &d(&matrix(&[&["x"], &["y"]]), "|", "|")),
                ),
                r"$\begin{matrix}1 & 2\end{matrix}\begin{bmatrix}a & \end{bmatrix}\begin{vmatrix}x\\ y\end{vmatrix}$",
            ),
            (
                "accents",
                equation(
                    &(tag("acc", &e(&x))
                        + &acc(&x, "̇")
                        + &acc(&r("v"), "⃗")
                        + &acc(&r("n"), "̃")
                        + &tag("acc", &e(&r("ab")))),
                ),
                r"$\hat{x}\dot{x}\vec{v}\tilde{n}\widehat{ab}$",
            ),
            (
                "bars",
                equation(
                    &(node("bar", &prop("pos", "top"), &e(&r("x+y"))) + &tag("bar", &e(&r("z")))),
                ),
                r"$\overline{x+y}\underline{z}$",
            ),
            (
                "braces",
                equation(&(low(&tag("groupChr", &e(&r("x+x+x"))), &r("n")) + &upp(&over, &r("k")))),
                r"$\underbrace{x+x+x}_{n}\overbrace{y}^{k}$",
            ),
            (
                "limit",
                equation(
                    &(func(&low(&upright("lim"), &r("n→∞")), &sub(&r("a"), &r("n")))
                        + &func(&low(&upright("max"), &r("x∈S")), &x)),
                ),
                r"$\lim_{n\to\infty}a_{n}\max_{x\in S}x$",
            ),
            ("under-over", equation(&upp(&y, &two)), r"$\overset{2}{y}$"),
            (
                "functions",
                equation(
                    &(func(&upright("sin"), &x)
                        + &func(&upright("cos"), &round(&r("2x")))
                        + &func(&upright("sgn"), &x)),
                ),
                r"$\sin x\cos(2x)\operatorname{sgn}x$",
            ),
            (
                "boxed",
                equation(
                    &(tag("borderBox", &e(&r("a")))
                        + &node("phant", &prop("show", "0"), &e(&r("−")))
                        + &r("42")),
                ),
                r"$\boxed{a}\phantom{-}42$",
            ),
            (
                "text",
                equation(
                    &(r("v=")
                        + &frac(
                            &styled("distance in m", "<m:nor/>"),
                            &styled("time", "<m:nor/>"),
                            "",
                        )),
                ),
                r"$v=\frac{\text{distance in m}}{\text{time}}$",
            ),
            (
                "styles",
                equation(
                    &(r("ℝ")
                        + &styled("R", &prop("scr", "double-struck"))
                        + &styled("x", &prop("sty", "b"))
                        + &upright("d")),
                ),
                r"$\mathbb{R}\mathbb{R}\mathbf{x}\mathrm{d}$",
            ),
            (
                "symbols",
                equation(&r("αx≤β∞·Ω≠∂→∈×÷≈∀∃")),
                r"$\alpha x\le\beta\infty\cdot\Omega\ne\partial\to\in\times\div\approx\forall\exists$",
            ),
            ("italic-letters", equation(&r("𝑥+𝑦")), "$x+y$"),
            (
                "special",
                equation(&r("5%_#{a}\\b&lt;c|d*e$")),
                r"$$5\%\text{\_}\#\{a\}\backslash b< c\mid d\ast e\${}$$",
            ),
            (
                "price",
                p(&(run("so ") + &om(&r("cost=$500+x")))),
                r"so $$cost=\$500+x$$",
            ),
            (
                "power-of-function",
                equation(
                    &(func(&sup(&upright("sin"), &two), &x)
                        + &r("+")
                        + &func(&sub(&upright("log"), &two), &y)),
                ),
                r"$\sin^{2}x+\log_{2}y$",
            ),
            (
                "dollar",
                p(&(run("The price is $5 when ")
                    + &om(&(sup(&x, &two) + &r("=4")))
                    + &run(", or $6"))),
                r"The price is \$5 when $x^{2}=4$, or \$6",
            ),
            ("dollar-alone", p(&run("Pay $5 or $6")), "Pay $5 or $6"),
            (
                "adjacent",
                p(&(run("Add 2") + &om(&half) + &run(" cups"))),
                r"Add 2 $\frac{1}{2}$ cups",
            ),
            (
                "neighbours",
                p(&(run("a ")
                    + &om(&x)
                    + &om(&y)
                    + &run("th costs $")
                    + &om(&r("z"))
                    + &run(", (ok)"))),
                r"a $x$ $y$ th costs \$ $z$, (ok)",
            ),
            (
                "table",
                table_xml(
                    &p(&(run("$ and ") + &om(&d(&x, "|", "|")))),
                    &p(&display(&half)),
                    false,
                ),
                "| area | \\$ and $\\lvert x\\rvert$ |\n| --- | --- |\n| a | $$\\frac{1}{2}$$ |",
            ),
            (
                "table-merged",
                table_xml(
                    &equation(&(round(&matrix(&[&["a", "b"]])) + &r("a&lt;b"))),
                    &p(&run("b")),
                    true,
                ),
                r"<p>$\begin{pmatrix}a &amp; b\end{pmatrix}a&lt; b$</p>",
            ),
            (
                "heading",
                p(&(r#"<w:pPr><w:outlineLvl w:val="0"/></w:pPr>"#.to_owned()
                    + &run("Energy ")
                    + &om(&(r("E=m") + &sup(&r("c"), &two))))),
                "# Energy $E=mc^{2}$",
            ),
            ("tracked", equation(&tracked), "$x+3$"),
            (
                "line-break",
                equation(&(r("a=b") + "<m:r><w:br/></m:r>" + &r("+c"))),
                r"$\begin{gathered}a=b\\ +c\end{gathered}$",
            ),
            (
                "empty",
                p(&(run("a") + &om("") + &run("b"))),
                "a<!-- docx-unsupported: m:oMath -->b",
            ),
            (
                "unknown",
                equation(&(r("a") + &tag("future", &e(&r("b"))) + &r("c"))),
                "$abc$",
            ),
        ];
        for (name, xml, expected) in cases {
            let actual = markdown(&xml, RevisionView::Accepted);
            if name == "table-merged" {
                assert!(actual.contains(expected), "{name}: {actual}");
            } else {
                assert_eq!(actual, expected, "{name}");
            }
        }
        assert_eq!(
            markdown(&equation(&tracked), RevisionView::Original),
            "$x+2$"
        );
        assert_eq!(markdown(&equation(&tracked), RevisionView::Markup), "$x+3$");
    }

    #[test]
    fn the_structured_export_holds_the_source_and_the_letters_of_an_equation() {
        let xml = p(&(om(&frac(&r("a"), &r("b"), "")) + &om("") + &tag("oMathPara", &om(&r("c")))));
        let content = export(
            &Package::new(&xml).bytes(),
            &options(RevisionView::Accepted),
        );
        let BlockKind::Paragraph { paragraph } = &body(&content)[0].content else {
            panic!("expected the paragraph of the equation");
        };
        let expected = [
            (r"\frac{a}{b}", "ab", false),
            ("", "", false),
            ("c", "c", true),
        ];
        assert_eq!(paragraph.inlines.len(), expected.len());
        for (inline, (latex, text, display)) in paragraph.inlines.iter().zip(expected) {
            let json = serde_json::to_value(inline).unwrap();
            assert_eq!(json["kind"], "equation");
            assert_eq!(json["latex"], latex);
            assert_eq!(json["text"], text);
            assert_eq!(json["display"], display);
        }
        assert_eq!(count(&content, DiagnosticCode::UnsupportedContent), 0);
    }

    #[test]
    fn an_equation_a_revision_removes_whole_shows_nothing_of_it() {
        for (kind, hidden, shown) in [
            ("del", RevisionView::Accepted, RevisionView::Original),
            ("ins", RevisionView::Original, RevisionView::Accepted),
        ] {
            let gone = format!(
                r#"<w:{kind} w:id="93" w:author="A" w:date="2026-01-01T00:00:00Z">{}</w:{kind}>"#,
                r("x+1")
            );
            let xml = p(&(run("a") + &om(&gone) + &run("b")));
            assert_eq!(
                markdown(&xml, hidden),
                "a<!-- docx-unsupported: m:oMath -->b"
            );
            assert_eq!(markdown(&xml, shown), "a $x+1$ b");
            let content = export(&Package::new(&xml).bytes(), &options(hidden));
            assert_eq!(count(&content, DiagnosticCode::UnsupportedContent), 0);
            let json = serde_json::to_string(&content).unwrap();
            assert!(json.contains(r#""kind":"equation","latex":"","text":"","display":false"#));
        }
    }

    #[test]
    fn an_equation_never_reads_as_a_link() {
        let xml = equation(&(r("[x](javascript:alert(1))") + &styled("![a](b)", "<m:nor/>")));
        assert_eq!(
            markdown(&xml, RevisionView::Accepted),
            r"$[x]{}(javascript:alert(1))\text{![a]{}(b)}$"
        );
    }

    #[test]
    fn equation_paragraph_anchor_survives_an_earlier_edit() {
        let xml = para("19000001", &run("Before")) + &para("19000002", &om(&sup(&r("x"), &r("2"))));
        let doc = open(&Package::new(&xml).bytes());
        let opts = options(RevisionView::Accepted);
        let before = doc.export_markdown(&opts).unwrap().content;
        assert!(before.markdown.contains("$x^{2}$"));
        let Anchor::Paragraph { story, para_id } = before.anchors[1].anchor.clone() else {
            panic!("expected equation paragraph");
        };
        let anchor = ParagraphAnchor::Session {
            session_id: doc.session_id(),
            story: story.clone(),
            para_id: para_id.clone(),
        };
        doc.apply_raw_ops(
            "body",
            vec![RawOp::Insert {
                index: 0,
                text: "Earlier ".to_owned(),
                attrs: Default::default(),
            }],
            &EditCtx::local("", ""),
        )
        .unwrap();
        assert_eq!(
            doc.resolve_paragraph_anchor(&anchor),
            AnchorResolution::Found(ParagraphRef::Session { story, para_id })
        );
        let after = doc.export_markdown(&opts).unwrap().content;
        assert_eq!(before.anchors[1], after.anchors[1]);
        assert!(after.markdown.contains("Earlier Before"));
        assert!(after.markdown.contains("$x^{2}$"));
    }

    #[test]
    fn equation_text_is_inert_in_both_table_formats_and_paragraphs() {
        let hostile = "&lt;/script&gt;--&gt;$`|\u{2028}&amp;";
        let line = p(&(run("$2") + &om(&r(hostile)) + &run("x")));
        let expected = r"\$2 $$< /script>-->\$\grave{}\mid\&$$ x";
        assert_eq!(markdown(&line, RevisionView::Accepted), expected);
        for merged in [false, true] {
            let xml = table_xml(&line, &p(&run("$3")), merged);
            let actual = markdown(&xml, RevisionView::Accepted);
            let wanted = if merged {
                expected
                    .replace('&', "&amp;")
                    .replace('<', "&lt;")
                    .replace('>', "&gt;")
                    .replacen(r"\$", "&#36;", 1)
            } else {
                expected.to_owned()
            };
            assert!(actual.contains(&wanted), "{actual}");
            assert!(actual.contains("$3") && !actual.contains(r"\$3"));
            assert!(!actual.contains("</script>"));
        }
    }

    #[test]
    fn a_byte_limit_inside_math_drops_the_entire_block() {
        let xml = p(&run("Kept")) + &equation(&r(&"α".repeat(512)));
        let content = export(
            &Package::new(&xml).bytes(),
            &options(RevisionView::Accepted),
        );
        let full = render_docx_markdown(&content, &MarkdownOptions::default()).unwrap();
        assert!(
            full.markdown
                .contains(&format!("${}$", r"\alpha".repeat(512)))
        );
        let limited = render_docx_markdown(
            &content,
            &MarkdownOptions {
                max_bytes: Some(1024),
                ..Default::default()
            },
        )
        .unwrap();
        assert!(limited.truncated);
        assert_eq!(limited.anchors, full.anchors[..1]);
        assert!(limited.markdown.ends_with("Kept\n"));
    }

    #[test]
    fn math_past_the_depth_limit_keeps_its_letters_and_its_warning() {
        let xml = p(&unreadable());
        let content = export(
            &Package::new(&xml).bytes(),
            &options(RevisionView::Accepted),
        );
        assert_eq!(count(&content, DiagnosticCode::UnsupportedContent), 1);
        let json = serde_json::to_value(&inlines(&body(&content)[0])[0]).unwrap();
        assert_eq!(json["kind"], "equation");
        assert!(json["latex"].is_null());
        assert_eq!(json["text"], "x_$");
        assert_eq!(
            markdown(&xml, RevisionView::Accepted),
            r"<!-- docx-unsupported: m:oMath -->x\_$"
        );
    }

    fn unreadable() -> String {
        om(&format!(
            "{}{}{}",
            "<m:box><m:e>".repeat(32),
            r("x_$"),
            "</m:e></m:box>".repeat(32)
        ))
    }

    #[test]
    fn a_text_box_with_only_an_equation_is_quoted() {
        let square = om(&sup(&r("x"), &r("2")));
        for (content, quote) in [
            (square.clone(), "> $x^{2}$"),
            (tag("oMathPara", &square), "> $$x^{2}$$"),
            (run("$3 ") + &square, r"> \$3 $x^{2}$"),
            (unreadable(), r"> x\_$"),
        ] {
            let xml = p(&(run("$5") + &box_run(1, &p(&content))));
            assert_eq!(
                markdown(&xml, RevisionView::Accepted),
                format!("$5\n\n{quote}")
            );
            let cell = table_xml(&xml, &p(&run("b")), false);
            let quote = quote.trim_start_matches("> ").replace(r"\$", "&#36;");
            let html = format!(
                "<p>$5</p><blockquote><p>{}</p></blockquote>",
                quote.replace(r"\_", "_")
            );
            let actual = markdown(&cell, RevisionView::Accepted);
            assert!(actual.contains(&html), "{actual}");
        }
        let blank = box_markdown(&p(&box_run(1, &p("<m:oMath/>"))));
        assert_box_marker(&blank, "wps:txbx");
        assert!(!blank.markdown.contains("\n>"));
        let readable = box_markdown(&p(&box_run(1, &p(&square))));
        assert!(
            readable
                .diagnostics
                .iter()
                .all(|note| note.code != DiagnosticCode::UnsupportedContent)
        );
    }

    #[test]
    fn an_equation_keeps_its_distance_from_symbol_font_letters() {
        let symbol = |font: &str, code: &str| {
            format!(r#"<w:r><w:sym w:font="{font}" w:char="{code}"/></w:r>"#)
        };
        let alpha = symbol("Symbol", "F061");
        let tick = symbol("Wingdings", "F0FE");
        let x = om(&r("x"));
        for (xml, expected) in [
            (
                run("$5 ") + &alpha + &x + &alpha,
                "\\$5 \u{3b1} $x$ \u{3b1}",
            ),
            (tick.clone() + &x + &tick, "\u{2611}$x$\u{2611}"),
        ] {
            assert_eq!(markdown(&p(&xml), RevisionView::Accepted), expected);
            let quoted = p(&box_run(1, &p(&xml)));
            assert_eq!(
                markdown(&quoted, RevisionView::Accepted),
                format!("> {expected}")
            );
        }
    }

    #[test]
    fn a_heading_or_a_list_item_can_hold_only_an_equation() {
        let square = om(&sup(&r("x"), &r("2")));
        let heading = format!(r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{square}</w:p>"#);
        assert_eq!(markdown(&heading, RevisionView::Accepted), "# $x^{2}$");
        assert_eq!(
            markdown(&p(&box_run(1, &heading)), RevisionView::Accepted),
            "> # $x^{2}$"
        );
        let cell = markdown(
            &table_xml(&heading, &p(&run("b")), false),
            RevisionView::Accepted,
        );
        assert!(cell.contains("<h1>$x^{2}$</h1>"), "{cell}");

        let quote = box_run(1, &p(&square));
        let item = numbered("0E830001", 1, 0, "").replace("</w:p>", &(square + &quote + "</w:p>"));
        assert_eq!(
            markdown(&item, RevisionView::Accepted),
            "- $x^{2}$\n  > $x^{2}$"
        );
        assert_eq!(
            markdown(&p(&box_run(2, &item)), RevisionView::Accepted),
            "> - $x^{2}$\n>   > $x^{2}$"
        );
    }

    #[test]
    fn a_note_holds_the_equation_in_its_box() {
        let square = om(&sup(&r("x"), &r("2")));
        let boxed = box_run(1, &p(&square));
        for (content, expected) in [
            (boxed.clone(), "> $x^{2}$\n"),
            (square.clone() + &boxed, "$x^{2}$\n\n    > $x^{2}$\n"),
        ] {
            let markdown = note_markdown("footnote", &p(&content));
            assert!(
                markdown.ends_with(&format!("\n[^fn-1]: {expected}")),
                "{markdown}"
            );
        }
    }

    #[test]
    fn an_equation_in_a_text_box_fits_or_stops_with_its_owner() {
        let long = om(&r(&"\u{3b1}".repeat(512)));
        let xml = p(&run("Kept")) + &p(&(run("Owner") + &box_run(1, &p(&long))));
        let bytes = Package::new(&xml).bytes();
        let limited = |max_bytes| {
            let options = ExportOptions {
                max_bytes: Some(max_bytes),
                ..options(RevisionView::Accepted)
            };
            export_docx_markdown(&bytes, &options).unwrap()
        };
        let whole = limited(65_536);
        let quote = format!("Owner\n\n> ${}$\n", r"\alpha".repeat(512));
        assert!(!whole.truncated && whole.markdown.ends_with(&quote));
        let cut = limited(1_024);
        assert!(cut.truncated && cut.markdown.ends_with("Kept\n"));
        assert_eq!(cut.anchors, whole.anchors[..1]);
    }
}
