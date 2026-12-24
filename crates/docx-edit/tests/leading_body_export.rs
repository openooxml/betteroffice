//! An export that stops inside the body parses only the blocks up to there. It has to say what
//! the export of the whole parsed package says.

use docx_edit::structured::{
    ExportOptions, MarkdownOptions, RevisionView, StorySelection, export_docx_markdown,
    export_docx_structured, export_package_markdown, export_package_structured,
};
use docx_parse::{ParseLimits, S9ParseOptions, parse_docx_s9_wire_parts_with_limits};

const PARAGRAPHS: usize = 64;
const PLACES: [usize; 5] = [2, 18, 27, 41, 61];
const LIMITS: [u32; 5] = [1, 10, 26, 45, 10_000];
const DATE: &str = r#"w:author="Ann" w:date="2024-01-01T00:00:00Z""#;

fn run(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

fn field_part(kind: &str) -> String {
    format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#)
}

fn table(rows: usize, row_properties: &str) -> String {
    let row = format!(
        "<w:tr>{row_properties}<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p>{}</w:p></w:tc></w:tr>",
        run("cell")
    );
    format!(
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{}</w:tbl>",
        row.repeat(rows)
    )
}

/// What stands before paragraph `at` in a document of the case, and inside it.
fn piece(case: &str, at: usize) -> (String, String) {
    let paragraph = |content: String| format!("<w:p>{content}</w:p>");
    match case {
        "sections" => {
            let kind = ["continuous", "oddPage", "evenPage", "nextPage"][at % 4];
            let section = format!(
                r#"<w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:type w:val="{kind}"/><w:pgSz w:w="{}" w:h="15840"/></w:sectPr></w:pPr>"#,
                10_000 + at
            );
            (paragraph(section + &run("ends a section")), String::new())
        }
        "notes" => (
            String::new(),
            r#"<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="7"/></w:r>"#
                .to_owned(),
        ),
        "numbering" => {
            let item = |level: usize| {
                paragraph(format!(
                    r#"<w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr></w:pPr>{}"#,
                    run("item")
                ))
            };
            ([item(0), item(1), item(0)].concat(), String::new())
        }
        "bookmarks" => (
            format!(
                r#"<w:bookmarkStart w:id="{at}" w:name="outer{at}"/>{}<w:bookmarkEnd w:id="{at}"/>"#,
                [run("one"), run("two"), run("three")].map(paragraph).concat()
            ),
            format!(
                r#"<w:bookmarkStart w:id="{}" w:name="inner{at}"/><w:hyperlink w:anchor="outer61">{}</w:hyperlink><w:bookmarkEnd w:id="{}"/>"#,
                at + 100,
                run("link"),
                at + 100
            ),
        ),
        "fields" => (
            [
                paragraph(
                    [
                        field_part("begin"),
                        "<w:r><w:instrText> TOC </w:instrText></w:r>".to_owned(),
                        field_part("separate"),
                        run("first"),
                    ]
                    .concat(),
                ),
                paragraph(run("second")),
                table(2, ""),
                paragraph(run("last") + &field_part("end")),
            ]
            .concat(),
            r#"<w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#.to_owned(),
        ),
        "comments" => {
            let id = PLACES.iter().position(|place| *place == at).unwrap();
            (
                [
                    paragraph(format!(r#"<w:commentRangeStart w:id="{id}"/>{}"#, run("from"))),
                    paragraph(run("over")),
                    paragraph(format!(
                        r#"{}<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#,
                        run("to")
                    )),
                ]
                .concat(),
                String::new(),
            )
        }
        "unknown elements" => (
            String::new(),
            format!("<w:zzz{at}>{}</w:zzz{at}>", run("kept")),
        ),
        "repeated ids" => (
            format!(r#"<w:p w14:paraId="0000AAAA">{}</w:p>"#, run("same id")),
            String::new(),
        ),
        "revisions" => {
            let mark = |kind: &str| {
                format!(
                    r#"<w:p><w:pPr><w:rPr><w:{kind} w:id="{at}" {DATE}/></w:rPr></w:pPr>{}</w:p>"#,
                    run("marked")
                )
            };
            (
                [mark("ins"), mark("del"), mark("ins")].concat(),
                format!(
                    r#"<w:ins w:id="5{at}" {DATE}>{}</w:ins><w:del w:id="6{at}" {DATE}><w:r><w:delText>old</w:delText></w:r></w:del>"#,
                    run("new")
                ),
            )
        }
        "moves" => {
            let (new, old) = if at == PLACES[4] {
                ("moveTo", "moveFrom")
            } else {
                ("ins", "del")
            };
            (
                String::new(),
                format!(
                    r#"<w:{new} w:id="0" {DATE}>{}</w:{new}><w:{old} w:id="0" {DATE}><w:r><w:delText>old</w:delText></w:r></w:{old}>"#,
                    run("new")
                ),
            )
        }
        "removed tables" => (
            table(2, &format!(r#"<w:trPr><w:del w:id="{at}" {DATE}/></w:trPr>"#)).repeat(12),
            String::new(),
        ),
        "controls" => (
            format!(
                r#"<w:sdt><w:sdtPr><w:id w:val="{at}"/><w:tag w:val="outer"/></w:sdtPr><w:sdtContent>{}{}</w:sdtContent></w:sdt><w:customXml w:element="x">{}</w:customXml>"#,
                paragraph(run("inside")),
                table(1, ""),
                paragraph(run("wrapped"))
            ),
            r#"<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>"#
                .to_owned(),
        ),
        "breaks" => (
            String::new(),
            r#"<w:r><w:br w:type="page"/></w:r><w:r><w:br w:type="page"/></w:r><w:ins w:id="8" w:author="Ann"><w:sdt><w:sdtContent><w:r><w:br w:type="page"/></w:r></w:sdtContent></w:sdt></w:ins>"#
                .to_owned(),
        ),
        "raw blocks" => (
            r#"<x:block xmlns:x="urn:x"><x:item/></x:block>"#.to_owned(),
            String::new(),
        ),
        "hidden text" => (
            paragraph("<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r>".to_owned()),
            String::new(),
        ),
        _ => (String::new(), String::new()),
    }
}

fn document(cases: &[&str], after: &str) -> Vec<u8> {
    let mut body = String::new();
    for index in 0..PARAGRAPHS {
        let mut inside = String::new();
        if PLACES.contains(&index) {
            for case in cases {
                let (before, within) = piece(case, index);
                body += &before;
                inside += &within;
            }
        }
        body += &format!(
            r#"<w:p w14:paraId="{:08X}">{}{inside}</w:p>"#,
            index + 1,
            run(&format!("paragraph {index}"))
        );
    }
    package(&(body + after))
}

fn package(body: &str) -> Vec<u8> {
    let word = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
    let part = |root: &str, content: &str| format!("<w:{root} {word}>{content}</w:{root}>");
    let note = |id: usize, kind: &str| {
        format!(
            r#"<w:footnote w:id="{id}"{kind}><w:p w14:paraId="0000AAAA">{}</w:p></w:footnote>"#,
            run("note")
        )
    };
    let comments: String = (0..PLACES.len())
        .map(|id| {
            format!(
                r#"<w:comment w:id="{id}" {DATE}><w:p>{}</w:p></w:comment>"#,
                run("remark")
            )
        })
        .collect();
    let levels: String = (0..2)
        .map(|level| {
            format!(
                r#"<w:lvl w:ilvl="{level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%{}."/></w:lvl>"#,
                level + 1
            )
        })
        .collect();
    let kinds = [
        ("rIdHeader", "header", "header1.xml"),
        ("rIdNotes", "footnotes", "footnotes.xml"),
        ("rIdComments", "comments", "comments.xml"),
        ("rIdNumbering", "numbering", "numbering.xml"),
    ];
    let relationships: String = kinds
        .iter()
        .map(|(id, kind, target)| {
            format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#
            )
        })
        .collect();
    let packaged = |content: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{content}</Relationships>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
                .to_owned(),
        ),
        (
            "_rels/.rels",
            packaged(
                r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>"#,
            ),
        ),
        ("word/_rels/document.xml.rels", packaged(&relationships)),
        (
            "word/document.xml",
            part(
                "document",
                &format!(
                    r#"<w:body>{body}<w:sectPr><w:type w:val="evenPage"/></w:sectPr></w:body>"#
                ),
            ),
        ),
        ("word/header1.xml", part("hdr", &format!("<w:p>{}</w:p>", run("header")))),
        (
            "word/footnotes.xml",
            part(
                "footnotes",
                &[note(0, r#" w:type="separator""#), note(1, "")].concat(),
            ),
        ),
        ("word/comments.xml", part("comments", &comments)),
        (
            "word/numbering.xml",
            part(
                "numbering",
                &format!(
                    r#"<w:abstractNum w:abstractNumId="0">{levels}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#
                ),
            ),
        ),
    ]
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Whether the export of `bytes` stopped inside its first story.
fn assert_export_matches(name: &str, bytes: &[u8], options: &ExportOptions) -> bool {
    let whole = || {
        parse_docx_s9_wire_parts_with_limits(
            bytes,
            S9ParseOptions::default(),
            &ParseLimits::default(),
        )
        .unwrap()
    };
    let (envelope, parts) = whole();
    let expected = export_package_structured(envelope, &parts, options).unwrap();
    let actual = export_docx_structured(bytes, options).unwrap();
    assert_eq!(actual, expected, "{name} {options:?}");
    let (envelope, parts) = whole();
    let expected =
        export_package_markdown(envelope, &parts, options, &MarkdownOptions::default()).unwrap();
    let markdown = export_docx_markdown(bytes, options).unwrap();
    assert_eq!(markdown, expected, "{name} {options:?}");
    actual.truncated && actual.stories.len() == 1
}

/// How many of the exports of `bytes` stopped inside the body.
fn assert_exports_match(name: &str, bytes: &[u8]) -> usize {
    let mut stopped = 0;
    for view in [
        RevisionView::Accepted,
        RevisionView::Original,
        RevisionView::Markup,
    ] {
        for max_blocks in LIMITS {
            for stories in [
                vec![StorySelection::Body],
                vec![
                    StorySelection::Body,
                    StorySelection::Headers,
                    StorySelection::Footnotes,
                    StorySelection::Comments,
                ],
            ] {
                let options = ExportOptions {
                    max_blocks: Some(max_blocks),
                    stories: Some(stories),
                    ..ExportOptions::new(view)
                };
                stopped += usize::from(assert_export_matches(name, bytes, &options));
            }
        }
    }
    stopped
}

const CASES: [&str; 16] = [
    "plain",
    "sections",
    "notes",
    "numbering",
    "bookmarks",
    "fields",
    "comments",
    "unknown elements",
    "repeated ids",
    "revisions",
    "moves",
    "removed tables",
    "controls",
    "breaks",
    "raw blocks",
    "hidden text",
];

#[test]
fn an_export_that_stops_in_the_body_says_what_the_whole_document_says() {
    for case in CASES {
        assert!(
            assert_exports_match(case, &document(&[case], "")) > 0,
            "{case}"
        );
    }
    // A move after the limit makes an export read the whole body.
    let others: Vec<_> = CASES.into_iter().filter(|case| *case != "moves").collect();
    assert!(assert_exports_match("all other cases", &document(&others, "")) > 0);
}

#[test]
fn content_too_large_to_seed_does_not_matter_after_the_limit() {
    let filler = "x".repeat(docx_edit::OPAQUE_SEED_BUDGET_BYTES as usize + 1);
    let large = format!("<w:p><w:r><w:object>{filler}</w:object></w:r></w:p>");
    let control = format!(
        "<w:sdt><w:sdtContent><w:p>{}</w:p></w:sdtContent></w:sdt>",
        run("in")
    );
    let controls = control.repeat(40) + "<w:p/>";
    for (after, max_blocks) in [(large.clone(), 40), (controls + &large, 80)] {
        let bytes = document(&["plain"], &after);
        let options = |max_blocks| ExportOptions {
            max_blocks: Some(max_blocks),
            ..ExportOptions::new(RevisionView::Accepted)
        };
        let (limited, all) = (options(max_blocks), options(10_000));
        assert!(export_docx_structured(&bytes, &limited).unwrap().truncated);
        assert!(export_docx_markdown(&bytes, &limited).unwrap().truncated);
        export_docx_structured(&bytes, &all).unwrap_err();
        export_docx_markdown(&bytes, &all).unwrap_err();
    }
}

#[test]
fn comments_of_a_body_near_the_size_that_locates_them_export_the_same() {
    let mut unlocated = 0;
    for size in (0..8).map(|step| (1 << 20) + 60_000 + step * 3_000) {
        let after = format!("<w:p>{}</w:p>", run(&"x".repeat(size)));
        let bytes = document(&["comments", "unknown elements"], &after);
        for max_bytes in [20_000, 8_388_608] {
            let options = ExportOptions {
                max_blocks: Some(10),
                max_bytes: Some(max_bytes),
                stories: Some(vec![StorySelection::Body, StorySelection::Comments]),
                ..ExportOptions::new(RevisionView::Accepted)
            };
            assert_export_matches("comments", &bytes, &options);
            let content = export_docx_structured(&bytes, &options).unwrap();
            unlocated += usize::from(
                content
                    .diagnostics
                    .iter()
                    .any(|note| note.message.contains("too large to read within maxBytes")),
            );
        }
    }
    assert!((1..8).contains(&unlocated), "{unlocated}");
}

#[test]
fn a_comment_or_a_move_after_the_limit_counts() {
    let deleted = format!(
        r#"<w:p>{}<w:del w:id="1" {DATE}><w:r><w:delText>{}</w:delText></w:r></w:del></w:p>{}<w:p><w:commentRangeStart w:id="0"/>{}<w:commentRangeEnd w:id="0"/></w:p>"#,
        run("visible"),
        "x".repeat(1_126_800),
        "<w:p/>".repeat(16),
        run("remark")
    );
    let cell = |merge: &str, content: &str| {
        format!("<w:tc><w:tcPr>{merge}</w:tcPr><w:p>{content}</w:p></w:tc>")
    };
    let change = |kind: &str| format!(r#"<w:{kind} w:id="1" {DATE}>{}</w:{kind}>"#, run("changed"));
    let merged = format!(
        "<w:p>{}</w:p>{}<w:tbl><w:tr>{}{}</w:tr><w:tr>{}{}</w:tr></w:tbl><w:p/>",
        change("ins"),
        "<w:p/>".repeat(16),
        cell(r#"<w:vMerge w:val="restart"/>"#, ""),
        cell("", ""),
        cell("<w:vMerge/>", &change("moveTo")),
        cell("", ""),
    );
    let all = [StorySelection::Body, StorySelection::Comments];
    for (body, view) in [
        (deleted, RevisionView::Accepted),
        (merged, RevisionView::Markup),
    ] {
        for stories in [all[..1].to_vec(), all.to_vec()] {
            let options = ExportOptions {
                max_blocks: Some(1),
                max_bytes: Some(20_000),
                stories: Some(stories),
                include_formatting: Some(false),
                ..ExportOptions::new(view)
            };
            assert_export_matches("fixed", &package(&body), &options);
        }
    }
}

#[test]
fn a_body_that_raw_markup_or_a_table_ends_exports_the_same() {
    let raw = r#"<x:block xmlns:x="urn:x"/>"#.to_owned();
    let removed = format!(r#"<w:trPr><w:del w:id="1" {DATE}/></w:trPr>"#);
    for after in [
        r#"<w:bookmarkEnd w:id="900"/>"#.to_owned(),
        raw.clone(),
        table(2, ""),
        table(2, "") + r#"<w:bookmarkEnd w:id="900"/>"#,
        raw.clone() + "<w:tbl/>",
        raw + &table(2, &removed),
    ] {
        for cases in [&["plain"][..], &["raw blocks", "bookmarks"]] {
            assert_exports_match(&after, &document(cases, &after));
        }
    }
}
