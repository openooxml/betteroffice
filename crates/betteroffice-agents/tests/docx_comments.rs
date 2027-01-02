use betteroffice_agents::docx::{Anchor, CommentPlace, List};
use betteroffice_agents::{
    CommentOptions, CommentThread, DocxAgentDocument, GrepOptions, open_docx,
};
use serde_json::{Value, json};

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml""#;
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn start(id: u32) -> String {
    format!(r#"<w:commentRangeStart w:id="{id}"/>"#)
}

fn end(id: u32) -> String {
    format!(r#"<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#)
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn line(id: u32, content: &[String]) -> String {
    format!(
        r#"<w:p w14:paraId="1B0000{id:02}">{}</w:p>"#,
        content.concat()
    )
}

fn comment(id: u32, author: &str, lines: &[&str]) -> String {
    let lines = lines
        .iter()
        .enumerate()
        .map(|(at, text)| format!(r#"<w:p w14:paraId="1C{id:03}{at:03}">{}</w:p>"#, run(text)));
    let lines: String = lines.collect();
    format!(
        r#"<w:comment w:id="{id}" w:author="{author}" w:date="2026-01-{:02}T09:00:00Z" w:initials="X">{lines}</w:comment>"#,
        id + 1
    )
}

fn document() -> Vec<u8> {
    let gone = r#"<w:del w:id="90" w:author="Cleo" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">not </w:delText></w:r></w:del>"#;
    let new = r#"<w:ins w:id="91" w:author="Cleo" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">again </w:t></w:r></w:ins>"#;
    let cell = |content: &str| {
        format!(r#"<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{content}</w:tc>"#)
    };
    let body = [
        line(1, &[run("Revenue 😀 did "), gone.into(), new.into(), start(0), run("rise by 4 percent"), end(0), run(".")]),
        line(2, &[run("Costs "), start(3), run("stayed")]),
        line(3, &[run("flat all"), end(3), run(" year.")]),
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>"#,
            cell(&line(4, &[run("Rent")])),
            cell(&line(5, &[start(4), run("1,200"), end(4)])),
        ),
        line(6, &[run("A point"), start(5), end(5), run(" here.")]),
        line(7, &[start(6), run("All of it."), end(6), r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#.into()]),
    ]
    .concat();
    let comments = [
        comment(6, "Ben Ode", &["Last in the text, first in the file."]),
        comment(0, "Ann Lee", &["Is this 4?", "Or 5?"]),
        comment(1, "Ben Ode", &["It is 5."]),
        comment(2, "Ann Lee", &["Thanks."]),
        comment(3, "Ben Ode", &["Over two lines."]),
        comment(4, "Ann Lee", &["Check the rent."]),
        comment(5, "Ann Lee", &["Between two words."]),
        comment(7, "Cleo", &["In a note."]),
    ]
    .concat();
    let extended = [
        extended(0, 1, None, 0),
        extended(1, 0, Some("1C000001"), 0),
        extended(2, 0, Some("1C001000"), 0),
        extended(3, 0, None, 1),
    ]
    .concat();
    let notes = line(8, &[start(7), run("Source: the bank."), end(7)]);
    package(&body, &comments, &extended, &notes)
}

fn extended(id: u32, last: u32, parent: Option<&str>, done: u32) -> String {
    let parent = parent.map_or(String::new(), |id| format!(r#" w15:paraIdParent="{id}""#));
    format!(r#"<w15:commentEx w15:paraId="1C{id:03}{last:03}"{parent} w15:done="{done}"/>"#)
}

fn package(body: &str, comments: &str, extended: &str, note: &str) -> Vec<u8> {
    let notes = format!(r#"<w:footnote w:id="2">{note}</w:footnote>"#);
    let kind = |part: &str, kind: &str| {
        format!(
            r#"<Override PartName="/word/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
        )
    };
    let kinds = [
        kind("document", "document.main"),
        kind("comments", "comments"),
        kind("commentsExtended", "commentsExtended"),
        kind("footnotes", "footnotes"),
    ]
    .concat();
    let rels = |links: &[(&str, &str)]| {
        let links = links.iter().enumerate().map(|(at, (kind, target))| {
            format!(r#"<Relationship Id="r{at}" Type="{kind}" Target="{target}"/>"#)
        });
        let links: String = links.collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
        )
    };
    let own = |kind: &str| format!("{RELS}/{kind}");
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{kinds}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            rels(&[(&own("officeDocument"), "word/document.xml")]),
        ),
        (
            "word/_rels/document.xml.rels",
            rels(&[
                (&own("comments"), "comments.xml"),
                (
                    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
                    "commentsExtended.xml",
                ),
                (&own("footnotes"), "footnotes.xml"),
            ]),
        ),
        (
            "word/document.xml",
            format!("<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>"),
        ),
        (
            "word/comments.xml",
            format!("<w:comments {W}>{comments}</w:comments>"),
        ),
        (
            "word/commentsExtended.xml",
            format!("<w15:commentsEx {W}>{extended}</w15:commentsEx>"),
        ),
        (
            "word/footnotes.xml",
            format!("<w:footnotes {W}>{notes}</w:footnotes>"),
        ),
    ];
    let parts = parts.map(|(name, xml)| (name.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

type Thread = CommentThread<CommentPlace>;

fn all(document: &DocxAgentDocument) -> Vec<Thread> {
    let list = document.comments(&CommentOptions::default()).unwrap();
    assert_eq!((list.total, list.next_offset), (list.threads.len(), None));
    list.threads
}

fn quotes(threads: &[Thread]) -> Vec<(&str, &str)> {
    threads
        .iter()
        .map(|thread| (thread.text.as_str(), thread.place.quote.as_str()))
        .collect()
}

fn place(document: &DocxAgentDocument, words: &str) -> Anchor {
    let options = GrepOptions {
        query: words.to_owned(),
        ..Default::default()
    };
    let mut found = document.grep(&options).unwrap().matches;
    assert_eq!(found.len(), 1, "{words}");
    found.remove(0).anchor
}

const EXPECTED: [(&str, &str); 6] = [
    ("Is this 4?\nOr 5?", "rise by 4 percent"),
    ("Over two lines.", "stayed\nflat all"),
    ("Last in the text, first in the file.", "All of it."),
    ("Check the rent.", "1,200"),
    ("In a note.", "Source: the bank."),
    ("Between two words.", ""),
];

#[test]
fn a_comment_is_read_with_the_words_it_is_on() {
    let document = open_docx(&document()).unwrap();
    let threads = all(&document);
    assert_eq!(quotes(&threads), EXPECTED);
    let first = &threads[0];
    assert_eq!(
        (first.id.as_str(), first.author.as_str(), first.resolved),
        ("0", "Ann Lee", false)
    );
    assert_eq!(first.date.as_deref(), Some("2026-01-01T09:00:00Z"));
    let replies: Vec<_> = first
        .replies
        .iter()
        .map(|r| (r.author.as_str(), r.text.as_str()))
        .collect();
    assert_eq!(replies, [("Ben Ode", "It is 5."), ("Ann Lee", "Thanks.")]);
    assert!(threads[1].resolved && !threads[2].resolved);
    // The anchor is the one a search finds, so an edit takes it.
    let on = [
        (0, "rise by 4 percent"),
        (2, "All of it."),
        (3, "1,200"),
        (4, "Source: the bank."),
    ];
    for (at, words) in on {
        assert_eq!(
            threads[at].place.anchor,
            Some(place(&document, words)),
            "{words}"
        );
    }
    assert!(threads[5].place.anchor.is_none());
}

/// A line whose end somebody deleted with changes tracked, so it reads as one with the next.
#[test]
fn the_list_has_every_comment_as_its_thread_has_it() {
    let document = open_docx(&document()).unwrap();
    let options = serde_json::from_value(json!({ "story": "comments", "limit": 100 })).unwrap();
    let List::Comments(page) = document.list(&options).unwrap() else {
        panic!("not the comments");
    };
    let listed = |id: &str| page.items.iter().find(|one| one.id == id).unwrap();
    let mut seen = 0;
    for thread in all(&document) {
        let one = listed(&thread.id);
        assert_eq!((&one.author, &one.text), (&thread.author, &thread.text));
        assert_eq!(
            (Some(&one.date), one.done),
            (thread.date.as_ref(), thread.resolved)
        );
        assert_eq!(one.parent_id, None);
        for reply in &thread.replies {
            let one = listed(&reply.id);
            assert_eq!((&one.author, &one.text), (&reply.author, &reply.text));
            assert_eq!(Some(&one.date), reply.date.as_ref());
            assert!(one.parent_id.is_some());
        }
        seen += 1 + thread.replies.len();
    }
    assert_eq!((seen, page.items.len(), page.total), (8, 8, 8));
    let places = ["0", "1", "3", "4", "5"].map(|id| listed(id).anchor.as_deref());
    let on_text = [
        Some("1B000001"),
        None,
        Some("1B000002"),
        Some("1B000005"),
        None,
    ];
    assert_eq!(places, on_text);
}

fn joined(id: u32, content: &[String]) -> String {
    let mark = r#"<w:pPr><w:rPr><w:del w:id="92" w:author="Cleo" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>"#;
    line(id, &[&[mark.to_owned()][..], content].concat())
}

#[test]
fn a_comment_is_on_its_words_where_a_deleted_line_end_joins_two_lines() {
    let gone = r#"<w:del w:id="93" w:author="Cleo" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>xyz</w:delText></w:r></w:del>"#;
    let body = [
        joined(1, &[start(0), run("one"), end(0), gone.into(), run(" 😀 ")]),
        joined(2, &[run("and "), start(1), run("two")]),
        line(
            3,
            &[
                run(" or"),
                end(1),
                run(" more, "),
                start(2),
                run("three"),
                end(2),
            ],
        ),
        line(
            4,
            &[
                run("A line "),
                start(3),
                gone.into(),
                end(3),
                run("of its own."),
            ],
        ),
        joined(5, &[run("Before "), start(4), gone.into()]),
        line(6, &[gone.into(), end(4), run("after.")]),
    ]
    .concat();
    let comments: String = (0..5)
        .map(|id| comment(id, "Ann Lee", &[&format!("C{id}")]))
        .collect();
    let note = line(8, &[run("Source: the bank.")]);
    let document = open_docx(&package(&body, &comments, "", &note)).unwrap();
    let threads = all(&document);
    assert_eq!(
        quotes(&threads),
        [
            ("C0", "one"),
            ("C1", "two or"),
            ("C2", "three"),
            ("C4", ""),
            ("C3", "")
        ]
    );
    for (at, words) in [(0, "one"), (1, "two or"), (2, "three")] {
        assert_eq!(
            threads[at].place.anchor,
            Some(place(&document, words)),
            "{words}"
        );
    }
    // The words of these are deleted, in one the end of a line too, so nothing is left to stand on.
    assert!(threads[3].place.anchor.is_none() && threads[4].place.anchor.is_none());
}

#[test]
fn a_place_that_cannot_be_read_costs_only_itself() {
    let row = |mark: &str, id: u32, content: &[String]| {
        format!(
            r#"<w:tr>{mark}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr>"#,
            line(id, content)
        )
    };
    let new =
        r#"<w:trPr><w:ins w:id="94" w:author="Cleo" w:date="2026-01-01T00:00:00Z"/></w:trPr>"#;
    let body = [
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{}{}</w:tbl>"#,
            row("", 1, &[run("Rent")]),
            row(new, 2, &[run("Garage, "), start(0), run("new"), end(0)]),
        ),
        line(3, &[start(1), run("Total"), end(1)]),
    ]
    .concat();
    let comments = comment(0, "Ann Lee", &["Since when?"]) + &comment(1, "Ben Ode", &["Sum it."]);
    let note = line(8, &[run("Source: the bank.")]);
    let document = open_docx(&package(&body, &comments, "", &note)).unwrap();
    let threads = all(&document);
    assert_eq!(
        quotes(&threads),
        [("Sum it.", "Total"), ("Since when?", "new")]
    );
    assert_eq!(threads[0].place.anchor, Some(place(&document, "Total")));
    assert_eq!(threads[1].place.anchor, None);
}

#[test]
fn a_file_saved_again_has_the_same_comments() {
    let document = open_docx(&document()).unwrap();
    let saved = open_docx(&document.export(None).unwrap()).unwrap();
    assert_eq!(all(&saved), all(&document));
}

#[test]
fn threads_are_chosen_and_paged() {
    let document = open_docx(&document()).unwrap();
    let ask = |options: Value| {
        let list = document
            .comments(&serde_json::from_value(options).unwrap())
            .unwrap();
        let texts: Vec<_> = list.threads.into_iter().map(|thread| thread.text).collect();
        (texts, list.total, list.next_offset)
    };
    assert_eq!(ask(json!({ "resolved": true })).0, ["Over two lines."]);
    assert_eq!(ask(json!({ "author": "Ann Lee" })).1, 3);
    let page = ask(json!({ "author": "Ann Lee", "offset": 1, "limit": 1 }));
    assert_eq!(page, (vec!["Check the rent.".to_owned()], 3, Some(2)));
}
