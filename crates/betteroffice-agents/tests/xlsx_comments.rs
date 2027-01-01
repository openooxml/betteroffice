use betteroffice_agents::xlsx::CommentPlace;
use betteroffice_agents::{CommentOptions, CommentThread, XlsxAgentWorkbook, open_xlsx};
use serde_json::{Value, json};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const THREADS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const THREADED: &str = "http://schemas.microsoft.com/office/2017/10/relationships";

fn thread(cell: &str, id: u32, person: u32, day: u32, more: &str, text: &str) -> String {
    format!(
        r#"<threadedComment ref="{cell}" dT="2026-01-{day:02}T09:00:00.00" personId="{{P{person}}}" id="{{T{id}}}"{more}><text>{text}</text></threadedComment>"#
    )
}

fn note(cell: &str, author: u32, text: &str) -> String {
    format!(
        r#"<comment ref="{cell}" authorId="{author}" shapeId="0"><text>{text}</text></comment>"#
    )
}

fn workbook() -> Vec<u8> {
    let rels = |links: &[(&str, &str)]| {
        let links = links.iter().enumerate().map(|(at, (kind, target))| {
            let kind = if kind.starts_with("http") {
                (*kind).to_owned()
            } else {
                format!("{RELS}/{kind}")
            };
            format!(r#"<Relationship Id="r{at}" Type="{kind}" Target="{target}"/>"#)
        });
        let links: String = links.collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
        )
    };
    let text = |cell: &str, text: &str| {
        format!(r#"<c r="{cell}" t="inlineStr"><is><t>{text}</t></is></c>"#)
    };
    let sheet = |rows: String| {
        format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)
    };
    let budget = sheet(format!(
        r#"<row r="1">{}{}</row><row r="2">{}<c r="B2"><v>1200</v></c></row><row r="3">{}<c r="B3"><v>300</v></c></row>"#,
        text("A1", "Item"),
        text("B1", "Amount"),
        text("A2", "Rent"),
        text("A3", "Power"),
    ));
    let plan = sheet(format!(r#"<row r="1">{}</row>"#, text("A1", "Next year")));
    let threads = |all: &[String]| {
        format!(
            r#"<ThreadedComments xmlns="{THREADS}">{}</ThreadedComments>"#,
            all.concat()
        )
    };
    let notes = |all: &[String]| {
        format!(
            r#"<comments xmlns="{MAIN}"><authors><author>Ann Lee</author><author>tc={{T1}}</author></authors><commentList>{}</commentList></comments>"#,
            all.concat()
        )
    };
    let kind = |part: &str, kind: &str| {
        format!(r#"<Override PartName="/xl/{part}.xml" ContentType="application/{kind}+xml"/>"#)
    };
    let own = "vnd.openxmlformats-officedocument.spreadsheetml";
    let kinds = [
        kind("workbook", &format!("{own}.sheet.main")),
        kind("worksheets/sheet1", &format!("{own}.worksheet")),
        kind("worksheets/sheet2", &format!("{own}.worksheet")),
        kind("comments1", &format!("{own}.comments")),
        kind(
            "threadedComments/threadedComment1",
            "vnd.ms-excel.threadedcomments",
        ),
        kind(
            "threadedComments/threadedComment2",
            "vnd.ms-excel.threadedcomments",
        ),
        kind("persons/person", "vnd.ms-excel.person"),
    ]
    .concat();
    let threaded = format!("{THREADED}/threadedComment");
    let person = format!("{THREADED}/person");
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{kinds}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            rels(&[("officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Budget" sheetId="1" r:id="r0"/><sheet name="Plan" sheetId="2" r:id="r1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels(&[
                ("worksheet", "worksheets/sheet1.xml"),
                ("worksheet", "worksheets/sheet2.xml"),
                (&person, "persons/person.xml"),
            ]),
        ),
        ("xl/worksheets/sheet1.xml", budget),
        ("xl/worksheets/sheet2.xml", plan),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels(&[
                (&threaded, "../threadedComments/threadedComment1.xml"),
                ("comments", "../comments1.xml"),
            ]),
        ),
        (
            "xl/worksheets/_rels/sheet2.xml.rels",
            rels(&[(&threaded, "../threadedComments/threadedComment2.xml")]),
        ),
        (
            "xl/persons/person.xml",
            format!(
                r#"<personList xmlns="{THREADS}"><person displayName="Ann Lee" id="{{P1}}" userId="ann" providerId="None"/><person displayName="Ben Ode" id="{{P2}}" userId="ben" providerId="None"/></personList>"#
            ),
        ),
        (
            "xl/threadedComments/threadedComment1.xml",
            threads(&[
                thread("B3", 3, 2, 3, r#" done="1""#, "Checked."),
                thread("B2", 1, 1, 1, "", "Too high?"),
                thread(
                    "B2",
                    2,
                    2,
                    2,
                    r#" parentId="{T1}""#,
                    "It is the new flat &amp; garage.",
                ),
            ]),
        ),
        // The same ID on another sheet is another thread.
        (
            "xl/threadedComments/threadedComment2.xml",
            threads(&[thread("A1", 1, 2, 4, "", "Which one?")]),
        ),
        (
            "xl/comments1.xml",
            notes(&[
                note("B2", 1, "<t>[Threaded comment] Too high?</t>"),
                note(
                    "A3",
                    0,
                    r#"<r><rPr><b/></rPr><t xml:space="preserve">Ann Lee: </t></r><r><t>ask the supplier</t></r>"#,
                ),
            ]),
        ),
    ];
    let parts = parts.map(|(name, xml)| (name.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

type Thread = CommentThread<CommentPlace>;

fn all(book: &XlsxAgentWorkbook) -> Vec<Thread> {
    let list = book.comments(&CommentOptions::default()).unwrap();
    assert_eq!((list.total, list.next_offset), (list.threads.len(), None));
    list.threads
}

fn seen(threads: &[Thread]) -> Vec<(&str, &str, &str, &str)> {
    let rows = threads.iter().map(|thread| {
        let (anchor, quote) = (&thread.place.anchor, &thread.place.quote);
        (
            anchor.sheet.as_str(),
            anchor.range.as_str(),
            quote.as_str(),
            thread.text.as_str(),
        )
    });
    rows.collect()
}

#[test]
fn comments_and_notes_are_read_with_their_cells() {
    let book = open_xlsx(&workbook()).unwrap();
    let threads = all(&book);
    assert_eq!(
        seen(&threads),
        [
            ("sheet:0", "B2", "1200", "Too high?"),
            ("sheet:0", "A3", "Power", "Ann Lee: ask the supplier"),
            ("sheet:0", "B3", "300", "Checked."),
            ("sheet:1", "A1", "Next year", "Which one?"),
        ]
    );
    let first = &threads[0];
    assert_eq!(
        (first.author.as_str(), first.resolved, first.place.note),
        ("Ann Lee", false, false)
    );
    assert_eq!(first.date.as_deref(), Some("2026-01-01T09:00:00.00"));
    let replies: Vec<_> = first
        .replies
        .iter()
        .map(|r| (r.author.as_str(), r.text.as_str()))
        .collect();
    assert_eq!(replies, [("Ben Ode", "It is the new flat & garage.")]);
    assert!(threads[1].place.note && threads[1].author == "Ann Lee" && threads[1].date.is_none());
    assert!(threads[2].resolved && threads[3].replies.is_empty());
}

#[test]
fn a_comment_moves_with_its_cell_and_one_of_the_agent_is_read_too() {
    let mut book = open_xlsx(&workbook()).unwrap();
    assert_eq!(all(&book).len(), 4);
    let request = json!({ "author": "Cleo", "edits": [{ "sheet": "Budget", "cell": "A2", "input": "Rent, new flat" }] });
    let id = book
        .propose_cells(serde_json::from_value(request).unwrap())
        .unwrap()
        .id;
    book.accept_attributed(&id, "2026-02-01T09:00:00Z").unwrap();
    let target = json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A2:A3" } });
    apply(
        &mut book,
        json!({ "op": "insertRows", "target": target, "position": "above" }),
    );
    let threads = all(&book);
    let places: Vec<_> = seen(&threads)
        .into_iter()
        .map(|(_, cell, quote, _)| (cell, quote))
        .collect();
    assert_eq!(
        places,
        [
            ("A4", "Rent, new flat"),
            ("B4", "1200"),
            ("A5", "Power"),
            ("B5", "300"),
            ("A1", "Next year")
        ]
    );
    assert_eq!(threads[0].author, "Cleo");
    let saved = open_xlsx(&book.export(None).unwrap()).unwrap();
    assert_eq!(seen(&all(&saved)), seen(&threads));
}

fn apply(book: &mut XlsxAgentWorkbook, step: Value) {
    use betteroffice_xlsx::{EditRequest, EditSource};
    let engine = book.workbook_mut();
    let request = EditRequest {
        expect_version: engine.version(),
        source: EditSource::Agent,
        history: Default::default(),
        calculation: Default::default(),
        steps: vec![serde_json::from_value(step).unwrap()],
    };
    engine.apply_edits(&request).unwrap().unwrap();
}

#[test]
fn threads_are_chosen_and_paged() {
    let book = open_xlsx(&workbook()).unwrap();
    let ask = |options: Value| {
        let list = book
            .comments(&serde_json::from_value(options).unwrap())
            .unwrap();
        let texts: Vec<_> = list.threads.into_iter().map(|thread| thread.text).collect();
        (texts, list.total, list.next_offset)
    };
    assert_eq!(ask(json!({ "resolved": true })).0, ["Checked."]);
    assert_eq!(
        ask(json!({ "author": "Ben Ode" })).0,
        ["Checked.", "Which one?"]
    );
    assert_eq!(
        ask(json!({ "offset": 1, "limit": 1 })),
        (vec!["Ann Lee: ask the supplier".to_owned()], 4, Some(2))
    );
}
