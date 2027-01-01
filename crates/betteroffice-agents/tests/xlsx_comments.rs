use betteroffice_agents::xlsx::CommentPlace;
use betteroffice_agents::{
    CommentBy, CommentOptions, CommentThread, DocumentToolError, XlsxAgentWorkbook, open_xlsx,
};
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

fn cleo() -> CommentBy {
    CommentBy {
        author: "Cleo".into(),
        date: "2026-02-01T10:00:00+01:00".into(),
    }
}

fn parts(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    ooxml_opc::unzip_parts(bytes).unwrap()
}

/// The threads after the workbook was written and opened again, which have to be those before.
fn after_saving(book: &XlsxAgentWorkbook) -> Vec<Thread> {
    let threads = all(book);
    assert_eq!(
        all(&open_xlsx(&book.export(None).unwrap()).unwrap()),
        threads
    );
    threads
}

#[test]
fn a_reply_joins_its_thread_and_a_thread_is_resolved_and_opened() {
    let mut book = open_xlsx(&workbook()).unwrap();
    let before = parts(&book.export(None).unwrap());
    let reply = book
        .reply_comment("{T2}", "Agreed & <done>.\nThank you.", &cleo())
        .unwrap();
    book.resolve_comment("{T2}", true, &cleo()).unwrap();
    book.resolve_comment("{T3}", false, &cleo()).unwrap();
    let threads = after_saving(&book);
    let first = &threads[0];
    assert_eq!((first.replies.len(), first.resolved), (2, true));
    let last = &first.replies[1];
    assert_eq!(
        (last.id.as_str(), last.author.as_str()),
        (reply.as_str(), "Cleo")
    );
    assert_eq!(
        (last.text.as_str(), last.date.as_deref()),
        ("Agreed & <done>.\nThank you.", Some("2026-02-01T09:00:00"))
    );
    assert!(!threads[2].resolved);
    let changed: Vec<_> = (parts(&book.export(None).unwrap()).into_iter())
        .filter(|part| !before.contains(part))
        .map(|(name, _)| name)
        .collect();
    assert_eq!(
        changed,
        [
            "xl/persons/person.xml",
            "xl/threadedComments/threadedComment1.xml"
        ]
    );
    book.resolve_comment(&reply, false, &cleo()).unwrap();
    assert!(!after_saving(&book)[0].resolved);
}

#[test]
fn a_person_of_the_workbook_is_not_listed_twice() {
    let people = "xl/persons/person.xml";
    let held = |bytes: &[u8], name: &str| {
        let part = parts(bytes).into_iter().find(|(part, _)| part == name);
        String::from_utf8(part.unwrap().1).unwrap()
    };
    let bytes = changed(&workbook(), people, |xml| {
        assert_eq!(xml.matches("Ann Lee").count(), 1);
        xml.replace("Ann Lee", "Ann &amp; Lee").into_bytes()
    });
    let ann = CommentBy {
        author: "Ann & Lee".into(),
        ..cleo()
    };
    let mut book = open_xlsx(&bytes).unwrap();
    book.reply_comment("{T2}", "Agreed.", &ann).unwrap();
    accept(&mut book, &[("B1", "1")]);
    let saved = book.export(None).unwrap();
    assert_eq!(held(&saved, people), held(&bytes, people));
    let by = |name: &str, text: &str| {
        let xml = held(&saved, name);
        let (before, _) = xml.split_once(text).unwrap();
        let (_, id) = before.rsplit_once("personId=\"").unwrap();
        id.split('"').next().unwrap().to_owned()
    };
    assert_eq!(by(FIRST, "Agreed."), "{P1}");
    assert_eq!(
        by("xl/threadedComments/threadedComment2.xml", "Added "),
        "{P2}"
    );

    // One account of that name, and two.
    let account = |user: &str| format!(r#"userId="S::{user}@example.com::1" providerId="AD""#);
    let one = changed(&bytes, people, |xml| {
        let own = r#"userId="ann" providerId="None""#;
        assert_eq!(xml.matches(own).count(), 1);
        xml.replace(own, &account("ann")).into_bytes()
    });
    let two = changed(&one, people, |xml| {
        let own = r#"displayName="Ben Ode" id="{P2}" userId="ben" providerId="None""#;
        assert_eq!(xml.matches(own).count(), 1);
        let other = format!(
            r#"displayName="Ann &amp; Lee" id="{{P2}}" {}"#,
            account("other")
        );
        xml.replace(own, &other).into_bytes()
    });
    // And one that has the ID this crate makes from the name.
    let mut book = open_xlsx(&workbook()).unwrap();
    book.reply_comment("{T2}", "Agreed.", &cleo()).unwrap();
    let saved = held(&book.export(None).unwrap(), people);
    let (_, cleo_id) = saved.split_once(r#"displayName="Cleo" id=""#).unwrap();
    // As an account, and as somebody with another name.
    for (bytes, name) in [(&one, "Cleo"), (&workbook(), "Cleopatra")] {
        let own = changed(bytes, people, |xml| {
            let xml = xml.replace("Ann &amp; Lee", name).replace("Ann Lee", name);
            xml.replace("{P1}", &cleo_id[..38]).into_bytes()
        });
        let mut book = open_xlsx(&own).unwrap();
        for text in ["First.", "Second."] {
            book.reply_comment("{T2}", text, &cleo()).unwrap();
        }
        let bytes = book.export(None).unwrap();
        let listed = held(&bytes, people);
        assert_eq!(listed.matches("<person ").count(), 3, "{listed}");
        let (_, id) = listed.rsplit_once(r#"displayName="Cleo" id=""#).unwrap();
        assert_ne!(id[..38], cleo_id[..38]);
        let xml = held(&bytes, FIRST);
        for text in ["First.", "Second."] {
            let (before, _) = xml.split_once(text).unwrap();
            let (_, by) = before.rsplit_once("personId=\"").unwrap();
            assert_eq!(by[..38], id[..38], "{xml}");
        }
    }
    for bytes in [one, two] {
        let mut book = open_xlsx(&bytes).unwrap();
        book.reply_comment("{T2}", "Agreed.", &ann).unwrap();
        let xml = held(&book.export(None).unwrap(), FIRST);
        let (before, _) = xml.split_once("Agreed.").unwrap();
        let (_, id) = before.rsplit_once("personId=\"").unwrap();
        assert!(!id.starts_with("{P1}") && !id.starts_with("{P2}"), "{xml}");
    }

    book.reply_comment("{T2}", "Me too.", &cleo()).unwrap();
    book.reply_comment("{T2}", "And again.", &cleo()).unwrap();
    let saved = held(&book.export(None).unwrap(), people);
    assert_eq!(
        (
            saved.matches("<person ").count(),
            saved.matches("\"Cleo\" id=").count()
        ),
        (3, 1)
    );
}

#[test]
fn an_answer_goes_where_its_thread_goes() {
    use betteroffice_xlsx::{CalculationOptions, CellRange, CellRef, SheetId};
    let mut book = open_xlsx(&workbook()).unwrap();
    let reply = book.reply_comment("{T2}", "Agreed.", &cleo()).unwrap();
    book.resolve_comment("{T2}", true, &cleo()).unwrap();
    let answered = all(&book);
    let target = json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A2" } });
    apply(
        &mut book,
        json!({ "op": "insertRows", "target": target, "position": "above" }),
    );
    let threads = after_saving(&book);
    assert_eq!(
        (threads[0].place.anchor.range.as_str(), threads[0].resolved),
        ("B3", true)
    );
    assert_eq!(threads[0].replies[1].id, reply);
    let engine = book.workbook_mut();
    let (from, to) = (CellRef::new(1, 0), CellRef::new(2, 1));
    let moved = engine.move_range(
        SheetId(0),
        CellRange::new(from, to),
        CellRef::new(8, 0),
        CalculationOptions::default(),
    );
    assert!(moved.is_err());
    let threads = after_saving(&book);
    let first = threads
        .iter()
        .find(|thread| thread.text == "Too high?")
        .unwrap();
    assert_eq!(
        (first.place.quote.as_str(), &first.replies),
        ("1200", &answered[0].replies)
    );
    let target =
        json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": first.place.anchor.range } });
    apply(&mut book, json!({ "op": "deleteRows", "target": target }));
    assert!(
        after_saving(&book)
            .iter()
            .all(|thread| thread.text != "Too high?")
    );
    book.workbook_mut()
        .undo(CalculationOptions::default())
        .unwrap();
    assert!(
        after_saving(&book)
            .iter()
            .any(|thread| thread.replies == answered[0].replies)
    );
}

#[test]
fn what_is_no_comment_or_no_answer_is_refused() {
    let mut book = open_xlsx(&workbook()).unwrap();
    let (before, by) = (all(&book), cleo());
    let code = |refused: Result<String, DocumentToolError>| refused.unwrap_err().code;
    assert_eq!(
        code(book.reply_comment("{T9}", "a", &by)),
        "UNKNOWN_COMMENT"
    );
    assert_eq!(
        code(book.reply_comment(&before[1].id, "a", &by)),
        "UNSUPPORTED"
    );
    let refused = book.resolve_comment(&before[1].id, true, &by);
    assert_eq!(refused.unwrap_err().code, "UNSUPPORTED");
    for text in ["", " \n", "a\u{1}"] {
        assert_eq!(
            code(book.reply_comment("{T2}", text, &by)),
            "INVALID_ARGUMENT"
        );
    }
    let now = by.date.as_str();
    for (author, date) in [("", now), ("Cl\u{92}eo", now), ("Cleo", "yesterday")] {
        let by = CommentBy {
            author: author.into(),
            date: date.into(),
        };
        assert_eq!(
            code(book.reply_comment("{T2}", "a", &by)),
            "INVALID_ARGUMENT"
        );
    }
    assert_eq!(all(&book), before);
}

/// The workbook with the part `name` changed.
fn changed(bytes: &[u8], name: &str, change: impl Fn(String) -> Vec<u8>) -> Vec<u8> {
    let parts = parts(bytes)
        .into_iter()
        .map(|(part, held)| match part == name {
            true => (part, change(String::from_utf8(held).unwrap())),
            false => (part, held),
        });
    ooxml_opc::rezip_parts(&parts.collect::<Vec<_>>()).unwrap()
}

const FIRST: &str = "xl/threadedComments/threadedComment1.xml";

#[test]
fn an_id_two_sheets_have_names_no_thread() {
    let mut book = open_xlsx(&workbook()).unwrap();
    let before = all(&book);
    assert_eq!(before[0].id, before[3].id);
    for refused in [
        book.reply_comment("{T1}", "To whom?", &cleo()).unwrap_err(),
        book.resolve_comment("{T1}", true, &cleo()).unwrap_err(),
    ] {
        assert_eq!(refused.code, "AMBIGUOUS_COMMENT");
        assert!(
            refused.message.contains("Budget!B2 and Plan!A1"),
            "{refused:?}"
        );
    }
    assert_eq!(all(&book), before);
}

#[test]
fn of_two_threads_on_a_cell_the_named_one_is_answered() {
    let second = thread("B2", 7, 2, 5, "", "And this?");
    let bytes = changed(&workbook(), FIRST, |xml| {
        let (held, end) = xml.rsplit_once("</").unwrap();
        format!("{held}{second}</{end}").into_bytes()
    });
    let mut book = open_xlsx(&bytes).unwrap();
    book.reply_comment("{T2}", "To the first.", &cleo())
        .unwrap();
    book.reply_comment("{T7}", "To the second.", &cleo())
        .unwrap();
    book.resolve_comment("{T7}", true, &cleo()).unwrap();
    let threads = after_saving(&book);
    let told = |text: &str| {
        let thread = threads.iter().find(|thread| thread.text == text).unwrap();
        (thread.replies.last().unwrap().text.clone(), thread.resolved)
    };
    assert_eq!(told("Too high?"), ("To the first.".into(), false));
    assert_eq!(told("And this?"), ("To the second.".into(), true));
}

#[test]
fn an_answer_to_one_of_two_threads_with_the_same_id_is_refused() {
    let bytes = changed(&workbook(), FIRST, |xml| {
        let (held, end) = xml.rsplit_once("</").unwrap();
        let again = thread("A2", 3, 1, 6, "", "The same ID.");
        let reply = thread("A2", 9, 1, 7, r#" parentId="{T3}""#, "To whom?");
        format!("{held}{again}{reply}</{end}").into_bytes()
    });
    let mut book = open_xlsx(&bytes).unwrap();
    let before = all(&book);
    for id in ["{T3}", "{T9}"] {
        let refused = book.reply_comment(id, "a", &cleo()).unwrap_err();
        assert_eq!(refused.code, "AMBIGUOUS_COMMENT");
        assert!(refused.message.contains("{T3}"), "{refused:?}");
    }
    // Nobody answered in it, so the file is written, and a change is told in it too.
    assert_eq!(after_saving(&book), before);
    accept_on(&mut book, "Budget", &[("C1", "1")]);
    assert_eq!(after_saving(&book).len(), before.len() + 1);
}

#[test]
fn a_thread_that_gets_a_second_one_with_its_id_is_not_written() {
    let bytes = changed(&workbook(), FIRST, |xml| {
        let (held, end) = xml.rsplit_once("</").unwrap();
        let again = thread("A2", 3, 1, 6, "", "The same ID.");
        format!("{held}{again}</{end}").into_bytes()
    });
    let mut book = open_xlsx(&bytes).unwrap();
    let target = json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A2" } });
    apply(&mut book, json!({ "op": "deleteRows", "target": target }));
    book.resolve_comment("{T3}", false, &cleo()).unwrap();
    assert!(after_saving(&book).iter().all(|thread| !thread.resolved));
    book.workbook_mut().undo(Default::default()).unwrap();
    let refused = book.export(None).unwrap_err();
    assert_eq!(refused.code, "AMBIGUOUS_COMMENT");
    assert!(
        refused.message.contains("Budget!B3 and Budget!A2"),
        "{refused:?}"
    );
    book.workbook_mut().redo(Default::default()).unwrap();
    assert!(after_saving(&book).iter().all(|thread| !thread.resolved));
}

#[test]
fn an_answer_to_an_answer_is_in_the_thread_and_one_without_it_takes_none() {
    let bytes = changed(&workbook(), FIRST, |xml| {
        let (held, end) = xml.rsplit_once("</").unwrap();
        let deep = thread("B2", 5, 1, 6, r#" parentId="{T2}""#, "Which flat?");
        let lost = thread("A2", 6, 1, 7, r#" parentId="{T8}""#, "Lost.");
        format!("{held}{deep}{lost}</{end}").into_bytes()
    });
    let mut book = open_xlsx(&bytes).unwrap();
    book.reply_comment("{T5}", "The one in May Street.", &cleo())
        .unwrap();
    let threads = after_saving(&book);
    let first = threads
        .iter()
        .find(|thread| thread.text == "Too high?")
        .unwrap();
    assert_eq!(first.replies.len(), 3);
    let refused = book.reply_comment("{T6}", "a", &cleo()).unwrap_err();
    assert_eq!(refused.code, "UNSUPPORTED");
    assert_eq!(after_saving(&book), threads);
}

fn accept(book: &mut XlsxAgentWorkbook, edits: &[(&str, &str)]) {
    accept_on(book, "Plan", edits);
}

fn accept_on(book: &mut XlsxAgentWorkbook, sheet: &str, edits: &[(&str, &str)]) {
    let edits: Vec<_> = (edits.iter())
        .map(|(cell, input)| json!({ "sheet": sheet, "cell": cell, "input": input }))
        .collect();
    let request = json!({ "author": "Ben Ode", "edits": edits });
    let id = book
        .propose_cells(serde_json::from_value(request).unwrap())
        .unwrap()
        .id;
    book.accept_attributed(&id, "2026-02-01T09:00:00Z").unwrap();
}

fn on_plan(book: &XlsxAgentWorkbook) -> Vec<Thread> {
    let threads = after_saving(book).into_iter();
    threads
        .filter(|thread| thread.place.anchor.sheet == "sheet:1")
        .collect()
}

fn type_on_plan(book: &mut XlsxAgentWorkbook, cell: &str, input: &str) {
    let target = json!({ "sheetId": "sheet:1", "range": { "kind": "a1", "a1": cell } });
    apply(
        book,
        json!({ "op": "setCellInputs", "target": target, "inputs": [[input]] }),
    );
}

#[test]
fn a_thread_made_here_is_answered_once_it_is_in_the_file() {
    let mut book = open_xlsx(&workbook()).unwrap();
    accept(&mut book, &[("A1", "1"), ("B1", "1")]);
    let threads = on_plan(&book);
    let (joined, own) = (&threads[0].replies[0].id, &threads[1].id);
    assert_eq!(
        book.resolve_comment(own, true, &cleo()).unwrap_err().code,
        "UNSUPPORTED"
    );
    let refused = book.reply_comment(own, "a", &cleo()).unwrap_err();
    assert_eq!(refused.code, "UNSUPPORTED");
    assert!(refused.message.contains("open it again"), "{refused:?}");
    book.reply_comment(joined, "Good.", &cleo()).unwrap();
    assert_eq!(on_plan(&book)[0].replies.len(), 2);
    type_on_plan(&mut book, "A1", "2");
    assert_eq!(on_plan(&book)[0].replies[0].text, "Good.");

    let mut book = open_xlsx(&book.export(None).unwrap()).unwrap();
    book.reply_comment(own, "Thank you.", &cleo()).unwrap();
    book.resolve_comment(own, true, &cleo()).unwrap();
    type_on_plan(&mut book, "B1", "2");
    let threads = on_plan(&book);
    assert_eq!((threads[1].replies.len(), threads[1].resolved), (1, true));
}

#[test]
fn an_id_names_its_comment_for_good() {
    let mut book = open_xlsx(&workbook()).unwrap();
    accept(&mut book, &[("B1", "1"), ("C1", "1")]);
    let ids = |book: &XlsxAgentWorkbook| -> Vec<_> {
        let threads = on_plan(book).into_iter().skip(1);
        threads
            .map(|thread| (thread.place.anchor.range, thread.id))
            .collect()
    };
    let before = ids(&book);
    let target = json!({ "sheetId": "sheet:1", "range": { "kind": "a1", "a1": "B1" } });
    apply(
        &mut book,
        json!({ "op": "insertColumns", "target": target, "position": "left" }),
    );
    let now = ids(&book);
    assert_eq!((now[0].0.as_str(), now[1].0.as_str()), ("C1", "D1"));
    assert_eq!((&now[0].1, &now[1].1), (&before[0].1, &before[1].1));

    let mut book = open_xlsx(&workbook()).unwrap();
    let point = book.checkpoint().unwrap();
    let mut given = Vec::new();
    for _ in 0..2 {
        given.push(book.reply_comment("{T2}", "Done.", &cleo()).unwrap());
        given.push(book.reply_comment("{T2}", "Done.", &cleo()).unwrap());
        accept(&mut book, &[("B1", "1")]);
        given.push(ids(&book)[0].1.clone());
        book.restore(&point.id).unwrap();
    }
    let mut once = given.clone();
    once.sort();
    once.dedup();
    assert_eq!(once.len(), 6, "{given:?}");
}

#[test]
fn two_copies_of_a_file_give_different_comments_different_ids() {
    let change = |cell: &str, input: &str| {
        let mut book = open_xlsx(&workbook()).unwrap();
        accept(&mut book, &[(cell, input)]);
        on_plan(&book)[1].id.clone()
    };
    let reply = |id: &str, text: &str| {
        let mut book = open_xlsx(&workbook()).unwrap();
        book.reply_comment(id, text, &cleo()).unwrap()
    };
    let beside_a_change = |answered: bool| {
        let mut book = open_xlsx(&workbook()).unwrap();
        accept(&mut book, &[("A1", "1")]);
        let id = match answered {
            true => on_plan(&book)[0].replies[0].id.clone(),
            false => "{T2}".to_owned(),
        };
        book.reply_comment(&id, "Yes.", &cleo()).unwrap()
    };
    let on_renamed = |sheet: usize, cell: &str| {
        let mut book = open_xlsx(&workbook()).unwrap();
        accept(&mut book, &[("B1", "1")]);
        let id = format!("sheet:{sheet}");
        apply(
            &mut book,
            json!({ "op": "renameSheet", "sheetId": id, "name": "Costs" }),
        );
        accept_on(&mut book, "Costs", &[(cell, "1")]);
        let mut threads = all(&book).into_iter();
        threads
            .find(|thread| thread.place.anchor.range == cell)
            .unwrap()
            .id
    };
    let ids = [
        change("B1", "1"),
        change("C1", "1"),
        change("B1", "2"),
        reply("{T2}", "Yes."),
        reply("{T3}", "Yes."),
        reply("{T2}", "No."),
        // Both threads start with {T1}.
        beside_a_change(false),
        beside_a_change(true),
        on_renamed(0, "B9"),
        on_renamed(1, "B9"),
    ];
    for (at, id) in ids.iter().enumerate() {
        assert!(!ids[..at].contains(id), "{ids:?}");
    }
}

#[test]
fn of_changes_proposed_together_each_one_names_its_cell() {
    let change = |edits: &[(&str, &str)]| {
        let mut book = open_xlsx(&workbook()).unwrap();
        for cell in ["B1", "C1", "D1"] {
            type_on_plan(&mut book, cell, "1");
        }
        accept(&mut book, edits);
        let mut threads = on_plan(&book).split_off(1);
        assert_eq!(threads.len(), 1);
        threads.remove(0).id
    };
    let sets: [&[&[(&str, &str)]]; 3] = [
        &[&[("B1", "2"), ("C1", "1")], &[("B1", "1"), ("C1", "2")]],
        &[&[("B1", "2"), ("C1", "1")], &[("C1", "2"), ("B1", "1")]],
        &[
            &[("B1", "2"), ("C1", "1"), ("D1", "1")],
            &[("B1", "1"), ("C1", "2"), ("D1", "1")],
            &[("B1", "1"), ("C1", "1"), ("D1", "2")],
        ],
    ];
    for set in sets {
        let ids: Vec<_> = set.iter().map(|edits| change(edits)).collect();
        for (at, id) in ids.iter().enumerate() {
            assert!(!ids[..at].contains(id), "{set:?} {ids:?}");
        }
    }
}

/// Typed, saved, opened, cleared and typed again by the same person at the same time.
#[test]
fn the_same_change_made_again_is_another_comment() {
    let notes = |xml: String| {
        let units = xml.encode_utf16().flat_map(u16::to_le_bytes);
        [0xff, 0xfe].into_iter().chain(units).collect()
    };
    for bytes in [workbook(), changed(&workbook(), "xl/comments1.xml", notes)] {
        let mut book = open_xlsx(&bytes).unwrap();
        accept(&mut book, &[("B1", "1")]);
        let mut book = open_xlsx(&book.export(None).unwrap()).unwrap();
        type_on_plan(&mut book, "B1", "");
        accept(&mut book, &[("B1", "1")]);
        let parts = parts(&book.export(None).unwrap());
        let part = parts
            .iter()
            .find(|(name, _)| name.ends_with("threadedComment2.xml"));
        let xml = String::from_utf8(part.unwrap().1.clone()).unwrap();
        let ids: Vec<_> = xml
            .split(" id=\"")
            .skip(1)
            .map(|rest| &rest[..38])
            .collect();
        assert_eq!(ids.len(), 3);
        assert!(
            ids[1] != ids[2] && xml.contains(&format!(r#"id="{}" parentId="{}""#, ids[2], ids[1])),
            "{xml}"
        );
    }
}

#[test]
fn a_thread_is_marked_however_its_tag_is_written() {
    let edited = |change: &dyn Fn(String) -> String| {
        changed(&workbook(), FIRST, |xml| change(xml).into_bytes())
    };
    let of_first = r#"personId="{P1}" id="{T1}">"#;
    let first = |tag: &str| {
        let tag = tag.to_owned();
        edited(&move |xml| {
            assert_eq!(xml.matches(of_first).count(), 1);
            xml.replace(of_first, &tag)
        })
    };
    let cases = [
        (
            "line end",
            first("personId=\"{P1}\" id=\"{T1}\"\ndone=\"0\">"),
        ),
        (
            "line ends and blanks",
            first("personId=\"{P1}\"\n\tdone = '1'\n\tid = \"{T1}\"\n>"),
        ),
        (
            "an attribute of another kind",
            first(r#"personId="{P1}" id="{T1}" x="a > b done='1'">"#),
        ),
        (
            "a comment in the XML",
            edited(&|xml| {
                let copy = r#"<!--<threadedComment ref="B2" personId="{P1}" id="{T1}"><text>old</text></threadedComment>-->"#;
                xml.replacen("<threadedComment ", &format!("{copy}<threadedComment "), 1)
            }),
        ),
    ];
    for (case, bytes) in cases {
        let mut book = open_xlsx(&bytes).unwrap();
        for done in [true, false, true] {
            book.resolve_comment("{T2}", done, &cleo()).unwrap();
            let threads = after_saving(&book);
            assert_eq!(threads[0].resolved, done, "{case}");
            assert_eq!(
                (threads[0].text.as_str(), threads[2].resolved),
                ("Too high?", true),
                "{case}"
            );
        }
    }
}

#[test]
fn comments_go_back_with_a_checkpoint() {
    let mut book = open_xlsx(&workbook()).unwrap();
    let before = all(&book);
    let point = book.checkpoint().unwrap();
    book.reply_comment("{T2}", "New.", &cleo()).unwrap();
    book.resolve_comment("{T2}", true, &cleo()).unwrap();
    assert_ne!(all(&book), before);
    book.restore(&point.id).unwrap();
    assert_eq!(after_saving(&book), before);
}
