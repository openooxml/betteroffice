//! The save plan names for each field of a line which one of the opened file it is, told by its unit:
//! not by what it shows, nor by the line it stands in.

use docx_edit::{
    ChangeTarget, EditCtx, EditingDoc, FormatPolicy, MergeDirection, Position, StoryRange,
    seed_from_docx,
};
use yrs::{Any, Map, Out, ReadTxn, Transact};

const INSERTED: &str = r#"<w:ins w:id="9" w:author="Bo" w:date="2026-02-02T00:00:00Z">"#;

fn text(value: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{value}</w:t></w:r>"#)
}

fn cite(shown: &str, data: &str) -> String {
    let mark = |kind: &str, data: &str| {
        format!(r#"<w:r><w:fldChar w:fldCharType="{kind}">{data}</w:fldChar></w:r>"#)
    };
    let begin = mark("begin", &format!("<w:fldData>{data}\r\n</w:fldData>"));
    let code = "<w:r><w:instrText> ADDIN EN.CITE </w:instrText></w:r>";
    [&begin, code, &mark("separate", ""), shown, &mark("end", "")].concat()
}

/// A file of these lines, with what else a program may write into one.
fn package(lines: &[String], beside: &str) -> Vec<u8> {
    let line =
        |(id, line): (usize, &String)| format!(r#"<w:p w14:paraId="0000000{id}">{line}</w:p>"#);
    let body: String = (1..).zip(lines).map(line).collect();
    let part = |name: &str, text: &str| (name.to_owned(), text.as_bytes().to_vec());
    ooxml_opc::rezip_parts(&[
        part(
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        part(
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        part(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}</w:body></w:document>"#
            ),
        ),
        part("docProps/app.xml", beside),
    ])
    .unwrap()
}

fn open(lines: &[String]) -> EditingDoc {
    open_as(7, lines)
}

fn open_as(client: u64, lines: &[String]) -> EditingDoc {
    let doc = EditingDoc::new(client);
    seed_from_docx(&doc, &package(lines, "<Properties/>")).unwrap();
    doc
}

/// Somebody who came to `doc` later, with a file of these lines.
fn join(doc: &EditingDoc, lines: &[String]) -> EditingDoc {
    join_with(doc, package(lines, "<Properties/>"))
}

fn join_with(doc: &EditingDoc, file: Vec<u8>) -> EditingDoc {
    let guest = EditingDoc::new(8);
    guest.retain_source_docx(file);
    pass(doc, &guest);
    guest
}

fn pass(from: &EditingDoc, to: &EditingDoc) {
    to.apply_update_v1(&from.encode_state_as_update_v1())
        .unwrap();
}

/// What who opened the file left for the others.
fn entry(doc: &EditingDoc) -> Option<String> {
    let txn = doc.yrs_doc().transact();
    match txn.get_map("session")?.get(&txn, "fieldSource")? {
        Out::Any(Any::String(entry)) => Some(entry.to_string()),
        other => panic!("{other:?}"),
    }
}

/// `Body`, a line that is one citation, one with a second citation that reads the same, `Last`.
fn alike() -> Vec<String> {
    let [one, two] = ["AAAA", "BBBB"].map(|data| cite(&text("(1)"), data));
    vec![
        text("Body"),
        one,
        text("Words ") + &two + &text(" tail"),
        text("Last"),
    ]
}

/// Which citations the lines hold of which all are known, by the line each was opened in and its
/// rank there.
fn origins(doc: &EditingDoc) -> Vec<(usize, String)> {
    let lines = doc.paragraphs("body").unwrap();
    let place = |key: &str| lines.iter().position(|line| line.para_id == *key).unwrap();
    let plan = doc.paragraph_save_plan();
    // A part that changed is written in one way only.
    let changed = plan.spliced_parts.iter().filter(|part| {
        !(part.changed.is_empty() && part.inserted.is_empty() && part.removed.is_empty())
    });
    for part in changed.map(|part| &part.part) {
        assert!(
            plan.patched_parts
                .iter()
                .all(|(patched, _)| patched != part)
        );
    }
    let mut origins: Vec<_> = plan
        .field_origins
        .iter()
        .map(|(key, origins)| {
            assert_eq!(origins.part, "word/document.xml");
            let sign =
                |(line, rank, _): &(u32, u32, u32)| char::from_digit(line + rank, 10).unwrap();
            (place(key), origins.fields.iter().map(sign).collect())
        })
        .collect();
    origins.sort();
    origins
}

fn ctx() -> EditCtx {
    EditCtx::local("A", "2026-01-02T00:00:00Z")
}

fn insert(doc: &EditingDoc, at: u32, words: &str) {
    doc.insert_text(
        &ctx(),
        Position::new("body", at),
        words,
        FormatPolicy::Inherit,
    )
    .unwrap();
}

fn delete(doc: &EditingDoc, from: u32, to: u32) {
    doc.delete_range(&ctx(), StoryRange::new("body", from, to))
        .unwrap();
}

#[test]
fn a_simple_field_is_told_like_any_other() {
    let simple = |data: &str| {
        let (code, shown) = ("ADDIN EN.CITE", text("(1)"));
        format!(
            r#"<w:fldSimple w:instr=" {code} "><w:fldData>{data}</w:fldData>{shown}</w:fldSimple>"#
        )
    };
    let doc = open(&[
        text("One ") + &simple("AAAA"),
        text("Two ") + &simple("BBBB"),
        text("Last"),
    ]);
    delete(&doc, 0, 6);
    assert_eq!(origins(&doc), [(0, "1".to_owned())]);
}

/// Without field data in the file nothing is said, whatever fields it has, also where the parser
/// does not read the file as it is written, here for the spaces around the code.
#[test]
fn a_file_without_field_data_costs_nothing() {
    let bare = cite(&text("(1)"), "").replace("<w:fldData>\r\n</w:fldData>", "");
    let plain = bare.replace("<w:instrText>", r#"<w:instrText xml:space="preserve">"#);
    for field in [bare, plain] {
        assert_eq!(origins(&open(&[text("One ") + &field, text("Last")])), []);
    }
}

#[test]
fn a_field_is_known_wherever_it_stands() {
    // `Body` ends at 4, the first citation stands at 5 and its line ends at 6, the second at 13.
    let split = |at: u32| {
        move |doc: &EditingDoc| {
            doc.split_paragraph(&ctx(), Position::new("body", at), None)
                .unwrap();
        }
    };
    let join = |line: usize| {
        move |doc: &EditingDoc| {
            let key = doc.paragraphs("body").unwrap()[line].para_id.clone();
            doc.merge_paragraphs(&ctx(), &key, MergeDirection::Backward)
                .unwrap();
        }
    };
    type Row<'a> = (&'a str, &'a dyn Fn(&EditingDoc), Vec<(usize, String)>);
    let line = |at: usize, fields: &str| (at, fields.to_owned());
    let rows: [Row<'_>; 8] = [
        ("no edit", &|_| {}, vec![line(1, "1"), line(2, "2")]),
        (
            "Enter in front of the first",
            &split(5),
            vec![line(2, "1"), line(3, "2")],
        ),
        (
            "Enter in front of the second",
            &split(13),
            vec![line(1, "1"), line(3, "2")],
        ),
        (
            "Enter in the line above",
            &split(2),
            vec![line(2, "1"), line(3, "2")],
        ),
        (
            "its line joined",
            &join(1),
            vec![line(0, "1"), line(1, "2")],
        ),
        ("both lines joined", &join(2), vec![line(1, "12")]),
        (
            "a letter in its line",
            &|doc| insert(doc, 7, "x"),
            vec![line(1, "1"), line(2, "2")],
        ),
        (
            "the first line deleted",
            &|doc| delete(doc, 5, 7),
            vec![line(1, "2")],
        ),
    ];
    for (name, edit, expected) in rows {
        let doc = open(&alike());
        edit(&doc);
        assert_eq!(origins(&doc), expected, "{name}");
    }
}

/// A change in the result stands in front of the field in the document and in the written line, so
/// the first citation then reads like the second one.
#[test]
fn a_change_inside_a_field_leaves_it_the_same() {
    let inside = text("[1") + INSERTED + &text(", 5") + "</w:ins>" + &text("]");
    let lines = [
        text("See ") + &cite(&inside, "AAAA"),
        text("Also ") + &cite(&text("[1]"), "BBBB"),
    ];
    let doc = open(&lines);
    insert(&doc, 1, "x");
    let known = [(0, "0".to_owned()), (1, "1".to_owned())];
    assert_eq!(origins(&doc), known);
    let all = StoryRange::new("body", 0, doc.story_len("body").unwrap());
    doc.accept_change(&ctx(), &ChangeTarget::Range(all))
        .unwrap();
    assert_eq!(origins(&doc), known);
}

/// An undo brings a field back as another unit, which holds what the one gone held.
#[test]
fn a_field_that_an_undo_brought_back_is_the_one_that_went() {
    let doc = open(&alike());
    let mut undo = doc.undo_manager();
    delete(&doc, 5, 6);
    assert_eq!(origins(&doc), [(2, "2".to_owned())]);
    assert!(undo.undo());
    insert(&doc, 1, "x");
    assert_eq!(origins(&doc), [(1, "1".to_owned()), (2, "2".to_owned())]);
    // With two of them gone, only the session that brought one back can tell which it is.
    let doc = open(&alike());
    delete(&doc, 13, 14);
    let mut undo = doc.undo_manager();
    delete(&doc, 5, 6);
    assert!(undo.undo());
    assert_eq!(origins(&doc), [(1, "1".to_owned())]);
}

/// The text reads as it was opened then. Nothing is said of the line of one that only the other
/// session knows, and no part is planned twice.
#[test]
fn a_field_that_another_session_brought_back_is_left_to_the_others() {
    let doc = open(&alike());
    assert_eq!(origins(&doc), [(1, "1".to_owned()), (2, "2".to_owned())]);
    let other = EditingDoc::new(8);
    other
        .apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    let mut undo = other.undo_manager();
    delete(&other, 5, 6);
    assert!(undo.undo());
    doc.apply_update_v1(&other.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(origins(&doc), [(2, "2".to_owned())]);
    assert!(origins(&other).is_empty());
}

#[test]
fn who_holds_the_same_file_names_the_same_fields_as_who_opened_it() {
    let doc = open(&alike());
    let guest = join(&doc, &alike());
    let same = |expected: &[(usize, String)]| {
        assert_eq!(origins(&doc), expected);
        assert_eq!(origins(&guest), expected);
    };
    same(&[(1, "1".to_owned()), (2, "2".to_owned())]);
    insert(&guest, 7, "More ");
    pass(&guest, &doc);
    insert(&doc, 0, "x");
    pass(&doc, &guest);
    same(&[(1, "1".to_owned()), (2, "2".to_owned())]);
    delete(&guest, 6, 8);
    pass(&guest, &doc);
    same(&[(1, "2".to_owned())]);
    // Somebody who opened the file alone, and had its save prepared, before coming to this one.
    let alone = open_as(5, &alike());
    assert!(alone.prime_save_seed_states(u32::MAX, u32::MAX));
    pass(&doc, &alone);
    assert_eq!(origins(&alone), [(1, "2".to_owned())]);
    // What else the file holds does not matter, nor that who opened it has left.
    let state = EditingDoc::new(11);
    pass(&doc, &state);
    drop(doc);
    let file = package(&alike(), "<Properties><Pages>3</Pages></Properties>");
    assert_eq!(origins(&join_with(&state, file)), [(1, "2".to_owned())]);
}

/// Lines that read alike, and a number each.
fn numbered(lines: [(&str, &str, &str); 3]) -> Vec<String> {
    let line = |(words, shown, data): (&str, &str, &str)| text(words) + &cite(&text(shown), data);
    lines.map(line).to_vec()
}

#[test]
fn who_holds_another_version_of_the_file_says_nothing() {
    let file = [
        ("See ", "(1)", "AAAA"),
        ("See ", "(2)", "BBBB"),
        ("Last ", "(3)", "CCCC"),
    ];
    let doc = open(&numbered(file));
    insert(&doc, 1, "x");
    assert_eq!(origins(&join(&doc, &numbered(file))).len(), 3);
    let [one, two, last] = file;
    let other = |lines| assert_eq!(origins(&join(&doc, &numbered(lines))), []);
    // Two lines changed places and were numbered anew: every letter is the same.
    other([("See ", "(1)", "BBBB"), ("See ", "(2)", "AAAA"), last]);
    // Only the data of one is another.
    other([one, ("See ", "(2)", "DDDD"), last]);
    other([two, one, last]);
    other([("Sea ", "(1)", "DDDD"), ("See ", "(2)", "AAAA"), last]);
    assert_eq!(origins(&join(&doc, &numbered(file)[1..])), []);
    // Somebody who opened one of them alone, and had its save prepared, before coming to this one.
    for (lines, known) in [(file, 3), ([one, ("See ", "(2)", "DDDD"), last], 0)] {
        let alone = open_as(5, &numbered(lines));
        assert!(alone.prime_save_seed_states(u32::MAX, u32::MAX));
        pass(&doc, &alone);
        assert_eq!(origins(&alone).len(), known);
        // Another opening of a text that is not its own leaves the entry of who wrote that.
        alone.begin_opening(None);
        assert_eq!(entry(&alone), entry(&doc));
    }
}

#[test]
fn only_a_file_with_field_data_leaves_an_entry() {
    let bare = cite(&text("(1)"), "").replace("<w:fldData>\r\n</w:fldData>", "");
    assert_eq!(entry(&open(&[text("One ") + &bare, text("Last")])), None);
    let doc = open(&alike());
    let left = entry(&doc).unwrap();
    assert_eq!(left.len(), 22);
    assert_ne!(entry(&open_as(9, &alike())).unwrap(), left);
    let mut undo = doc.undo_manager();
    insert(&doc, 1, "x");
    while undo.undo() {}
    assert_eq!(entry(&doc).unwrap(), left);
    // Another opening of the same text leaves it, and who joined takes it from nobody.
    doc.begin_opening(None);
    let guest = join(&doc, &alike());
    guest.begin_opening(None);
    assert_eq!(entry(&guest).unwrap(), left);
}

/// The entry and the text can come from two openings: whoever joins is told of the text that the
/// entry was left with, or of nothing.
#[test]
fn an_entry_beside_the_text_of_another_opening_tells_nothing() {
    let files = [("AAAA", "BBBB", "One"), ("CCCC", "DDDD", "Two")].map(|(one, two, last)| {
        let alike = |data| text("See ") + &cite(&text("(1)"), data);
        vec![alike(one), alike(two), text(last)]
    });
    let all = [(0, "0".to_owned()), (1, "1".to_owned())];
    // A document that holds text is not filled again.
    let doc = open(&files[0]);
    let left = entry(&doc);
    for file in &files {
        seed_from_docx(&doc, &package(file, "<Properties/>")).unwrap_err();
        assert_eq!(entry(&doc), left);
    }
    assert_eq!(origins(&join(&doc, &files[0])), all);
    // Somebody opens a file anew, edits it, and only then meets what the room has.
    for (first, second) in [(0, 0), (0, 1), (1, 0)] {
        for newer in [5, 9] {
            let (room, anew) = (open_as(7, &files[first]), open_as(newer, &files[second]));
            insert(&room, 1, "x");
            insert(&anew, 2, "yy");
            pass(&anew, &room);
            pass(&room, &anew);
            for doc in [&room, &anew] {
                let lines = doc.paragraphs("body").unwrap();
                let mut told = Vec::new();
                for (file, last) in files.iter().zip(["One", "Two"]) {
                    let names = origins(&join(doc, file));
                    assert!(names.is_empty() || (lines[2].text == last && names == all));
                    told.extend(names);
                }
                assert_eq!((lines.len(), told), (3, all.to_vec()));
            }
        }
    }
    // The entry of one beside the text of the other.
    for (text_of, entry_of) in [(0, 1), (1, 0), (0, 0)] {
        let doc = open_as(7, &files[text_of]);
        let left = entry(&open_as(9, &files[entry_of])).unwrap();
        let mut txn = doc.yrs_doc().transact_mut();
        let session = txn.get_map("session").unwrap();
        session.insert(&mut txn, "fieldSource", left);
        drop(txn);
        for file in &files {
            assert_eq!(origins(&join(&doc, file)), []);
        }
    }
}

/// Two headers that are as long as each other, which of them each reference leads to, and the data
/// in each.
fn headers(targets: [&str; 2], data: [&str; 2]) -> Vec<u8> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
    let header = |shown: &str, data: &str| {
        let line = text("See ") + &cite(&text(shown), data);
        format!(r#"<w:hdr {W}><w:p>{line}</w:p></w:hdr>"#)
    };
    let [first, second] = targets.map(|target| format!(r#"Type="{REL}/header" Target="{target}""#));
    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId8" {first}/><Relationship Id="rId9" {second}/></Relationships>"#
    );
    let body = format!(
        r#"<w:document {W}><w:body><w:p>{}</w:p><w:sectPr><w:headerReference w:type="default" r:id="rId8"/><w:headerReference w:type="first" r:id="rId9"/><w:titlePg/></w:sectPr></w:body></w:document>"#,
        text("Text")
    );
    let kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    let types = [1, 2].map(|at| {
        format!(r#"<Override PartName="/word/header{at}.xml" ContentType="{kind}"/></Types>"#)
    });
    let mut parts = ooxml_opc::unzip_parts(&package(&[], "")).unwrap();
    for (name, bytes) in &mut parts {
        if name == "[Content_Types].xml" {
            let xml = String::from_utf8(std::mem::take(bytes)).unwrap();
            let xml = xml.replace("</Types>", &types[0]);
            *bytes = xml.replace("</Types>", &types[1]).into_bytes();
        } else if name == "word/document.xml" {
            *bytes = body.clone().into_bytes();
        }
    }
    for (name, xml) in [
        ("word/_rels/document.xml.rels", rels),
        ("word/header1.xml", header("(1)", data[0])),
        ("word/header2.xml", header("(2)", data[1])),
    ] {
        parts.push((name.to_owned(), xml.into_bytes()));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn two_headers_that_changed_places_or_data_are_another_file() {
    let (names, data) = (["header1.xml", "header2.xml"], ["AAAA", "BBBB"]);
    let [turned, exchanged] = [names, data].map(|[one, two]| [two, one]);
    let one = headers(names, data);
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &one).unwrap();
    doc.insert_text(
        &ctx(),
        Position::new("hf:rId8", 1),
        "x",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let told = |doc: &EditingDoc| {
        let origins = doc.paragraph_save_plan().field_origins;
        ["hf:rId8", "hf:rId9"].map(|story| {
            let line = doc.paragraphs(story).unwrap().remove(0).para_id;
            let mut of = origins.iter().filter(|(key, _)| key.as_str() == line);
            of.next()
                .map(|(_, of)| (of.part.clone(), of.fields.clone()))
        })
    };
    let named = told(&join_with(&doc, one));
    assert_eq!(named, told(&doc));
    let parts = named.map(|of| of.unwrap().0);
    assert_eq!(parts, ["word/header1.xml", "word/header2.xml"]);
    for other in [headers(turned, data), headers(names, exchanged)] {
        assert_eq!(told(&join_with(&doc, other)), [None, None]);
    }
}
