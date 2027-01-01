//! The save plan names for each field of a line which one of the opened file it is, told by its unit:
//! not by what it shows, nor by the line it stands in.

use docx_edit::{
    ChangeTarget, EditCtx, EditingDoc, FormatPolicy, MergeDirection, Position, StoryRange,
    seed_from_docx,
};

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

fn open(lines: &[String]) -> EditingDoc {
    let line =
        |(id, line): (usize, &String)| format!(r#"<w:p w14:paraId="0000000{id}">{line}</w:p>"#);
    let body: String = (1..).zip(lines).map(line).collect();
    let part = |name: &str, text: &str| (name.to_owned(), text.as_bytes().to_vec());
    let package = ooxml_opc::rezip_parts(&[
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
    ])
    .unwrap();
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &package).unwrap();
    doc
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
