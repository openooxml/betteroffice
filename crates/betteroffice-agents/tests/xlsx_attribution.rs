use std::collections::BTreeMap;

use betteroffice_agents::xlsx::{CellEdit, ProposalStatus, ProposeCellsRequest};
use betteroffice_agents::{XlsxAgentWorkbook, attach_xlsx, open_xlsx};
use betteroffice_xlsx::{CellRef, Op, SheetId, Workbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOC: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
const TYPES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const DATE: &str = "2024-01-31T10:30:00+01:00";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const NOTES: &str = "xl/comments1.xml";
const THREADS: &str = "xl/threadedComments/threadedComment1.xml";
const PEOPLE: &str = "xl/persons/person1.xml";
const BOXES: &str = "xl/drawings/vmlDrawing1.vml";

type Parts = BTreeMap<String, String>;

/// 1200 shown as 1,200 in B2, a text in B3, `=B2*2` in B4 and a picture's worth of parts beside
/// them; `behind` stands behind the cells, `extra` beside the parts.
fn book(behind: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let relation = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="{DOC}/{kind}" Target="{target}"/>"#)
    };
    let relations = |all: String| {
        format!(r#"<Relationships xmlns="{PACKAGE}/relationships">{all}</Relationships>"#)
    };
    let part = |path: &str, kind: &str| {
        format!(r#"<Override PartName="/{path}" ContentType="{TYPES}.{kind}+xml"/>"#)
    };
    let types = [
        part("xl/workbook.xml", "sheet.main"),
        part(SHEET, "worksheet"),
        part("xl/worksheets/sheet2.xml", "worksheet"),
        part("xl/styles.xml", "styles"),
    ];
    let sheet = |cells: &str, behind: &str| {
        format!(
            r#"<worksheet xmlns="{MAIN}" xmlns:r="{DOC}"><sheetData>{cells}</sheetData>{behind}</worksheet>"#
        )
    };
    let cells = r#"<row r="2"><c r="B2" s="1"><v>1200</v></c><c r="C2" s="2"><v>5</v></c></row><row r="3"><c r="B3" t="inlineStr"><is><t>old</t></is></c></row><row r="4"><c r="B4"><f>B2*2</f><v>2400</v></c></row>"#;
    let mut parts: Parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{}</Types>"#,
                types.concat()
            ),
        ),
        ("_rels/.rels", relations(relation("rId1", "officeDocument", "xl/workbook.xml"))),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{DOC}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="R&amp;D" sheetId="2" r:id="rId2"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relations(
                relation("rId1", "worksheet", "worksheets/sheet1.xml")
                    + &relation("rId2", "worksheet", "worksheets/sheet2.xml")
                    + &relation("rId3", "styles", "styles.xml"),
            ),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0;-0;;@"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf numFmtId="3" applyNumberFormat="1"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>"#
            ),
        ),
        (SHEET, sheet(cells, behind)),
        ("xl/worksheets/sheet2.xml", sheet("", "")),
    ]
    .map(|(path, xml)| (path.to_owned(), xml))
    .into();
    parts.extend(
        extra
            .iter()
            .map(|(path, xml)| (path.to_string(), xml.to_string())),
    );
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path, xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn parts(bytes: &[u8]) -> Parts {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    parts
        .into_iter()
        .map(|(path, bytes)| (path, String::from_utf8(bytes).unwrap()))
        .collect()
}

fn propose(book: &mut XlsxAgentWorkbook, author: &str, edits: &[(&str, &str, &str)]) -> String {
    let edits = edits.iter().map(|(sheet, cell, input)| CellEdit {
        sheet: Some(sheet.to_string()),
        cell: cell.to_string(),
        input: input.to_string(),
    });
    let request = ProposeCellsRequest {
        author: author.to_owned(),
        note: None,
        edits: edits.collect(),
    };
    book.propose_cells(request).unwrap().id
}

fn attributed(book: &mut XlsxAgentWorkbook, edits: &[(&str, &str, &str)]) {
    let id = propose(book, "Ann Lee", edits);
    let result = book.accept_attributed(&id, DATE).unwrap();
    assert_eq!(result.status, ProposalStatus::Accepted);
}

/// The attributes `names` and the text of every element `name`.
fn each(xml: &str, name: &str, names: &[&str]) -> Vec<Vec<String>> {
    let start = format!("<{name} ");
    let elements = xml.split(&start).skip(1);
    elements
        .map(|element| {
            let (tag, rest) = element.split_once('>').unwrap();
            let value = |wanted: &&str| {
                let found = tag
                    .split_once(&format!("{wanted}=\""))
                    .map(|(_, rest)| rest);
                found.map_or(String::new(), |rest| {
                    rest.split('"').next().unwrap().to_owned()
                })
            };
            let text = rest.split_once("</").unwrap().0;
            let text = text.rsplit('>').next().unwrap().to_owned();
            names.iter().map(value).chain([text]).collect()
        })
        .collect()
}

/// Cell, date and text of every threaded comment.
fn told(parts: &Parts) -> Vec<[String; 3]> {
    let threads = parts.get(THREADS).map_or("", String::as_str);
    let comments = each(threads, "threadedComment", &["ref", "dT"]);
    comments
        .into_iter()
        .map(|one| one.try_into().unwrap())
        .collect()
}

fn comment(cell: &str, text: &str) -> [String; 3] {
    [cell, "2024-01-31T09:30:00", text].map(str::to_owned)
}

#[test]
fn every_changed_cell_gets_one_comment_and_no_other_part_changes() {
    let source = book(
        r#"<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>"#,
        &[],
    );
    let mut plain = open_xlsx(&source).unwrap();
    let mut book = open_xlsx(&source).unwrap();
    let edits = [
        ("Data", "B2", "1450"),
        ("Data", "B3", ""),
        ("Data", "B4", "=B2*3"),
        ("Data", "C5", "R&D <new>"),
        ("R&D", "A1", "7"),
    ];
    let id = propose(&mut plain, "Ann Lee", &edits);
    plain.accept(&id).unwrap();
    attributed(&mut book, &edits);
    let (without, with) = (
        parts(&plain.export(None).unwrap()),
        parts(&book.export(None).unwrap()),
    );

    let expected = [
        comment("B2", "Changed &quot;1,200&quot; to &quot;1,450&quot;"),
        comment("B3", "Removed &quot;old&quot;"),
        comment("B4", "Changed &quot;=B2*2&quot; to &quot;=B2*3&quot;"),
        comment("C5", "Added &quot;R&amp;D &lt;new&gt;&quot;"),
    ];
    assert_eq!(told(&with), expected);
    let other = &with["xl/threadedComments/threadedComment2.xml"];
    assert!(other.contains("Added &quot;7&quot;"), "{other}");

    let changed: Vec<_> = (without.iter())
        .filter(|(path, xml)| with.get(*path) != Some(*xml))
        .map(|(path, _)| path.as_str())
        .collect();
    let related = [
        "[Content_Types].xml",
        "xl/_rels/workbook.xml.rels",
        SHEET,
        "xl/worksheets/sheet2.xml",
    ];
    assert_eq!(changed, related);
    let added: Vec<_> = with
        .keys()
        .filter(|path| !without.contains_key(*path))
        .collect();
    assert_eq!(added.len(), 9, "{added:?}");
    let drawing = r#"<legacyDrawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId3"/>"#;
    assert_eq!(with[SHEET].replace(drawing, ""), without[SHEET]);
    assert!(
        with[SHEET].ends_with(&format!("{drawing}</worksheet>")),
        "{}",
        with[SHEET]
    );

    let people = each(&with[PEOPLE], "person", &["displayName", "id"]);
    assert_eq!(people.len(), 1);
    assert_eq!(people[0][0], "Ann Lee");
    let ids = |xml: &str, name: &str, id: &str| -> Vec<String> {
        each(xml, name, &[id])
            .into_iter()
            .map(|mut one| one.remove(0))
            .collect()
    };
    assert!(
        ids(&with[THREADS], "threadedComment", "personId")
            .iter()
            .all(|id| *id == people[0][1])
    );
    let threads = ids(&with[THREADS], "threadedComment", " id");
    assert_eq!(ids(&with[NOTES], "comment", "xr:uid"), threads);
    let authors: Vec<_> = threads
        .iter()
        .map(|id| format!("<author>tc={id}</author>"))
        .collect();
    assert!(with[NOTES].contains(&authors.concat()), "{}", with[NOTES]);
    assert!(
        with[NOTES].contains("Comment:\n    Changed &quot;1,200&quot; to &quot;1,450&quot;</t>")
    );
    assert_eq!(with[BOXES].matches("<v:shape ").count(), 4);
    assert!(with[BOXES].contains("<x:Row>1</x:Row><x:Column>1</x:Column>"));
    for path in added {
        let kind = path.rsplit('.').next() == Some("vml") || path.ends_with(".rels");
        let named = with["[Content_Types].xml"].contains(&format!(r#"PartName="/{path}""#));
        assert!(named != kind, "{path}");
    }
    Workbook::open(&book.export(None).unwrap()).unwrap();
}

#[test]
fn a_later_comment_joins_the_thread_of_its_cell_and_the_parts_of_its_sheet() {
    let mut first = open_xlsx(&book("", &[])).unwrap();
    attributed(&mut first, &[("Data", "B2", "1450")]);
    let mut again = open_xlsx(&first.export(None).unwrap()).unwrap();
    let id = propose(
        &mut again,
        "Bo",
        &[("Data", "B2", "1500"), ("Data", "B3", "new")],
    );
    again
        .accept_attributed(&id, "2024-02-01T00:00:00Z")
        .unwrap();
    let saved = parts(&again.export(None).unwrap());
    let comments = each(
        &saved[THREADS],
        "threadedComment",
        &["ref", " id", "parentId"],
    );
    let [root, reply, other] = &comments[..] else {
        panic!("{comments:?}");
    };
    assert_eq!((&*root[0], &*root[2]), ("B2", ""));
    assert_eq!((&*reply[0], &reply[2]), ("B2", &root[1]));
    assert_eq!(reply[3], "Changed &quot;1,450&quot; to &quot;1,500&quot;");
    assert_eq!((&*other[0], &*other[2]), ("B3", ""));
    assert_eq!(saved[PEOPLE].matches("<person ").count(), 2);
    assert_eq!(saved[NOTES].matches("<comment ").count(), 2);
    assert!(
        saved[NOTES].contains(r#"<comment ref="B3" authorId="1""#),
        "{}",
        saved[NOTES]
    );
    assert_eq!(saved[BOXES].matches("<v:shapetype ").count(), 1);
    assert!(saved[BOXES].contains("_x0000_s1025") && saved[BOXES].contains("_x0000_s1026"));
    assert_eq!(saved[SHEET].matches("legacyDrawing").count(), 1);
    assert!(!saved.contains_key("xl/comments2.xml"));
}

#[test]
fn the_comments_move_with_their_cells_once_the_file_is_open() {
    let mut book = open_xlsx(&book("", &[])).unwrap();
    attributed(&mut book, &[("Data", "B2", "1450")]);
    let mut opened = Workbook::open(&book.export(None).unwrap()).unwrap();
    let rows = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 2,
    };
    opened.apply_ops(vec![rows], Default::default()).unwrap();
    let saved = parts(&opened.save().unwrap());
    assert_eq!(told(&saved)[0][0], "B4");
    assert!(saved[NOTES].contains(r#"<comment ref="B4""#));
    assert!(saved[BOXES].contains("<x:Row>3</x:Row><x:Column>1</x:Column>"));
}

const NOTED: &str = r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Eve</author></authors><commentList><comment ref="B2" authorId="0"><text><t>Check this</t></text></comment></commentList></comments>"#;
const NOTED_BOX: &str = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202"><br></v:shapetype><v:shape id="_x0000_s1030" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Anchor>2, 15, 1, 10, 4, 31, 5, 9</x:Anchor><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>"##;

fn noted() -> Vec<u8> {
    let relations = format!(
        r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId7" Type="{DOC}/comments" Target="../comments1.xml"/><Relationship Id="box" Type="{DOC}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"#
    );
    let types = parts(&book("", &[]))["[Content_Types].xml"].replace(
        "</Types>",
        &format!(r#"<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/{NOTES}" ContentType="{TYPES}.comments+xml"/></Types>"#),
    );
    let extra = [
        ("[Content_Types].xml", &*types),
        ("xl/worksheets/_rels/sheet1.xml.rels", &relations),
        (NOTES, NOTED),
        (BOXES, NOTED_BOX),
    ];
    book(r#"<legacyDrawing r:id="box"/>"#, &extra)
}

#[test]
fn a_cell_with_a_note_is_refused_and_the_note_of_another_cell_stays() {
    let source = noted();
    let mut book = open_xlsx(&source).unwrap();
    let id = propose(
        &mut book,
        "Ann Lee",
        &[("Data", "B3", "new"), ("Data", "B2", "1")],
    );
    let error = book.accept_attributed(&id, DATE).unwrap_err();
    assert_eq!(error.code, "NOTE_IN_CELL");
    assert!(
        error.message.starts_with("B2 already has a note"),
        "{}",
        error.message
    );
    assert_eq!(book.review(&id).unwrap().status, ProposalStatus::Pending);
    assert_eq!(parts(&book.export(None).unwrap()), parts(&source));

    attributed(&mut book, &[("Data", "B3", "new")]);
    let saved = parts(&book.export(None).unwrap());
    let kept = NOTED.split_once("</authors>").unwrap();
    assert!(saved[NOTES].starts_with(kept.0), "{}", saved[NOTES]);
    assert!(saved[NOTES].contains(&kept.1.replace("</commentList></comments>", "")));
    assert!(saved[NOTES].contains(r#"<comment ref="B3" authorId="1""#));
    assert!(saved[BOXES].starts_with(NOTED_BOX.strip_suffix("</xml>").unwrap()));
    assert!(saved[BOXES].contains("_x0000_s1031"));
    assert_eq!(saved[SHEET].matches("legacyDrawing").count(), 1);
    assert_eq!(
        told(&saved),
        [comment("B3", "Changed &quot;old&quot; to &quot;new&quot;")]
    );
}

#[test]
fn the_drawing_of_the_notes_stands_before_what_a_worksheet_has_behind_it() {
    let behind = [
        r#"<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>"#,
        r#"<extLst><ext uri="{0}" xmlns:a="urn:a"><a:legacyDrawing/></ext></extLst>"#,
    ];
    let mut book = open_xlsx(&book(&behind.concat(), &[])).unwrap();
    attributed(&mut book, &[("Data", "B2", "1")]);
    let saved = parts(&book.export(None).unwrap());
    let (before, after) = saved[SHEET].split_once("<legacyDrawing ").unwrap();
    assert!(
        before.contains("<pageMargins ") && before.ends_with("/>"),
        "{before}"
    );
    assert!(after.contains("<extLst>"), "{after}");
}

#[test]
fn a_comment_stands_as_long_as_its_cell_holds_what_the_proposal_typed() {
    let source = book("", &[]);
    let mut book = open_xlsx(&source).unwrap();
    attributed(&mut book, &[("Data", "B2", "1450")]);
    attributed(&mut book, &[("Data", "B2", "1500")]);
    let texts = |book: &XlsxAgentWorkbook| told(&parts(&book.export(None).unwrap()));
    let [first, second] = [("1,200", "1,450"), ("1,450", "1,500")].map(|(old, new)| {
        comment(
            "B2",
            &format!("Changed &quot;{old}&quot; to &quot;{new}&quot;"),
        )
    });
    assert_eq!(texts(&book), std::slice::from_ref(&second));
    let undo = |book: &mut XlsxAgentWorkbook| {
        assert!(
            book.workbook_mut()
                .undo(Default::default())
                .unwrap()
                .applied
        );
    };
    undo(&mut book);
    assert_eq!(texts(&book), [first]);
    undo(&mut book);
    let without = parts(&book.export(None).unwrap());
    assert!(
        [THREADS, NOTES, BOXES, PEOPLE]
            .iter()
            .all(|path| !without.contains_key(*path))
    );
    book.workbook_mut().redo(Default::default()).unwrap();
    book.workbook_mut().redo(Default::default()).unwrap();
    assert_eq!(texts(&book), [second]);
    let cell = CellRef::parse_a1("B2").unwrap();
    book.workbook_mut()
        .edit_cell(SheetId(0), cell, "9", Default::default())
        .unwrap();
    assert!(texts(&book).is_empty());
}

#[test]
fn comments_follow_a_renamed_sheet_and_go_back_with_a_checkpoint() {
    let mut book = open_xlsx(&book("", &[])).unwrap();
    let clean = book.checkpoint().unwrap();
    attributed(&mut book, &[("Data", "B2", "1450")]);
    let noted = book.checkpoint().unwrap();
    let rename = Op::RenameSheet {
        sheet: SheetId(0),
        name: "A<B".into(),
    };
    book.workbook_mut()
        .apply_ops(vec![rename], Default::default())
        .unwrap();
    assert_eq!(told(&parts(&book.export(None).unwrap())).len(), 1);
    book.restore(&clean.id).unwrap();
    assert!(!parts(&book.export(None).unwrap()).contains_key(THREADS));
    book.restore(&noted.id).unwrap();
    assert_eq!(told(&parts(&book.export(None).unwrap())).len(), 1);
    let id = propose(&mut book, "Bo", &[("Data", "B3", "x")]);
    let preview = parts(&book.export(Some(&id)).unwrap());
    assert_eq!(told(&preview), told(&parts(&book.export(None).unwrap())));
}

#[test]
fn a_change_that_changes_nothing_gets_no_comment_and_two_values_that_look_alike_are_told_apart() {
    let mut book = open_xlsx(&book("", &[])).unwrap();
    attributed(
        &mut book,
        &[("Data", "B2", "1200.25"), ("Data", "B3", "old")],
    );
    let saved = parts(&book.export(None).unwrap());
    assert_eq!(
        told(&saved),
        [comment(
            "B2",
            "Changed &quot;1200&quot; to &quot;1200.25&quot;"
        )]
    );
}

#[test]
fn equal_workbooks_with_equal_changes_are_saved_the_same() {
    let save = || {
        let mut book = open_xlsx(&book("", &[])).unwrap();
        attributed(&mut book, &[("Data", "B2", "1450"), ("R&D", "C3", "x")]);
        book.export(None).unwrap()
    };
    assert_eq!(save(), save());
}

#[test]
fn an_invalid_date_an_unknown_proposal_and_a_shared_workbook_are_refused() {
    let source = book("", &[]);
    let mut book = open_xlsx(&source).unwrap();
    let id = propose(&mut book, "Ann Lee", &[("Data", "B2", "1")]);
    for date in [
        "",
        "2024-01-31",
        "2024-01-31T09:30:00",
        "2023-02-29T00:00:00Z",
    ] {
        assert_eq!(
            book.accept_attributed(&id, date).unwrap_err().code,
            "INVALID_ARGUMENT"
        );
        assert_eq!(book.review(&id).unwrap().status, ProposalStatus::Pending);
    }
    assert_eq!(
        book.accept_attributed("proposal9", DATE).unwrap_err().code,
        "UNKNOWN_PROPOSAL"
    );
    let mut shared = attach_xlsx(Workbook::open_collaborative(&source, 7).unwrap());
    let id = propose(&mut shared, "Ann Lee", &[("Data", "B2", "1")]);
    assert_eq!(
        shared.accept_attributed(&id, DATE).unwrap_err().code,
        "SHARED_FILE"
    );
}

fn structure(book: &mut XlsxAgentWorkbook, op: Op) {
    let done = book.workbook_mut().apply_ops(vec![op], Default::default());
    assert!(done.unwrap().applied);
}

fn saved(book: &XlsxAgentWorkbook) -> Parts {
    let bytes = book.export(None).unwrap();
    Workbook::open(&bytes).unwrap();
    parts(&bytes)
}

fn cells(book: &XlsxAgentWorkbook) -> Vec<String> {
    let told = told(&saved(book)).into_iter();
    told.map(|[cell, ..]| cell).collect()
}

#[test]
fn a_comment_goes_where_its_cell_goes_before_the_file_is_saved() {
    let sheet = SheetId(0);
    let mut book = open_xlsx(&noted()).unwrap();
    attributed(&mut book, &[("Data", "C2", "9"), ("Data", "B3", "new")]);
    structure(
        &mut book,
        Op::InsertRows {
            sheet,
            at: 0,
            count: 2,
        },
    );
    let now = saved(&book);
    let expected = [
        comment("C4", "Changed &quot;5&quot; to &quot;9&quot;"),
        comment("B5", "Changed &quot;old&quot; to &quot;new&quot;"),
    ];
    assert_eq!(told(&now), expected);
    let kept = r#"<comment ref="B4" authorId="0">"#;
    assert!(now[NOTES].contains(kept), "{}", now[NOTES]);
    let place = "<x:Row>4</x:Row><x:Column>1</x:Column>";
    assert!(now[BOXES].contains(place), "{}", now[BOXES]);
    structure(
        &mut book,
        Op::InsertCols {
            sheet,
            at: 1,
            count: 1,
        },
    );
    assert_eq!(cells(&book), ["D4", "C5"]);
    structure(
        &mut book,
        Op::DeleteRows {
            sheet,
            at: 4,
            count: 1,
        },
    );
    assert_eq!(cells(&book), ["D4"]);
    let undo = |book: &mut XlsxAgentWorkbook| {
        assert!(
            book.workbook_mut()
                .undo(Default::default())
                .unwrap()
                .applied
        );
    };
    undo(&mut book);
    assert_eq!(cells(&book), ["D4", "C5"]);
    undo(&mut book);
    undo(&mut book);
    assert_eq!(cells(&book), ["C2", "B3"]);
    undo(&mut book);
    assert!(cells(&book).is_empty());
}

/// A new row rewrites formulas: then the formula of the proposal looks like one of somebody else.
#[test]
fn a_formula_never_carries_the_name_of_somebody_who_did_not_type_it() {
    let row = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    let accept = |book: &mut XlsxAgentWorkbook, author: &str, input: &str| {
        let id = propose(book, author, &[("Data", "B4", input)]);
        let hint = book.accept_attributed(&id, DATE).unwrap().hint.unwrap();
        let expected = "The comments on sheet:0!B4 stand until rows, columns, sheets, merged cells, \
                        links, filters or names change.";
        assert_eq!(hint, expected);
    };
    let mut book = open_xlsx(&book("", &[])).unwrap();
    accept(&mut book, "Ann Lee", "=B3*2");
    assert_eq!(cells(&book), ["B4"]);
    accept(&mut book, "Bo", "=B2*2");
    assert_eq!(cells(&book), ["B4"]);
    let now = saved(&book);
    let [bo] = &each(&now[PEOPLE], "person", &["displayName", "id"])[..] else {
        panic!("{}", now[PEOPLE]);
    };
    assert_eq!(bo[0], "Bo");
    let expected = [
        bo[1].clone(),
        "Changed &quot;=B3*2&quot; to &quot;=B2*2&quot;".to_owned(),
    ];
    let threads = each(&now[THREADS], "threadedComment", &["personId"]);
    assert_eq!(threads, [expected]);
    structure(&mut book, row.clone());
    assert!(cells(&book).is_empty());
    accept_other(&mut book, "=B4*9");
    assert!(cells(&book).is_empty());
}

fn accept_other(book: &mut XlsxAgentWorkbook, input: &str) {
    let at = CellRef::parse_a1("B5").unwrap();
    book.workbook_mut()
        .edit_cell(SheetId(0), at, input, Default::default())
        .unwrap();
}

#[test]
fn a_comment_stays_on_its_sheet_and_goes_with_it() {
    let mut book = open_xlsx(&book("", &[])).unwrap();
    attributed(&mut book, &[("Data", "B2", "1450")]);
    let at = CellRef::parse_a1("B2").unwrap();
    book.workbook_mut()
        .edit_cell(SheetId(1), at, "1450", Default::default())
        .unwrap();
    let related = |book: &XlsxAgentWorkbook, sheet: u32| {
        let relations = format!("xl/worksheets/_rels/sheet{sheet}.xml.rels");
        saved(book)
            .get(&relations)
            .is_some_and(|xml| xml.contains("threadedComment"))
    };
    structure(
        &mut book,
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Sales".into(),
        },
    );
    structure(&mut book, Op::MoveSheet { from: 0, to: 1 });
    assert!(related(&book, 1) && !related(&book, 2));
    structure(&mut book, Op::RemoveSheet { index: 1 });
    let left = saved(&book);
    assert!(
        !left.keys().any(|path| path.contains("threadedComment")),
        "{:?}",
        left.keys()
    );
    book.workbook_mut().undo(Default::default()).unwrap();
    assert!(!related(&book, 2));
}

#[test]
fn a_comment_on_a_newer_cell_never_stands_on_another() {
    let mut book = open_xlsx(&book("", &[])).unwrap();
    let accept = |book: &mut XlsxAgentWorkbook, edits: &[(&str, &str, &str)]| {
        let id = propose(book, "Ann Lee", edits);
        book.accept_attributed(&id, DATE).unwrap().hint
    };
    assert_eq!(accept(&mut book, &[("Data", "B2", "1450")]), None);
    structure(
        &mut book,
        Op::AddSheet {
            index: 2,
            name: "New".into(),
        },
    );
    let hint = accept(&mut book, &[("New", "A1", "7"), ("Data", "B3", "new")]).unwrap();
    assert!(
        hint.contains("!A1 stand until rows, columns, sheets,"),
        "{hint}"
    );
    let comments = |book: &XlsxAgentWorkbook| -> usize {
        let parts = saved(book);
        let threads = parts
            .iter()
            .filter(|(path, _)| path.contains("threadedComments/"));
        threads
            .map(|(_, xml)| xml.matches("<threadedComment ").count())
            .sum()
    };
    assert_eq!(comments(&book), 3);
    structure(
        &mut book,
        Op::InsertRows {
            sheet: SheetId(2),
            at: 0,
            count: 1,
        },
    );
    let at = CellRef::parse_a1("A1").unwrap();
    book.workbook_mut()
        .edit_cell(SheetId(2), at, "7", Default::default())
        .unwrap();
    assert_eq!(comments(&book), 2);
    assert_eq!(cells(&book), ["B2", "B3"]);
}

#[test]
fn a_box_binds_the_prefixes_its_drawing_binds_on_each_shape() {
    let names = r#" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel""#;
    let mut all = parts(&noted());
    let local = all[BOXES].replacen(names, "", 1);
    let local = local.replace("<v:shapetype ", &format!("<v:shapetype{names} "));
    all.insert(
        BOXES.into(),
        local.replace("<v:shape ", &format!("<v:shape{names} ")),
    );
    let all: Vec<_> = all
        .into_iter()
        .map(|(path, xml)| (path, xml.into_bytes()))
        .collect();
    for (source, bound) in [(ooxml_opc::rezip_parts(&all).unwrap(), 2), (noted(), 0)] {
        let mut book = open_xlsx(&source).unwrap();
        attributed(&mut book, &[("Data", "B3", "new")]);
        let boxes = &saved(&book)[BOXES];
        assert_eq!(boxes.matches("<v:shape ").count(), 2, "{boxes}");
        assert_eq!(
            boxes.matches(&format!("<v:shape{names} id=")).count(),
            bound,
            "{boxes}"
        );
    }
}

#[test]
fn a_zero_its_format_hides_is_told_as_a_zero() {
    let mut book = open_xlsx(&book("", &[])).unwrap();
    attributed(&mut book, &[("Data", "C2", "0")]);
    let expected = comment("C2", "Changed &quot;5&quot; to &quot;0&quot;");
    assert_eq!(told(&saved(&book)), [expected]);
}
