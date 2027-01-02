//! A replacement of many places: as typing over each of them, in one step, or not at all.
use std::sync::Arc;

use docx_edit::session::{EditSessionCore, Host};
use serde_json::{Value, json};

const DATE: &str = "2026-02-01T00:00:00Z";

fn session(client: u64) -> EditSessionCore {
    EditSessionCore::new(
        client,
        Host::new(Arc::new(|| 0), Arc::new(move || client), Arc::new(|| 0.0)),
    )
}

fn open(body: &str) -> EditSessionCore {
    let part = |name: &str, text: &str| (name.to_owned(), text.as_bytes().to_vec());
    let bytes = ooxml_opc::rezip_parts(&[
        part("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#),
        part("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
        part("word/document.xml", &format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:sectPr/></w:body></w:document>"#)),
    ])
    .unwrap();
    let session = session(7);
    session.seed_from_docx(&bytes, None).unwrap();
    session
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn para(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn tracked(kind: &str, text: &str) -> String {
    let tag = if kind == "del" { "delText" } else { "t" };
    format!(
        r#"<w:{kind} w:id="9" w:author="Ada" w:date="{DATE}"><w:r><w:{tag}>{text}</w:{tag}></w:r></w:{kind}>"#
    )
}

fn control(lock: &str, text: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="5"/>{lock}</w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        para(&run(text))
    )
}

/// Every place `query` stands at, story by story.
fn places(session: &EditSessionCore, query: &str) -> Vec<Value> {
    session
        .story_ids()
        .iter()
        .flat_map(|story| {
            let request = json!({"text": query, "within": {"kind": "story", "story": story}, "view": "accepted", "limit": 10000});
            let found: Value = serde_json::from_str(&session.find_text_json(&request.to_string()).unwrap()).unwrap();
            found["matches"].as_array().into_iter().flatten().map(|hit| hit["range"].clone()).collect::<Vec<_>>()
        })
        .collect()
}

fn replace(session: &EditSessionCore, targets: Vec<Value>, text: &str, suggest: bool) -> Value {
    let mut request = json!({"expectVersion": session.version(), "targets": targets, "text": text});
    if suggest {
        request["suggest"] = json!({"author": "Ben", "date": DATE});
    }
    serde_json::from_str(&session.replace_places_json(&request.to_string()).unwrap()).unwrap()
}

/// All that the document holds, story by story, with equally formatted neighbours as one text.
fn content(session: &EditSessionCore) -> Vec<Value> {
    session
        .story_ids()
        .iter()
        .map(|story| {
            let segments: Vec<Value> =
                serde_json::from_str(&session.story_segments(story).unwrap()).unwrap();
            let mut joined: Vec<Value> = Vec::new();
            for segment in segments {
                match joined.last_mut() {
                    Some(last)
                        if segment["kind"] == "text"
                            && last["kind"] == "text"
                            && last["attributes"] == segment["attributes"] =>
                    {
                        let text =
                            [&last["text"], &segment["text"]].map(|text| text.as_str().unwrap());
                        last["text"] = json!(text.concat());
                    }
                    _ => joined.push(segment),
                }
            }
            json!(joined)
        })
        .collect()
}

/// The text that is shown, and the text struck out.
fn texts(session: &EditSessionCore) -> (String, String) {
    let (mut shown, mut struck) = (String::new(), String::new());
    for segment in content(session)
        .iter()
        .flat_map(|story| story.as_array().unwrap())
    {
        let text = segment["text"].as_str().unwrap_or_default();
        let deleted = !segment["attributes"]["del"].is_null();
        if deleted { &mut struck } else { &mut shown }.push_str(text);
    }
    (shown, struck)
}

fn count(text: &str, needle: &str) -> usize {
    text.matches(needle).count()
}

#[test]
fn more_places_than_a_batch_holds_are_one_step() {
    let lines: String = (0..1000)
        .map(|line| para(&run(&format!("Line {line}: a zebra"))))
        .collect();
    for body in [lines, para(&run(&"zebra, ".repeat(1000)))] {
        for suggest in [false, true] {
            let session = open(&body);
            let before = content(&session);
            let done = replace(&session, places(&session, "zebra"), "tiger", suggest);
            assert_eq!(
                (
                    &done["ok"],
                    &done["applied"],
                    &done["replaced"],
                    &done["kept"]
                ),
                (&json!(true), &json!(true), &json!(1000), &json!(0)),
                "{done}"
            );
            let (shown, struck) = texts(&session);
            assert_eq!((count(&shown, "tiger"), count(&shown, "zebra")), (1000, 0));
            assert_eq!(count(&struck, "zebra"), if suggest { 1000 } else { 0 });
            assert!(session.undo());
            assert_eq!(content(&session), before);
            assert!(!session.undo());
        }
    }
}

#[test]
fn tracked_changes_are_replaced_and_deleted_text_stays() {
    let body = [
        para(&run("plain zebra")),
        para(&(run("inserted ") + &tracked("ins", "zebra"))),
        para(&(run("half ze") + &tracked("ins", "bra"))),
        para(&(run("deleted ") + &tracked("del", "zebra"))),
    ]
    .concat();
    for (suggest, struck) in [(false, "zebra"), (true, "zebrazebrazebrazebra")] {
        let session = open(&body);
        let done = replace(&session, places(&session, "zebra"), "tiger", suggest);
        assert_eq!(
            (&done["replaced"], &done["kept"]),
            (&json!(3), &json!(0)),
            "{done}"
        );
        let shown = "plain tigerinserted tigerhalf tigerdeleted ";
        assert_eq!(texts(&session), (shown.to_owned(), struck.to_owned()));
    }
}

#[test]
fn places_in_a_locked_control_stay() {
    let locked = control(r#"<w:lock w:val="contentLocked"/>"#, "locked zebra");
    let body = [
        para(&run("a zebra")),
        locked.clone(),
        control("", "open zebra"),
        para(""),
    ]
    .concat();
    let session = open(&body);
    let done = replace(&session, places(&session, "zebra"), "tiger", false);
    assert_eq!(
        (&done["applied"], &done["replaced"], &done["kept"]),
        (&json!(true), &json!(2), &json!(1)),
        "{done}"
    );
    let (shown, _) = texts(&session);
    assert!(
        ["a tiger", "locked zebra", "open tiger"]
            .iter()
            .all(|text| shown.contains(text)),
        "{shown}"
    );

    let session = open(&(locked + &para("")));
    let version = session.version();
    let done = replace(&session, places(&session, "zebra"), "tiger", false);
    assert_eq!(
        (
            &done["ok"],
            &done["applied"],
            &done["replaced"],
            &done["kept"]
        ),
        (&json!(true), &json!(false), &json!(0), &json!(1)),
        "{done}"
    );
    assert_eq!(session.version(), version);
}

/// Like `places`, also in tracked rows and controls, which programs cannot read. For texts without
/// pending changes of their own.
fn shown_places(session: &EditSessionCore, query: &str) -> Vec<Value> {
    let mut places = Vec::new();
    for story in session.story_ids() {
        let paragraphs: Value = serde_json::from_str(&session.paragraphs(&story).unwrap()).unwrap();
        for paragraph in paragraphs.as_array().unwrap() {
            let id = &paragraph["paraId"];
            for (at, _) in paragraph["text"].as_str().unwrap().match_indices(query) {
                places.push(json!({
                    "story": story, "view": "accepted",
                    "start": {"paraId": id, "offset": at}, "end": {"paraId": id, "offset": at + query.len()},
                }));
            }
        }
    }
    places
}

/// Content controls around one another, outermost first, each with a line of its own.
fn nested(locks: &[&str]) -> String {
    let Some((lock, inner)) = locks.split_first() else {
        return String::new();
    };
    let lock = match *lock {
        "" => String::new(),
        "group" => "<w:group/>".to_owned(),
        lock => format!(r#"<w:lock w:val="{lock}"/>"#),
    };
    let line = para(&run(&format!("zebra {}", inner.len())));
    format!(
        "<w:sdt><w:sdtPr>{lock}</w:sdtPr><w:sdtContent>{line}{}{line}</w:sdtContent></w:sdt>",
        nested(inner)
    )
}

/// A table of two rows, with the properties of the first `row` and its first `cell`.
fn table(row: &str, cell: &str, content: &str) -> String {
    let cells = format!("<w:tc><w:tcPr>{cell}</w:tcPr>{content}</w:tc>");
    let plain = format!("<w:tc>{}</w:tc>", para(&run("zebra beside")));
    format!(
        "<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:trPr>{row}</w:trPr>{cells}{plain}</w:tr><w:tr>{plain}{plain}</w:tr></w:tbl>"
    )
}

/// Replaces every match of `body` and compares each with a letter typed there by the same person.
/// Returns how many were replaced and how many stayed.
fn as_typing(body: &str) -> (usize, usize) {
    let body = [
        para(&run("first zebra")),
        body.to_owned(),
        para(&run("last zebra")),
    ]
    .concat();
    let (mut replaced, mut stayed) = (0, 0);
    for suggest in [false, true] {
        let session = open(&body);
        let targets = shown_places(&session, "zebra");
        let can_type: Vec<bool> = targets
            .iter()
            .map(|place| {
                let (start, other) = (&place["start"], open(&body));
                let author = suggest.then(|| ("Ben".to_owned(), DATE.to_owned())).unzip();
                let offset = start["offset"].as_u64().unwrap() as u32;
                let typed = other.insert_text(
                    place["story"].as_str().unwrap(),
                    start["paraId"].as_str().unwrap(),
                    offset,
                    "x",
                    author.0,
                    author.1,
                );
                typed.is_ok()
            })
            .collect();
        let mut expected = shown_lines(&session);
        for (place, _) in targets
            .iter()
            .zip(&can_type)
            .filter(|(_, can_type)| **can_type)
        {
            let (_, line) = expected
                .iter_mut()
                .find(|(id, _)| id == place["start"]["paraId"].as_str().unwrap())
                .unwrap();
            *line = line.replacen("zebra", "tiger", 1);
        }
        let done = replace(&session, targets, "tiger", suggest);
        let typed = can_type.iter().filter(|can_type| **can_type).count();
        assert_eq!(
            (&done["ok"], &done["replaced"], &done["kept"]),
            (&json!(true), &json!(typed), &json!(can_type.len() - typed)),
            "{body} suggesting {suggest}: {done}"
        );
        assert_eq!(
            shown_lines(&session),
            expected,
            "{body} suggesting {suggest}"
        );
        replaced += typed;
        stayed += can_type.len() - typed;
    }
    (replaced, stayed)
}

#[test]
fn what_a_person_can_type_into_is_replaced_and_nothing_else() {
    const LOCKS: [&str; 5] = [
        "",
        "contentLocked",
        "sdtLocked",
        "sdtContentLocked",
        "group",
    ];
    let (mut replaced, mut stayed) = (0, 0);
    let mut count = |body: &str| {
        let (typed, kept) = as_typing(body);
        replaced += typed;
        stayed += kept;
        (typed, kept)
    };
    for outer in LOCKS {
        for middle in LOCKS {
            count(&nested(&[outer, middle]));
            count(&table("", "", &nested(&[outer, middle])));
            for inner in LOCKS {
                count(&nested(&[outer, middle, inner]));
            }
        }
    }
    assert_eq!(count(&nested(&["contentLocked", ""])), (8, 4));
    assert_eq!(count(&nested(&["", "contentLocked"])), (8, 4));
    assert!(replaced > 800 && stayed > 500, "{replaced} {stayed}");
}

#[test]
fn controls_without_a_line_between_them_are_told_apart() {
    let around = |lock: &str, content: &str| {
        format!("<w:sdt><w:sdtPr>{lock}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>")
    };
    let (lock, line) = (r#"<w:lock w:val="contentLocked"/>"#, para(&run("zebra")));
    let deep = around(r#"<w:lock w:val="sdtContentLocked"/>"#, &line);
    let field = around("", &format!("{line}{deep}"));
    let body = around(lock, &format!("{line}{field}")) + &around("", &line);
    assert_eq!(as_typing(&body), (8, 4));
}

#[test]
fn contents_that_end_in_a_table_or_a_control_can_be_replaced() {
    let line = para(&run("zebra"));
    for end in [table("", "", &line), control("", "zebra")] {
        let around = format!("<w:sdt><w:sdtPr/><w:sdtContent>{line}{end}</w:sdtContent></w:sdt>");
        let (typed, stayed) = as_typing(&around);
        assert!(typed > 6 && stayed == 0, "{typed} {stayed}");
    }
}

#[test]
fn a_tracked_table_row_or_cell_does_not_keep_the_others_from_being_replaced() {
    let mut in_changes = 0;
    for author in ["Ada", "Ben"] {
        let mark = format!(r#"w:id="21" w:author="{author}" w:date="{DATE}""#);
        let line = para(&run("zebra inside"));
        for kind in ["ins", "del"] {
            let row = format!("<w:{kind} {mark}/>");
            let changed = table(&row, "", &line);
            in_changes += as_typing(&changed).0;
            let session = open(&changed);
            assert!(shown_places(&session, "zebra").len() > places(&session, "zebra").len());
            as_typing(&table(&row, "", &nested(&["contentLocked", ""])));
            let cell = if kind == "ins" { "cellIns" } else { "cellDel" };
            as_typing(&table("", &format!("<w:{cell} {mark}/>"), &line));
            let range = if kind == "ins" {
                "customXmlInsRange"
            } else {
                "customXmlDelRange"
            };
            as_typing(&format!(
                r#"<w:{range}Start {mark}/>{}<w:{range}End w:id="21"/>"#,
                nested(&[""])
            ));
        }
    }
    let passage = format!(
        r#"<w:p><w:permStart w:id="1" w:edGrp="everyone"/>{}<w:permEnd w:id="1"/></w:p>{}"#,
        run("zebra in a passage"),
        para(&run("zebra outside"))
    );
    as_typing(&passage);
    assert!(in_changes > 0);
}

/// Two controls that name one story, the first one open, belong to a damaged file.
#[test]
fn text_that_two_controls_hold_stays_and_the_rest_is_replaced() {
    let lock = r#"<w:lock w:val="contentLocked"/>"#;
    let body = [
        control("", "shared zebra"),
        control(lock, "other zebra"),
        para(&run("zebra")),
    ];
    let session = open(&body.concat());
    let targets = shown_places(&session, "zebra");
    let shared = targets
        .iter()
        .find(|place| place["story"] == "body:sdt0")
        .unwrap();
    let second = json!([{"op": "setEmbedAttr", "index": 1, "key": "story", "value": "body:sdt0"}]);
    session.apply_raw_ops("body", &second.to_string()).unwrap();
    let targets = vec![
        shared.clone(),
        targets
            .iter()
            .find(|place| place["story"] == "body")
            .unwrap()
            .clone(),
    ];
    let done = replace(&session, targets, "tiger", false);
    assert_eq!(
        (&done["ok"], &done["replaced"], &done["kept"]),
        (&json!(true), &json!(1), &json!(1)),
        "{done}"
    );
    assert!(
        session
            .paragraphs("body:sdt0")
            .unwrap()
            .contains("shared zebra")
    );
}

/// No search finds a place that reaches over a control in its line, but a program can name one.
#[test]
fn a_place_over_a_control_in_its_line_stays_whatever_the_lock_and_the_rest_is_replaced() {
    let controls = |session: &EditSessionCore| -> Vec<Value> {
        let stories = content(session);
        let segments = stories.iter().flat_map(|story| story.as_array().unwrap());
        let controls = segments.filter(|segment| segment["kind"] == "embed");
        controls.cloned().collect()
    };
    for lock in ["", "sdtLocked", "contentLocked", "sdtContentLocked"] {
        for suggest in [false, true] {
            let inline = format!(
                r#"<w:sdt><w:sdtPr><w:id w:val="5"/><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
                run("inside")
            )
            .replace(r#"<w:lock w:val=""/>"#, "");
            let line = para(&format!("{}{inline}{}", run("zebra "), run(" zebra")));
            let session = open(&format!("{}{line}", para(&run("a zebra"))));
            let before = controls(&session);
            assert_eq!(before.len(), 1);
            let found = places(&session, "zebra");
            let mut over = found[1].clone();
            over["end"] = found[2]["end"].clone();
            let done = replace(&session, vec![found[0].clone(), over], "tiger", suggest);
            assert_eq!(
                (&done["ok"], &done["replaced"], &done["kept"]),
                (&json!(true), &json!(1), &json!(1)),
                "{lock} {done}"
            );
            let (shown, _) = texts(&session);
            assert_eq!((count(&shown, "tiger"), count(&shown, "zebra")), (1, 2));
            assert_eq!(controls(&session), before, "{lock}");
        }
    }
}

#[test]
fn a_replacement_that_cannot_be_made_changes_nothing() {
    let session = open(&[para(&run("zebra zebra")), para(&run("zebra"))].concat());
    let (before, version) = (content(&session), session.version());
    let all = places(&session, "zebra");
    let mut missing = all[2].clone();
    for end in ["start", "end"] {
        missing[end]["paraId"] = json!("0ABCDEF0");
    }
    for (targets, text, code) in [
        (vec![all[0].clone(), missing], "tiger", "missing-target"),
        (
            vec![all[1].clone(), all[2].clone(), all[1].clone()],
            "tiger",
            "overlapping-steps",
        ),
        (all.clone(), "ti\nger", "invalid-step"),
        (vec![all[0].clone(); 10_001], "tiger", "limit-exceeded"),
    ] {
        let done = replace(&session, targets, text, false);
        assert_eq!(
            (&done["ok"], &done["failure"]["code"]),
            (&json!(false), &json!(code)),
            "{done}"
        );
    }
    let stale = json!({"expectVersion": "0:0", "targets": all, "text": "tiger"});
    let done: Value =
        serde_json::from_str(&session.replace_places_json(&stale.to_string()).unwrap()).unwrap();
    assert_eq!(done["failure"]["code"], "stale-version");
    assert_eq!((content(&session), session.version()), (before, version));
    assert!(!session.undo());
}

/// A line whose mark `author` suggests to delete: it is shown joined with the next one.
fn joined(author: &str, content: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:rPr><w:del w:id="9" w:author="{author}" w:date="{DATE}"/></w:rPr></w:pPr>{content}</w:p>"#
    )
}

/// A run whose formatting is a suggestion.
fn reformatted(text: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:b/><w:rPrChange w:id="9" w:author="Ada" w:date="{DATE}"><w:rPr/></w:rPrChange></w:rPr><w:t>{text}</w:t></w:r>"#
    )
}

#[test]
fn places_beside_pending_changes_that_are_not_shown_stay() {
    for body in [
        joined("Ada", &run("x")) + &para(&run("zebra!")),
        joined("Ada", &run("a zebra")) + &para(&run("y")),
        para(&(run("z") + &tracked("del", "ebra") + &run("ebra"))),
        para(&reformatted("zebra")),
    ] {
        for suggest in [false, true] {
            let session = open(&(body.clone() + &para(&run("and a zebra"))));
            let before = content(&session);
            let targets = places(&session, "zebra");
            assert_eq!(targets.len(), 2, "{body}");
            let done = replace(&session, targets[..1].to_vec(), "tiger", suggest);
            assert_eq!(
                (&done["applied"], &done["kept"]),
                (&json!(false), &json!(1)),
                "{body} {done}"
            );
            assert_eq!(content(&session), before);
            let done = replace(&session, targets, "tiger", suggest);
            assert_eq!(
                (&done["replaced"], &done["kept"]),
                (&json!(1), &json!(1)),
                "{body} {done}"
            );
            assert!(texts(&session).0.contains("and a tiger"), "{body}");
        }
    }
}

/// The text shown in each line, by its id.
fn shown_lines(session: &EditSessionCore) -> Vec<(String, String)> {
    let mut lines = Vec::new();
    for story in content(session) {
        let mut line = String::new();
        for segment in story.as_array().unwrap() {
            if segment["kind"] == "pilcrow" {
                lines.push((
                    segment["paraId"].as_str().unwrap().to_owned(),
                    std::mem::take(&mut line),
                ));
            } else if segment["attributes"]["del"].is_null() {
                line.push_str(segment["text"].as_str().unwrap_or_default());
            }
        }
    }
    lines
}

/// `content` without the numbers of the changes, which are counted in the order of the edits.
fn unnumbered(session: &EditSessionCore) -> Vec<Value> {
    let mut content = content(session);
    for segment in content
        .iter_mut()
        .flat_map(|story| story.as_array_mut().unwrap())
    {
        for mark in ["ins", "del"] {
            if let Some(change) = segment["attributes"]
                .get_mut(mark)
                .and_then(Value::as_object_mut)
            {
                change.remove("id");
            }
        }
    }
    content
}

/// What the single edits of a batch say to `places`, or make of them.
fn edits(
    session: &EditSessionCore,
    places: &[&Value],
    text: &str,
    suggest: bool,
    make: bool,
) -> Value {
    let steps: Vec<Value> = places
        .iter()
        .map(|place| {
            let mut target = (*place).clone();
            target["kind"] = json!("range");
            let mut step = json!({"op": "replaceText", "target": target, "text": text});
            if suggest {
                step["suggest"] = json!({"author": "Ben", "date": DATE});
            }
            step
        })
        .collect();
    let request =
        json!({"expectVersion": session.version(), "history": "separate", "steps": steps})
            .to_string();
    let answer = if make {
        session.apply_edits_json(&request)
    } else {
        session.validate_edits_json(&request)
    };
    serde_json::from_str(&answer.unwrap()).unwrap()
}

/// A document of up to six lines with the pending changes of two people.
fn reviewed(next: &mut impl FnMut(u32) -> u32, insertions: bool) -> String {
    let mut body = String::new();
    for _ in 0..1 + next(6) {
        let mut line = String::new();
        for _ in 0..1 + next(6) {
            let text =
                ["zebra", "ze", "bra", " a ", "zebrazebra", "\u{1F600}zebra"][next(6) as usize];
            let author = ["Ada", "Ben"][next(2) as usize];
            line += &match next(8) {
                0 if insertions => tracked("ins", text).replace("Ada", author),
                1 | 2 => tracked("del", text).replace("Ada", author),
                3 => format!(
                    "<w:r><w:rPr><w:b/><w:i/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>"
                ),
                4 if next(3) == 0 => reformatted(text),
                _ => run(text),
            };
        }
        body += &if next(5) == 0 {
            joined(["Ada", "Ben"][next(2) as usize], &line)
        } else {
            para(&line)
        };
    }
    body + &para(&run("end"))
}

const REPLACEMENTS: [(&str, bool); 5] = [
    ("tiger", false),
    ("", false),
    ("zebra's", false),
    ("tiger", true),
    ("", true),
];

fn numbers(mut state: u32) -> impl FnMut(u32) -> u32 {
    move |below| {
        state = state.wrapping_mul(1_103_515_245).wrapping_add(12_345);
        (state >> 16) % below
    }
}

#[test]
fn without_insertions_exactly_the_places_a_batch_takes_are_replaced_as_it_does() {
    let mut next = numbers(7);
    let (mut taken, mut stayed) = (0, 0);
    for _ in 0..200 {
        let body = reviewed(&mut next, false);
        for (text, suggest) in REPLACEMENTS {
            let (many, batch) = (open(&body), open(&body));
            let targets = places(&many, "zebra");
            let accepted: Vec<&Value> = targets
                .iter()
                .filter(|place| {
                    let said = edits(&batch, &[*place], text, suggest, false);
                    let code = said["failure"]["code"].as_str();
                    assert!(
                        matches!(
                            code,
                            None | Some("tracked-revision-conflict" | "invalid-step")
                        ),
                        "{body} {said}"
                    );
                    code.is_none()
                })
                .collect();
            let done = replace(&many, targets.clone(), text, suggest);
            assert_eq!(
                (&done["replaced"], &done["kept"]),
                (
                    &json!(accepted.len()),
                    &json!(targets.len() - accepted.len())
                ),
                "{body} by {text:?}, suggesting {suggest}: {done}"
            );
            if !accepted.is_empty() {
                let made = edits(&batch, &accepted, text, suggest, true);
                assert_eq!(made["applied"], json!(true), "{body} {made}");
            }
            assert_eq!(
                unnumbered(&many),
                unnumbered(&batch),
                "{body} by {text:?}, suggesting {suggest}"
            );
            taken += accepted.len();
            stayed += targets.len() - accepted.len();
        }
    }
    assert!(taken > 500 && stayed > 200, "{taken} {stayed}");
}

#[test]
fn inserted_text_is_replaced_and_no_pending_change_is_lost() {
    let mut next = numbers(11);
    let mut inserted = 0;
    for _ in 0..150 {
        let body = reviewed(&mut next, true);
        for (text, suggest) in REPLACEMENTS {
            let many = open(&body);
            let targets = places(&many, "zebra");
            let (mut expected, struck) = (shown_lines(&many), texts(&many).1);
            let mut kept = 0;
            for target in targets.iter().rev() {
                let refused = edits(&many, &[target], text, suggest, false)["ok"] != json!(true);
                let alone = open(&body);
                if refused
                    && replace(&alone, vec![target.clone()], text, suggest)["kept"] == json!(1)
                {
                    kept += 1;
                    continue;
                }
                let line = target["start"]["paraId"].as_str().unwrap();
                let (_, shown) = expected.iter_mut().find(|(id, _)| id == line).unwrap();
                let units: Vec<u16> = shown.encode_utf16().collect();
                let at = |end: &str| target[end]["offset"].as_u64().unwrap() as usize;
                assert_eq!(
                    String::from_utf16(&units[at("start")..at("end")]).unwrap(),
                    "zebra",
                    "{body}"
                );
                *shown = String::from_utf16(&units[..at("start")]).unwrap()
                    + text
                    + &String::from_utf16(&units[at("end")..]).unwrap();
                inserted += usize::from(refused);
            }
            let done = replace(&many, targets, text, suggest);
            assert_eq!(done["kept"], json!(kept), "{body} {done}");
            assert_eq!(
                shown_lines(&many),
                expected,
                "{body} by {text:?}, suggesting {suggest}"
            );
            if !suggest {
                assert_eq!(texts(&many).1, struck, "{body} by {text:?}");
            }
        }
    }
    assert!(inserted > 50, "{inserted}");
}

#[test]
fn a_suggestion_beside_a_pending_change_stays_and_an_edit_there_is_made() {
    for body in [
        para(&(run("a zebra") + &tracked("del", " old") + &run("!"))),
        para(&(run("a ") + &tracked("del", "old ") + &run("zebra!"))),
        para(&(run("a zebra") + &tracked("ins", " new"))),
    ] {
        let session = open(&body);
        let before = content(&session);
        let done = replace(&session, places(&session, "zebra"), "tiger", true);
        assert_eq!(
            (&done["applied"], &done["kept"]),
            (&json!(false), &json!(1)),
            "{body} {done}"
        );
        assert_eq!(content(&session), before);
        let done = replace(&session, places(&session, "zebra"), "tiger", false);
        assert_eq!(
            (&done["replaced"], &done["kept"]),
            (&json!(1), &json!(0)),
            "{body} {done}"
        );
    }
}

#[test]
fn a_place_that_names_no_line_refuses_all_also_in_a_joined_line() {
    let session = open(
        &[
            joined("Ada", &run("a zebra")),
            para(&run("y")),
            para(&run("zebra")),
        ]
        .concat(),
    );
    let (before, all) = (content(&session), places(&session, "zebra"));
    for end in ["start", "end"] {
        let mut missing = all[0].clone();
        missing[end]["paraId"] = json!("0ABCDEF0");
        let done = replace(&session, vec![missing, all[1].clone()], "tiger", false);
        assert_eq!(done["ok"], json!(false), "{done}");
    }
    let mut reversed = all[0].clone();
    (reversed["start"], reversed["end"]) = (all[0]["end"].clone(), all[0]["start"].clone());
    assert_eq!(
        replace(&session, vec![reversed], "tiger", false)["ok"],
        json!(false)
    );
    assert_eq!(content(&session), before);
}

#[test]
fn a_colleague_typing_meanwhile_keeps_the_text_and_one_undo_leaves_it() {
    let body: String = (0..300).map(|_| para(&run("a zebra runs"))).collect();
    for suggest in [false, true] {
        let (here, there) = (open(&body), session(8));
        there.apply_update(&here.encode_state()).unwrap();
        let lines: Vec<String> = places(&there, "zebra")
            .iter()
            .map(|place| place["start"]["paraId"].as_str().unwrap().to_owned())
            .collect();
        let done = replace(&here, places(&here, "zebra"), "tiger", suggest);
        assert_eq!(done["replaced"], json!(300));
        for (line, at, text) in [(0, 0, "Oh, "), (150, 12, " far"), (299, 4, "X")] {
            there
                .insert_text("body", &lines[line], at, text, None, None)
                .unwrap();
        }
        let (mine, theirs) = (here.encode_state(), there.encode_state());
        here.apply_update(&theirs).unwrap();
        there.apply_update(&mine).unwrap();
        assert_eq!(content(&here), content(&there));
        let (shown, _) = texts(&here);
        assert_eq!(count(&shown, "tiger"), 300);
        assert!(shown.contains("Oh, a tiger runs") && shown.contains("a tiger runs far"));
        assert!(here.undo());
        let (shown, struck) = texts(&here);
        assert_eq!((count(&shown, "tiger"), struck.as_str()), (0, ""));
        assert!(count(&shown, "zebra") >= 299 && count(&shown, "X") == 1);
        assert!(shown.contains("Oh, a zebra runs") && shown.contains("a zebra runs far"));
    }
}

#[test]
fn text_is_replaced_in_a_document_that_ends_in_a_break_while_a_colleague_types() {
    let word = run("a zebra");
    for kind in ["page", "column"] {
        let end = format!(r#"<w:r><w:br w:type="{kind}"/></w:r>"#);
        for last in [&end, &format!("{word}{end}"), &format!("{word}{end}{word}")] {
            for suggest in [false, true] {
                let (here, there) = (open(&[para(&word), para(last)].concat()), session(8));
                there.apply_update(&here.encode_state()).unwrap();
                let before = content(&here);
                let targets = places(&here, "zebra");
                let count_of_targets = targets.len();
                let done = replace(&here, targets, "tiger", suggest);
                assert_eq!(done["replaced"], json!(count_of_targets), "{last}: {done}");
                let (line, _) = shown_lines(&there).pop().unwrap();
                there
                    .insert_text("body", &line, 0, "Oh, ", None, None)
                    .unwrap();
                let (mine, theirs) = (here.encode_state(), there.encode_state());
                here.apply_update(&theirs).unwrap();
                there.apply_update(&mine).unwrap();
                assert_eq!(content(&here), content(&there));
                let (shown, _) = texts(&here);
                assert_eq!(count(&shown, "tiger"), count_of_targets);
                assert_eq!(count(&shown, "Oh, "), 1);
                let breaks = |content: &[Value]| {
                    count(&json!(content).to_string(), &format!("\"{kind}Break\""))
                };
                assert_eq!(breaks(&content(&here)), breaks(&before));
                assert!(breaks(&before) > 0 && here.undo());
                assert_eq!(count(&texts(&here).0, "zebra"), count_of_targets);
            }
        }
    }
}
