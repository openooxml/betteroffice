//! Comments of a deck that was saved and opened again keep an ID of their own.

use std::collections::{BTreeMap, BTreeSet};

use pptx_edit::{CommentFlavor, DeckSession, EditCtx};

const NOON: &str = "2026-01-01T12:00:00Z";
const EARLIER: &str = "2025-01-01T12:00:00Z";

/// Two slides and, on the first, the comment "Root", added by client 1.
fn deck() -> Vec<u8> {
    deck_of(2, CommentFlavor::Modern)
}

fn deck_of(slides: usize, flavor: CommentFlavor) -> Vec<u8> {
    let slide = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>"#;
    let each = |line: fn(usize) -> String| (1..=slides).map(line).collect::<String>();
    let types = each(|n| {
        format!(
            r#"<Override PartName="/ppt/slides/slide{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>"#
        )
    });
    let list = each(|n| format!(r#"<p:sldId id="{}" r:id="s{n}"/>"#, 255 + n));
    let targets = each(|n| {
        format!(
            r#"<Relationship Id="s{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{n}.xml"/>"#
        )
    });
    let mut parts = vec![
        ("[Content_Types].xml".to_owned(), format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>{types}</Types>"#)),
        ("_rels/.rels".to_owned(), r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="office" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#.to_owned()),
        ("ppt/presentation.xml".to_owned(), format!(r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>{list}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#)),
        ("ppt/_rels/presentation.xml.rels".to_owned(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{targets}</Relationships>"#)),
    ];
    parts.extend((1..=slides).map(|n| (format!("ppt/slides/slide{n}.xml"), slide.to_owned())));
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path, xml.into_bytes()))
        .collect();
    let session = open(&ooxml_opc::rezip_parts(&parts).unwrap());
    let ctx = EditCtx::local("test");
    session.set_comment_flavor(&ctx, flavor).unwrap();
    add(&session, 0, "Ann", "Root", NOON);
    session.save().unwrap()
}

/// As a program opens a deck: always as client 1.
fn open(bytes: &[u8]) -> DeckSession {
    DeckSession::open(bytes, 1).unwrap()
}

/// As somebody else opens it, so that no new ID is one of the file's.
fn open_as(client: u64, bytes: &[u8]) -> DeckSession {
    DeckSession::open(bytes, client).unwrap()
}

fn add(session: &DeckSession, slide: usize, author: &str, text: &str, time: &str) {
    let slide = session.slide_ids().unwrap()[slide].clone();
    let ctx = EditCtx::local("test");
    session
        .add_comment(&ctx, &slide, author, &author[..1], text, time, 0, 0)
        .unwrap();
}

fn reply(session: &DeckSession, root: &str, author: &str, text: &str, time: &str) {
    let comments = session.comments().unwrap();
    let root = comments
        .iter()
        .find(|comment| comment.text == root)
        .unwrap();
    let ctx = EditCtx::local("test");
    session
        .reply_to_comment(&ctx, &root.id, author, &author[..1], text, time)
        .unwrap();
}

fn parts(bytes: &[u8]) -> BTreeMap<String, String> {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap().into_iter();
    parts
        .filter(|(path, _)| path.starts_with("ppt/comments/"))
        .map(|(path, bytes)| (path, String::from_utf8(bytes).unwrap()))
        .collect()
}

/// `slide/author: text`, with the thread's text in front of a reply's.
fn read(bytes: &[u8]) -> BTreeSet<String> {
    let session = open(bytes);
    let slides = session.slide_ids().unwrap();
    let comments = session.comments().unwrap();
    let text = |id: &str| {
        &comments
            .iter()
            .find(|comment| comment.id == id)
            .unwrap()
            .text
    };
    let all: BTreeSet<_> = comments
        .iter()
        .map(|comment| {
            let slide = slides
                .iter()
                .position(|id| *id == comment.slide_id)
                .unwrap();
            let root = comment.parent_id.as_deref();
            let root = root.map_or(String::new(), |id| format!("{} > ", text(id)));
            format!("{slide}/{}: {root}{}", comment.author, comment.text)
        })
        .collect();
    assert_eq!(all.len(), comments.len());
    all
}

/// The ID of every comment in the file, by its text. A thread's text stands behind its replies.
fn ids(bytes: &[u8]) -> BTreeMap<String, String> {
    let between = |xml: &str, start: &str, end: char| {
        let (_, xml) = xml.split_once(start).unwrap();
        xml.split(end).next().unwrap().to_owned()
    };
    let mut ids = BTreeMap::new();
    for xml in parts(bytes).values() {
        for thread in xml.split("<p188:cm ").skip(1) {
            for reply in thread.split("<p188:reply ").skip(1) {
                ids.insert(between(reply, "<a:t>", '<'), between(reply, "id=\"", '"'));
            }
            let own = &thread[thread.rfind("<a:t>").unwrap()..];
            ids.insert(between(own, "<a:t>", '<'), between(thread, "id=\"", '"'));
        }
    }
    ids
}

fn assert_each_has_its_own(bytes: &[u8], count: usize) {
    let ids = ids(bytes);
    assert_eq!(ids.len(), count, "{ids:?}");
    assert_eq!(
        ids.values().collect::<BTreeSet<_>>().len(),
        count,
        "{ids:?}"
    );
}

#[test]
fn comments_and_replies_stay_over_rounds_of_save_and_open() {
    for time in [NOON, EARLIER] {
        for author in ["Ann", "Ben"] {
            let mut bytes = deck();
            let mut expected = BTreeSet::from(["0/Ann: Root".to_owned()]);
            for round in 1..4 {
                let before = ids(&bytes);
                let session = open(&bytes);
                add(&session, 0, author, &format!("here {round}"), time);
                bytes = session.save().unwrap();
                let session = open(&bytes);
                reply(&session, "Root", author, &format!("reply {round}"), time);
                bytes = session.save().unwrap();
                let session = open(&bytes);
                add(&session, 1, author, &format!("there {round}"), time);
                bytes = session.save().unwrap();
                let session = open(&bytes);
                reply(&session, "here 1", author, &format!("again {round}"), time);
                bytes = session.save().unwrap();
                expected.extend([
                    format!("0/{author}: here {round}"),
                    format!("0/{author}: Root > reply {round}"),
                    format!("1/{author}: there {round}"),
                    format!("0/{author}: here 1 > again {round}"),
                ]);
                assert_eq!(read(&bytes), expected);
                assert_each_has_its_own(&bytes, expected.len());
                let after = ids(&bytes);
                assert!(before.iter().all(|(text, id)| after[text] == *id));
            }
        }
    }
}

#[test]
fn a_saved_reply_stays_when_a_new_comment_has_an_earlier_time() {
    let session = open(&deck());
    reply(&session, "Root", "Ann", "saved", NOON);
    let bytes = session.save().unwrap();
    let session = open(&bytes);
    add(&session, 0, "Ben", "new", EARLIER);
    let saved = session.save().unwrap();
    let expected = ["0/Ann: Root", "0/Ann: Root > saved", "0/Ben: new"];
    assert_eq!(read(&saved), expected.map(str::to_owned).into());
    assert_each_has_its_own(&saved, 3);
}

#[test]
fn people_with_a_number_that_stays_keep_all_their_comments() {
    for people in [vec![7], vec![7, 8]] {
        let mut bytes = deck();
        for round in 1..7 {
            let session = DeckSession::open(&bytes, people[round % people.len()]).unwrap();
            add(&session, 0, "Ann", &format!("comment {round}"), EARLIER);
            reply(&session, "Root", "Ben", &format!("reply {round}"), EARLIER);
            bytes = session.save().unwrap();
            assert_eq!(read(&bytes).len(), 1 + 2 * round);
            assert_each_has_its_own(&bytes, 1 + 2 * round);
        }
    }
}

#[test]
fn a_slide_copied_in_two_rounds_has_comments_of_its_own() {
    let mut bytes = deck();
    for slides in 3..6 {
        let session = open(&bytes);
        let slide = session.slide_ids().unwrap()[0].clone();
        session
            .duplicate_slide(&EditCtx::local("test"), &slide, 1)
            .unwrap();
        bytes = session.save().unwrap();
        let parts = parts(&bytes);
        let ids: BTreeSet<_> = parts
            .values()
            .map(|xml| {
                xml.split(" id=\"{")
                    .nth(1)
                    .unwrap()
                    .split('}')
                    .next()
                    .unwrap()
            })
            .collect();
        assert_eq!((parts.len(), ids.len()), (slides - 1, slides - 1));
    }
}

/// Two threads with a reply each on the first slide, one thread on the second, all with one ID.
fn deck_with_one_id() -> Vec<u8> {
    let session = open(&deck());
    add(&session, 0, "Ben", "Second", NOON);
    add(&session, 1, "Ann", "Other slide", NOON);
    reply(&session, "Root", "Ann", "to Root", NOON);
    reply(&session, "Second", "Ann", "to Second", NOON);
    let bytes = session.save().unwrap();
    let ids = ids(&bytes);
    let parts: Vec<_> = ooxml_opc::unzip_parts(&bytes)
        .unwrap()
        .into_iter()
        .map(|(path, bytes)| {
            if !path.starts_with("ppt/comments/") {
                return (path, bytes);
            }
            let xml = String::from_utf8(bytes).unwrap();
            let xml = ids
                .values()
                .fold(xml, |xml, id| xml.replace(id, &ids["Root"]));
            (path, xml.into_bytes())
        })
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_file_with_one_id_for_all_opens_whole_and_gets_an_id_for_each() {
    let bytes = deck_with_one_id();
    let root = ids(&bytes)["Root"].clone();
    let mut expected = BTreeSet::from(
        [
            "0/Ann: Root",
            "0/Ben: Second",
            "1/Ann: Other slide",
            "0/Ann: Root > to Root",
            "0/Ann: Second > to Second",
        ]
        .map(str::to_owned),
    );
    assert_eq!(read(&bytes), expected);
    assert_eq!(parts(&open(&bytes).save().unwrap()), parts(&bytes));

    let session = open(&bytes);
    let slide = session.slide_ids().unwrap()[1].clone();
    let ctx = EditCtx::local("test");
    session.set_slide_notes(&ctx, &slide, "A note").unwrap();
    let noted = session.save().unwrap();
    assert_eq!(read(&noted), expected);
    let on_one_slide = |bytes: &[u8]| {
        let mut ids = ids(bytes);
        assert_eq!(ids.remove("Other slide").as_ref(), Some(&root));
        assert_eq!(ids["Root"], root);
        assert_eq!(ids.values().collect::<BTreeSet<_>>().len(), ids.len());
        ids
    };
    assert_eq!(on_one_slide(&noted).len(), 4);

    reply(&session, "Second", "Ben", "one more", EARLIER);
    let saved = session.save().unwrap();
    expected.insert("0/Ben: Second > one more".to_owned());
    assert_eq!(read(&saved), expected);
    let (first, second) = (on_one_slide(&noted), on_one_slide(&saved));
    assert_eq!(second.len(), 5);
    assert!(first.iter().all(|(text, id)| second[text] == *id));
}

#[test]
fn a_thread_removed_from_such_a_file_leaves_the_others() {
    for removed in ["Root", "Second", "Other slide"] {
        let bytes = deck_with_one_id();
        let session = open(&bytes);
        let comments = session.comments().unwrap();
        let thread = comments.iter().find(|comment| comment.text == removed);
        session
            .remove_comment(&EditCtx::local("test"), &thread.unwrap().id)
            .unwrap();
        let saved = session.save().unwrap();
        let expected = read(&bytes);
        let expected = expected.into_iter().filter(|line| !line.contains(removed));
        assert_eq!(read(&saved), expected.collect());
    }
}

#[test]
fn everyone_in_a_shared_deck_writes_the_same_ids_in_every_save() {
    let bytes = deck();
    let (left, right) = (open(&bytes), DeckSession::open(&bytes, 7).unwrap());
    let share = || {
        let (from_left, from_right) = (
            left.encode_state_as_update_v1(),
            right.encode_state_as_update_v1(),
        );
        left.apply_update_v1(&from_right).unwrap();
        right.apply_update_v1(&from_left).unwrap();
    };
    add(&left, 0, "Ann", "from Ann", EARLIER);
    reply(&right, "Root", "Guest", "from the guest", NOON);
    share();
    let (first, guest) = (left.save().unwrap(), right.save().unwrap());
    assert_eq!(parts(&first), parts(&guest));
    assert_eq!(read(&first).len(), 3);
    assert_each_has_its_own(&first, 3);

    add(&right, 0, "Guest", "later", EARLIER);
    share();
    let (second, guest) = (left.save().unwrap(), right.save().unwrap());
    assert_eq!(parts(&second), parts(&guest));
    let (first, second) = (ids(&first), ids(&second));
    assert_eq!(second.len(), 4);
    assert!(first.iter().all(|(text, id)| second[text] == *id));
}

fn rewrite(bytes: &[u8], change: impl Fn(&str, String) -> String) -> Vec<u8> {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap().into_iter();
    let parts: Vec<_> = parts
        .map(|(path, bytes)| match String::from_utf8(bytes) {
            Ok(xml) => {
                let xml = change(&path, xml);
                (path, xml.into_bytes())
            }
            Err(bytes) => (path, bytes.into_bytes()),
        })
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

const KEPT: &str = r#"<p188:extLst><p:ext xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" uri="{KEPT}"/></p188:extLst></p188:cm>"#;

/// Every slide shows the same comments part: "Root" and, with a reply, "Second".
fn deck_with_one_part(slides: usize, flavor: CommentFlavor) -> Vec<u8> {
    let session = open_as(9, &deck_of(slides, flavor));
    add(&session, 0, "Ben", "Second", NOON);
    reply(&session, "Second", "Ann", "answer", NOON);
    let bytes = rewrite(&session.save().unwrap(), |path, xml| {
        if path.starts_with("ppt/comments/") {
            return xml.replace("</p188:cm>", KEPT);
        }
        xml
    });
    let mut parts: Vec<_> = ooxml_opc::unzip_parts(&bytes)
        .unwrap()
        .into_iter()
        .collect();
    let rels = "ppt/slides/_rels/slide1.xml.rels";
    let (_, first) = parts.iter().find(|(path, _)| path == rels).unwrap();
    let first = first.clone();
    parts.extend(
        (2..=slides).map(|n| (rels.replace("slide1", &format!("slide{n}")), first.clone())),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn thread_on(session: &DeckSession, slide: usize, text: &str) -> String {
    let slide = session.slide_ids().unwrap()[slide].clone();
    let comments = session.comments().unwrap();
    let found = comments
        .iter()
        .find(|comment| comment.slide_id == slide && comment.text == text);
    found.unwrap().id.clone()
}

fn answer_on(session: &DeckSession, slide: usize, text: &str) {
    let root = thread_on(session, slide, "Second");
    session
        .reply_to_comment(&EditCtx::local("test"), &root, "Cy", "C", text, EARLIER)
        .unwrap();
}

fn remove_on(session: &DeckSession, slide: usize, text: &str) {
    let id = thread_on(session, slide, text);
    session
        .remove_comment(&EditCtx::local("test"), &id)
        .unwrap();
}

/// What `read` gives when `slides` show the part, without `removed` and with `added`.
fn shown(slides: usize, removed: &[&str], added: &[&str]) -> BTreeSet<String> {
    (0..slides)
        .flat_map(|slide| {
            ["Ann: Root", "Ben: Second", "Ann: Second > answer"]
                .map(|comment| format!("{slide}/{comment}"))
        })
        .filter(|comment| !removed.contains(&comment.as_str()))
        .chain(added.iter().map(|comment| (*comment).to_owned()))
        .collect()
}

type Step = fn(&DeckSession);

#[test]
fn slides_that_show_one_comments_part_keep_all_their_comments() {
    let rows: [(&str, Step, &[&str], &[&str]); 8] = [
        (
            "a comment on the first",
            |deck| add(deck, 0, "Cy", "new", EARLIER),
            &[],
            &["0/Cy: new"],
        ),
        (
            "a comment on the second",
            |deck| add(deck, 1, "Cy", "new", EARLIER),
            &[],
            &["1/Cy: new"],
        ),
        (
            "a reply on the first",
            |deck| answer_on(deck, 0, "new"),
            &[],
            &["0/Cy: Second > new"],
        ),
        (
            "a reply on the second",
            |deck| answer_on(deck, 1, "new"),
            &[],
            &["1/Cy: Second > new"],
        ),
        (
            "one removed",
            |deck| remove_on(deck, 0, "Root"),
            &["0/Ann: Root"],
            &[],
        ),
        (
            "one removed, a reply on the other",
            |deck| {
                remove_on(deck, 0, "Root");
                answer_on(deck, 1, "new");
            },
            &["0/Ann: Root"],
            &["1/Cy: Second > new"],
        ),
        (
            "a comment on both",
            |deck| {
                add(deck, 0, "Cy", "new", EARLIER);
                add(deck, 1, "Cy", "other", EARLIER);
            },
            &[],
            &["0/Cy: new", "1/Cy: other"],
        ),
        (
            "all removed from the first",
            |deck| {
                remove_on(deck, 0, "Root");
                remove_on(deck, 0, "Second");
            },
            &["0/Ann: Root", "0/Ben: Second", "0/Ann: Second > answer"],
            &[],
        ),
    ];
    let mut failed = Vec::new();
    let modern = [2, 3].map(|slides| (slides, CommentFlavor::Modern));
    let legacy = [2, 3].map(|slides| (slides, CommentFlavor::Legacy));
    for (slides, flavor) in modern.into_iter().chain(legacy) {
        let bytes = deck_with_one_part(slides, flavor);
        assert_eq!(read(&bytes), shown(slides, &[], &[]));
        for (name, step, removed, added) in &rows {
            let session = open_as(21, &bytes);
            step(&session);
            let saved = session.save().unwrap();
            if read(&saved) != shown(slides, removed, added) {
                failed.push(format!(
                    "{slides} slides, {flavor:?}, {name}: {:?}",
                    read(&saved)
                ));
                continue;
            }
            let again = open_as(22, &saved);
            add(&again, 1, "Cy", "later", EARLIER);
            let later = again.save().unwrap();
            let mut expected = shown(slides, removed, added);
            expected.insert("1/Cy: later".to_owned());
            if read(&later) != expected {
                failed.push(format!(
                    "{slides} slides, {name}, then another: {:?}",
                    read(&later)
                ));
            }
            while session.undo() {}
            if parts(&session.save().unwrap()) != parts(&bytes) {
                failed.push(format!("{slides} slides, {flavor:?}, {name}, undone"));
            }
        }
    }
    assert!(failed.is_empty(), "{failed:#?}");
}

#[test]
fn a_comments_part_of_two_slides_keeps_its_bytes_and_extensions() {
    let bytes = deck_with_one_part(2, CommentFlavor::Modern);
    let session = open_as(21, &bytes);
    let slide = session.slide_ids().unwrap()[1].clone();
    let ctx = EditCtx::local("test");
    session.set_slide_notes(&ctx, &slide, "A note").unwrap();
    assert_eq!(parts(&session.save().unwrap()), parts(&bytes));

    answer_on(&session, 0, "new");
    let saved = parts(&session.save().unwrap());
    assert_eq!(saved.len(), 2);
    assert!(saved.values().all(|xml| xml.matches("{KEPT}").count() == 2));
    let (path, xml) = parts(&bytes).pop_first().unwrap();
    assert_eq!(saved[&path], xml);
}

/// The comments part of every slide that has one. Each part of the file is named once by the
/// content types and by one slide or more, and there is no other.
fn part_of_each_slide(bytes: &[u8]) -> BTreeMap<String, String> {
    let all: BTreeMap<_, _> = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .map(|(path, bytes)| (path, String::from_utf8(bytes).unwrap()))
        .collect();
    let mut named = BTreeMap::new();
    for (path, xml) in &all {
        let Some(slide) = path.strip_prefix("ppt/slides/_rels/") else {
            continue;
        };
        let targets: Vec<_> = xml
            .split("Target=\"../comments/")
            .skip(1)
            .map(|target| target.split('"').next().unwrap().to_owned())
            .collect();
        assert!(targets.len() < 2, "{path}: {targets:?}");
        named.extend(targets.into_iter().map(|target| (slide.to_owned(), target)));
    }
    let types: Vec<_> = all["[Content_Types].xml"]
        .split("PartName=\"/ppt/comments/")
        .skip(1)
        .map(|name| name.split('"').next().unwrap().to_owned())
        .collect();
    let mut in_types = types.clone();
    in_types.sort();
    let in_file: Vec<_> = parts(bytes)
        .into_keys()
        .map(|path| path.replace("ppt/comments/", ""))
        .collect();
    let by_slides: BTreeSet<_> = named.values().cloned().collect();
    assert_eq!(in_types, in_file);
    assert_eq!(by_slides.into_iter().collect::<Vec<_>>(), in_file);
    named
}

#[test]
fn a_slide_that_leaves_a_comments_part_has_one_of_its_own_in_every_save() {
    for flavor in [CommentFlavor::Modern, CommentFlavor::Legacy] {
        let bytes = deck_with_one_part(2, flavor);
        let opened = part_of_each_slide(&bytes);
        assert_eq!(opened.values().collect::<BTreeSet<_>>().len(), 1);

        let session = open_as(21, &bytes);
        answer_on(&session, 1, "new");
        let saved = session.save().unwrap();
        let own = part_of_each_slide(&saved);
        assert_eq!(own["slide1.xml.rels"], opened["slide1.xml.rels"]);
        assert_ne!(own["slide2.xml.rels"], own["slide1.xml.rels"]);
        answer_on(&session, 1, "again");
        assert_eq!(part_of_each_slide(&session.save().unwrap()), own);

        let later = open_as(22, &saved);
        assert_eq!(part_of_each_slide(&later.save().unwrap()), own);
        answer_on(&later, 1, "later");
        answer_on(&later, 0, "here");
        assert_eq!(part_of_each_slide(&later.save().unwrap()), own);

        while session.undo() {}
        let undone = session.save().unwrap();
        assert_eq!(part_of_each_slide(&undone), opened);
        assert_eq!(parts(&undone), parts(&bytes));

        let session = open_as(21, &bytes);
        remove_on(&session, 0, "Root");
        remove_on(&session, 0, "Second");
        let saved = session.save().unwrap();
        let left = part_of_each_slide(&saved);
        assert_eq!(left.len(), 1);
        assert_eq!(left["slide2.xml.rels"], opened["slide2.xml.rels"]);
        assert_eq!(parts(&saved), parts(&bytes));
    }
}

#[test]
fn a_comments_part_of_two_slides_goes_with_the_last_comment_or_slide() {
    let bytes = deck_with_one_part(2, CommentFlavor::Modern);
    let session = open_as(21, &bytes);
    for slide in 0..2 {
        remove_on(&session, slide, "Root");
        remove_on(&session, slide, "Second");
    }
    let saved = session.save().unwrap();
    assert!(parts(&saved).is_empty() && read(&saved).is_empty());
    rewrite(&saved, |path, xml| {
        assert!(!xml.contains("modernComment"), "{path}: {xml}");
        xml
    });

    let session = open_as(21, &bytes);
    answer_on(&session, 1, "new");
    let first = session.slide_ids().unwrap()[0].clone();
    session
        .delete_slide(&EditCtx::local("test"), &first)
        .unwrap();
    let saved = session.save().unwrap();
    assert_eq!(parts(&saved).len(), 1);
    assert_eq!(read(&saved), shown(1, &[], &["0/Cy: Second > new"]));
}

/// As `deck_with_one_part`, with the part in another folder. "Second" is a link and has a picture.
fn deck_with_links() -> Vec<u8> {
    let bytes = deck_with_one_part(2, CommentFlavor::Modern);
    let (part, _) = parts(&bytes).pop_first().unwrap();
    let name = part.strip_prefix("ppt/").unwrap();
    let bytes = rewrite(&bytes, |_, xml| {
        xml.replace(&format!("ppt/{name}"), "ppt/threads/all.xml")
            .replace(&format!("../{name}"), "../threads/all.xml")
            .replace("<a:r><a:t>Second<", r#"<a:r><a:rPr><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="link"/></a:rPr><a:t>Second<"#)
            .replace(r#"uri="{KEPT}"/>"#, r#"uri="{KEPT}"><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="picture"/></p:ext>"#)
    });
    let mut parts: Vec<_> = ooxml_opc::unzip_parts(&bytes)
        .unwrap()
        .into_iter()
        .map(|(path, bytes)| match path == part {
            true => ("ppt/threads/all.xml".to_owned(), bytes),
            false => (path, bytes),
        })
        .collect();
    let links = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="link" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/><Relationship Id="picture" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/one.png"/></Relationships>"#;
    parts.push(("ppt/threads/_rels/all.xml.rels".to_owned(), links.into()));
    parts.push(("ppt/threads/media/one.png".to_owned(), b"picture".to_vec()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_comments_part_of_its_own_takes_links_and_pictures_along() {
    let bytes = deck_with_links();
    let copy_slide: Step = |deck| {
        let slide = deck.slide_ids().unwrap()[0].clone();
        let ctx = EditCtx::local("test");
        deck.duplicate_slide(&ctx, &slide, 1).unwrap();
    };
    for step in [(|deck| answer_on(deck, 1, "new")) as Step, copy_slide] {
        let session = open_as(21, &bytes);
        step(&session);
        let saved = parts(&session.save().unwrap());
        assert_eq!(saved.len(), 2, "{:?}", saved.keys());
        let (rels, part) = (saved.keys().next().unwrap(), saved.keys().last().unwrap());
        assert_eq!(
            *rels,
            part.replace("comments/", "comments/_rels/") + ".rels"
        );
        for (named, id, target) in [
            (r#"r:id="link""#, r#"Id="link""#, "https://example.com/"),
            (
                r#"r:embed="picture""#,
                r#"Id="picture""#,
                "../threads/media/one.png",
            ),
        ] {
            assert!(saved[part].contains(named), "{}", saved[part]);
            let (_, relation) = saved[rels].split_once(id).unwrap();
            let relation = relation.split('>').next().unwrap();
            assert!(
                relation.contains(&format!(r#"Target="{target}""#)),
                "{relation}"
            );
        }
    }

    let session = open_as(21, &bytes);
    for slide in 0..2 {
        remove_on(&session, slide, "Root");
        remove_on(&session, slide, "Second");
    }
    let saved = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let left = saved.iter().find(|(path, _)| path.contains("all.xml"));
    assert!(left.is_none(), "{left:?}");
}

#[test]
fn a_slide_that_the_deck_names_twice_has_its_comments_once() {
    let mut bytes = rewrite(&deck(), |path, xml| {
        let first = r#"<p:sldId id="256" r:id="s1"/>"#;
        if path == "ppt/presentation.xml" {
            return xml.replace(first, &format!(r#"{first}<p:sldId id="900" r:id="s1"/>"#));
        }
        xml
    });
    for round in 1..4 {
        let session = open_as(20 + round as u64, &bytes);
        reply(&session, "Root", "Ben", &format!("reply {round}"), EARLIER);
        bytes = session.save().unwrap();
        assert_eq!(session.comments().unwrap().len(), 1 + round);
        assert_eq!(open(&bytes).comments().unwrap().len(), 1 + round);
        assert_each_has_its_own(&bytes, 1 + round);
    }
}

#[test]
fn a_slide_named_twice_keeps_comments_that_have_one_id() {
    let session = open_as(9, &deck());
    reply(&session, "Root", "Ben", "answer", NOON);
    let bytes = session.save().unwrap();
    let ids = ids(&bytes);
    let bytes = rewrite(&bytes, |path, xml| {
        let first = r#"<p:sldId id="256" r:id="s1"/>"#;
        match path {
            "ppt/presentation.xml" => {
                xml.replace(first, &format!(r#"{first}<p:sldId id="900" r:id="s1"/>"#))
            }
            _ => xml.replace(&ids["answer"], &ids["Root"]),
        }
    });
    let session = open(&bytes);
    let slide = session.slide_ids().unwrap()[2].clone();
    let ctx = EditCtx::local("test");
    session.set_slide_notes(&ctx, &slide, "A note").unwrap();
    let saved = session.save().unwrap();
    assert_eq!(open(&saved).comments().unwrap().len(), 2);
    assert_each_has_its_own(&saved, 2);
}

#[test]
fn a_new_comment_on_a_copied_slide_is_none_of_the_copied_ones() {
    use pptx_parse::{CommentSlide, CommentWrite, CommentsWrite, DeckWrite, SlideWrite};
    for flavor in [CommentFlavor::Modern, CommentFlavor::Legacy] {
        let package = pptx_parse::parse_pptx(&deck_with_one_part(1, flavor)).unwrap();
        let slide = package.presentation.slides[0].part_path.clone();
        let written = |at: usize, text: &str, source| CommentWrite {
            id: package.comments[at].id.clone(),
            author_id: package.comments[at].author_id.clone(),
            index: 1 + at as u32,
            text: text.to_owned(),
            created: Some(NOON.to_owned()),
            x_emu: 0,
            y_emu: 0,
            status: None,
            replies: Vec::new(),
            source,
        };
        let answer = package.comments.iter().position(|c| c.parent_id.is_some());
        let comments = vec![
            written(0, "Root", Some((slide.clone(), 0))),
            written(answer.unwrap(), "new", None),
        ];
        let deck = DeckWrite {
            slide_size: None,
            slides: vec![SlideWrite::Clone {
                part_path: slide,
                shapes: Vec::new(),
                background: None,
                layout_part_path: None,
                hidden: None,
                transition: None,
            }],
            comments: Some(CommentsWrite {
                flavor,
                authors: Vec::new(),
                per_slide: vec![(CommentSlide::Added(0), comments)],
            }),
            notes: None,
        };
        let saved = pptx_parse::write_pptx_with_edits(&package, &deck).unwrap();
        let comments = open(&saved).comments().unwrap();
        let found: BTreeSet<_> = comments
            .iter()
            .map(|comment| (comment.text.as_str(), comment.parent_id.is_some()))
            .collect();
        assert_eq!(
            found,
            [("Root", false), ("new", false)].into(),
            "{flavor:?}"
        );
    }
}

#[test]
fn a_program_may_name_a_comment_of_the_file_by_its_id_alone() {
    use pptx_parse::{CommentSlide, CommentWrite, CommentsWrite, DeckWrite, SlideWrite};
    for slides in 1..3 {
        let package =
            pptx_parse::parse_pptx(&deck_with_one_part(slides, CommentFlavor::Modern)).unwrap();
        let written = |id: &str| CommentWrite {
            id: id.to_owned(),
            author_id: package.comments[0].author_id.clone(),
            index: 1,
            text: "Root".to_owned(),
            created: Some(NOON.to_owned()),
            x_emu: 0,
            y_emu: 0,
            status: Some("resolved".to_owned()),
            replies: Vec::new(),
            source: None,
        };
        let paths = package
            .presentation
            .slides
            .iter()
            .map(|slide| &slide.part_path);
        let deck = DeckWrite {
            slide_size: None,
            slides: paths
                .map(|path| SlideWrite::Keep {
                    part_path: path.clone(),
                })
                .collect(),
            comments: Some(CommentsWrite {
                flavor: CommentFlavor::Modern,
                authors: Vec::new(),
                per_slide: vec![(
                    CommentSlide::Existing(package.presentation.slides[0].part_path.clone()),
                    vec![written(&package.comments[0].id)],
                )],
            }),
            notes: None,
        };
        let saved = pptx_parse::write_pptx_with_edits(&package, &deck).unwrap();
        let saved = parts(&saved);
        assert_eq!(saved.len(), slides);
        let changed = saved.values().find(|xml| xml.contains("resolved")).unwrap();
        assert_eq!(changed.matches("{KEPT}").count(), 1, "{changed}");
    }
}
