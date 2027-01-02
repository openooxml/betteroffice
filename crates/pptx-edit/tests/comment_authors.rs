use pptx_edit::{CommentFlavor, DeckSession, EditCtx};

const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const P188: &str = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
const P15: &str = "http://schemas.microsoft.com/office/powerpoint/2012/main";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS: &str = "http://schemas.microsoft.com/office/2018/10/relationships";
const TYPES: &str = "application/vnd.openxmlformats-officedocument.presentationml";
const MODERN_TYPES: &str = "application/vnd.ms-powerpoint";

/// An author of a list: its place, name, initials and provider.
type Author<'a> = (usize, &'a str, &'a str, &'a str);

const MARY: Author = (0, "Mary Smith", "MS", "AD");

fn id(flavor: CommentFlavor, place: usize) -> String {
    match flavor {
        CommentFlavor::Legacy => place.to_string(),
        CommentFlavor::Modern => format!("{{00000000-0000-4000-8000-{place:012}}}"),
    }
}

fn list(flavor: CommentFlavor, authors: &[Author]) -> String {
    let each = authors.iter().map(|(place, name, initials, provider)| {
        let (id, account) = (id(flavor, *place), format!("userId=\"{name}{place}\" providerId=\"{provider}\""));
        match flavor {
            CommentFlavor::Legacy => format!(
                r#"<p:cmAuthor id="{id}" name="{name}" initials="{initials}" lastIdx="4" clrIdx="{place}"><p:extLst><p:ext uri="{{19B8F6BF-5375-455C-9EA6-DF929625EA0E}}"><p15:presenceInfo xmlns:p15="{P15}" {account}/></p:ext></p:extLst></p:cmAuthor>"#
            ),
            CommentFlavor::Modern => {
                format!(r#"<p188:author id="{id}" name="{name}" initials="{initials}" {account}/>"#)
            }
        }
    });
    let each: String = each.collect();
    match flavor {
        CommentFlavor::Legacy => format!(r#"<p:cmAuthorLst xmlns:p="{P}">{each}</p:cmAuthorLst>"#),
        CommentFlavor::Modern => {
            format!(r#"<p188:authorLst xmlns:p188="{P188}">{each}</p188:authorLst>"#)
        }
    }
}

/// A deck of one slide with a list of authors and, by the author at `old`, one comment.
fn deck(flavor: CommentFlavor, authors: &[Author], old: Option<usize>) -> Vec<u8> {
    let (types, rels, list_name, list_type) = match flavor {
        CommentFlavor::Legacy => (TYPES, OFFICE, "commentAuthors", "commentAuthors"),
        CommentFlavor::Modern => (MODERN_TYPES, MS, "authors", "authors"),
    };
    let comment = old.map(|place| {
        let id = id(flavor, place);
        match flavor {
            CommentFlavor::Legacy => format!(
                r#"<p:cmLst xmlns:p="{P}"><p:cm authorId="{id}" dt="2026-01-01T10:00:00Z" idx="4"><p:pos x="10" y="10"/><p:text>old</p:text></p:cm></p:cmLst>"#
            ),
            CommentFlavor::Modern => format!(
                r#"<p188:cmLst xmlns:p188="{P188}" xmlns:a="{A}"><p188:cm id="{{00000000-0000-4000-8000-00000000C0DE}}" authorId="{id}" created="2026-01-01T10:00:00.000"><p188:pos x="10" y="10"/><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>old</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>"#
            ),
        }
    });
    let part = |name: &str, kind: &str| {
        format!(r#"<Override PartName="/ppt/{name}.xml" ContentType="{kind}+xml"/>"#)
    };
    let link = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)
    };
    let links = |all: String| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{all}</Relationships>"#
        )
    };
    let mut content = part("presentation", &format!("{TYPES}.presentation.main"))
        + &part("slides/slide1", &format!("{TYPES}.slide"))
        + &part(list_name, &format!("{types}.{list_type}"));
    let mut parts = vec![
        (
            "_rels/.rels",
            links(link(
                "rId1",
                &format!("{OFFICE}/officeDocument"),
                "ppt/presentation.xml",
            )),
        ),
        (
            "ppt/presentation.xml",
            format!(
                r#"<p:presentation xmlns:p="{P}" xmlns:r="{OFFICE}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#
            ),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            links(
                link("rId1", &format!("{OFFICE}/slide"), "slides/slide1.xml")
                    + &link(
                        "rId2",
                        &format!("{rels}/{list_type}"),
                        &format!("{list_name}.xml"),
                    ),
            ),
        ),
        (
            "ppt/slides/slide1.xml",
            format!(r#"<p:sld xmlns:p="{P}"><p:cSld><p:spTree/></p:cSld></p:sld>"#),
        ),
    ];
    if let Some(comment) = comment {
        content += &part("comments/comment1", &format!("{types}.comments"));
        parts.push((
            "ppt/slides/_rels/slide1.xml.rels",
            links(link(
                "rId1",
                &format!("{rels}/comments"),
                "../comments/comment1.xml",
            )),
        ));
        parts.push(("ppt/comments/comment1.xml", comment));
    }
    parts.push(("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{content}</Types>"#)));
    let list = list(flavor, authors);
    let mut parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    parts.push((format!("ppt/{list_name}.xml"), list.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The deck after `author` wrote "new" on its slide, saved and opened again.
fn commented(source: &[u8], flavor: CommentFlavor, author: &str, initials: &str) -> DeckSession {
    let session = DeckSession::open(source, 1).unwrap();
    let context = EditCtx::local("test");
    if session.comments().unwrap().is_empty() {
        session.set_comment_flavor(&context, flavor).unwrap();
    }
    let slide = session.slide_ids().unwrap().remove(0);
    session
        .add_comment(
            &context,
            &slide,
            author,
            initials,
            "new",
            "2026-02-01T10:00:00Z",
            0,
            0,
        )
        .unwrap();
    DeckSession::open(&session.save().unwrap(), 2).unwrap()
}

/// Every comment's text, the ID of its author in the file, and the name that stands there.
fn written(session: &DeckSession) -> Vec<(String, String, String)> {
    let package = session.package();
    let mut all: Vec<_> = package
        .comments
        .iter()
        .map(|comment| {
            let author = package
                .comment_authors
                .iter()
                .find(|author| author.id == comment.author_id);
            let name = author.map(|author| author.name.clone()).unwrap_or_default();
            (comment.text.clone(), comment.author_id.clone(), name)
        })
        .collect();
    all.sort();
    all
}

fn author_list(session: &DeckSession, flavor: CommentFlavor) -> String {
    let path = match flavor {
        CommentFlavor::Legacy => "ppt/commentAuthors.xml",
        CommentFlavor::Modern => "ppt/authors.xml",
    };
    String::from_utf8(session.package().part_bytes(path).unwrap().to_vec()).unwrap()
}

const BOTH: [CommentFlavor; 2] = [CommentFlavor::Legacy, CommentFlavor::Modern];

#[test]
fn a_new_comment_stands_under_its_author_beside_any_list() {
    let names = [
        "Ada", "Ben", "Cem", "Dora", "Eli", "Fay", "Gil", "Hana", "Ivo", "Jo",
    ];
    let ten: Vec<Author> = names
        .iter()
        .enumerate()
        .map(|(place, name)| (place, *name, "X", "AD"))
        .collect();
    let gaps = [MARY, (5, "Ben", "B", "None"), (9, "Dora", "D", "AD")];
    for flavor in BOTH {
        for authors in [&[MARY][..], &ten, &gaps] {
            for old in [None, Some(0)] {
                let saved = commented(&deck(flavor, authors, old), flavor, "Cleo", "C");
                let comments = written(&saved);
                assert_eq!(comments.len(), 1 + usize::from(old.is_some()));
                assert_eq!(
                    comments[0].2,
                    "Cleo",
                    "{flavor:?} {old:?} {}",
                    authors.len()
                );
                if old.is_some() {
                    assert_eq!(
                        comments[1],
                        ("old".into(), id(flavor, 0), authors[0].1.into())
                    );
                }
                let (before, after) = (list(flavor, authors), author_list(&saved, flavor));
                let (kept, _) = before.rsplit_once("</").unwrap();
                assert!(after.starts_with(kept), "{after}");
                assert_eq!(saved.package().comment_authors.len(), authors.len() + 1);
            }
        }
    }
}

#[test]
fn an_author_that_only_an_old_comment_names_stays_unknown() {
    for flavor in BOTH {
        let source = deck(flavor, &[MARY], Some(1));
        let comments = written(&commented(&source, flavor, "Cleo", "C"));
        assert_eq!(comments[0].2, "Cleo");
        assert_eq!(comments[1], ("old".into(), id(flavor, 1), String::new()));
    }
}

#[test]
fn an_author_of_the_list_who_writes_again_is_listed_once() {
    let same = [MARY, (1, "Ben", "B", "None"), (2, MARY.1, "M", "AD")];
    for flavor in BOTH {
        for old in [None, Some(0)] {
            for (place, name, initials, _) in same {
                let saved = commented(&deck(flavor, &same, old), flavor, name, initials);
                let new = ("new".to_owned(), id(flavor, place), name.to_owned());
                assert_eq!(written(&saved)[0], new);
                assert_eq!(saved.package().comment_authors.len(), 3);
            }
        }
    }
}

#[test]
fn a_comment_of_a_copied_slide_keeps_its_author() {
    let twins = [MARY, (1, MARY.1, MARY.2, "Windows Live")];
    for flavor in BOTH {
        let session = DeckSession::open(&deck(flavor, &twins, Some(1)), 1).unwrap();
        let slide = session.slide_ids().unwrap().remove(0);
        let context = EditCtx::local("test");
        session.duplicate_slide(&context, &slide, 1).unwrap();
        let saved = DeckSession::open(&session.save().unwrap(), 2).unwrap();
        let old = ("old".to_owned(), id(flavor, 1), MARY.1.to_owned());
        assert_eq!(written(&saved), [old.clone(), old]);
        assert_eq!(saved.package().comment_authors.len(), 2);
    }
}

#[test]
fn two_authors_that_read_alike_are_two() {
    let first = commented(
        &deck(CommentFlavor::Modern, &[MARY], None),
        CommentFlavor::Modern,
        "A:B",
        "C",
    );
    let second = commented(&first.save().unwrap(), CommentFlavor::Modern, "A", "B:C");
    let names: Vec<_> = written(&second)
        .into_iter()
        .map(|(_, _, name)| name)
        .collect();
    assert_eq!(names.len(), 2);
    assert!(
        names.contains(&"A:B".to_owned()) && names.contains(&"A".to_owned()),
        "{names:?}"
    );
}

#[test]
fn the_last_number_of_a_list_is_not_passed() {
    let last = u32::MAX as usize;
    let source = deck(
        CommentFlavor::Legacy,
        &[MARY, (last, "Ben", "B", "AD")],
        None,
    );
    let saved = commented(&source, CommentFlavor::Legacy, "Cleo", "C");
    assert_eq!(
        written(&saved)[0],
        ("new".into(), "1".into(), "Cleo".into())
    );
}

/// `source` with `new` in the place of `old` in its part `name`.
fn with(source: &[u8], name: &str, old: &str, new: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(source).unwrap();
    let part = parts.iter_mut().find(|(path, _)| path == name).unwrap();
    let xml = String::from_utf8(part.1.clone()).unwrap();
    assert_eq!(xml.matches(old).count(), 1);
    part.1 = xml.replace(old, new).into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn an_author_whose_number_another_has_gets_one_of_their_own() {
    let cleo = (0, "Cleo", "C", "None");
    for flavor in BOTH {
        for old in [None, Some(0)] {
            let saved = commented(&deck(flavor, &[MARY, cleo], old), flavor, "Cleo", "C");
            assert_eq!(written(&saved)[0].2, "Cleo");
            let saved = commented(&deck(flavor, &[MARY, cleo], old), flavor, MARY.1, MARY.2);
            assert_eq!(written(&saved)[0].1, id(flavor, 0));
            if flavor == CommentFlavor::Legacy {
                assert!(author_list(&saved, flavor).contains("lastIdx=\"5\""));
            }
        }
    }
}

#[test]
fn an_author_whose_comments_are_counted_out_is_listed_again() {
    let list = "ppt/commentAuthors.xml";
    for old in [None, Some(0)] {
        let source = deck(CommentFlavor::Legacy, &[MARY], old);
        let source = with(&source, list, "lastIdx=\"4\"", "lastIdx=\"4294967295\"");
        let once = commented(&source, CommentFlavor::Legacy, MARY.1, MARY.2);
        let twice = commented(&once.save().unwrap(), CommentFlavor::Legacy, MARY.1, MARY.2);
        let new = ("new".to_owned(), "1".to_owned(), MARY.1.to_owned());
        assert_eq!(written(&twice)[..2], [new.clone(), new]);
        assert_eq!(twice.package().comment_authors.len(), 2);
    }
}

#[test]
fn an_answer_whose_comment_is_gone_does_not_go_to_a_new_one() {
    let source = deck(CommentFlavor::Legacy, &[MARY], Some(3));
    let answer = format!(
        r#"</p:text><p:extLst><p:ext uri="{{C676402C-5697-4E1C-873F-D02D1690AC5C}}"><p15:threadingInfo xmlns:p15="{P15}" timeZoneBias="0"><p15:parentCm authorId="4" idx="1"/></p15:threadingInfo></p:ext></p:extLst>"#
    );
    let source = with(&source, "ppt/comments/comment1.xml", "</p:text>", &answer);
    let saved = commented(&source, CommentFlavor::Legacy, "Cleo", "C");
    assert_eq!(written(&saved)[0].2, "Cleo");
    let comments = saved.comments().unwrap();
    assert!(comments.iter().all(|comment| comment.parent_id.is_none()));
}
