use std::collections::BTreeMap;
use std::io::Read;

use ooxml_pdf::{
    Artifact, ArtifactKind, Color, Document, Element, ElementId, FillRule, Kid, LinkTarget,
    Metadata, Op, Page, Paint, Path, PathSeg, PdfError, Point, Rect, Role, Structure, WriteOptions,
    write,
};

fn mark(at: f32) -> Op {
    let point = |x, y| Point { x, y };
    Op::FillPath {
        path: Path(vec![
            PathSeg::MoveTo(point(at, at)),
            PathSeg::LineTo(point(at + 1.0, at)),
            PathSeg::LineTo(point(at, at + 1.0)),
            PathSeg::Close,
        ]),
        rule: FillRule::NonZero,
        paint: Paint::Solid(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 255,
        }),
    }
}

fn page(ops: Vec<Op>) -> Page {
    Page {
        width: 100.0,
        height: 100.0,
        label: None,
        ops,
        artifacts: Vec::new(),
    }
}

fn content(page: u32, ops: std::ops::Range<usize>) -> Kid {
    Kid::Content { page, ops }
}

fn element(role: Role, kids: Vec<Kid>) -> Element {
    let mut element = Element::new(role);
    element.kids = kids;
    element
}

/// A heading, a paragraph over two pages with a picture in it, and marks no element holds.
fn sample() -> Document {
    let mut figure = element(Role::Figure, vec![content(1, 1..2)]);
    figure.alt = Some("A cat".into());
    let mut paragraph = element(
        Role::Paragraph,
        vec![
            content(0, 2..4),
            content(1, 0..1),
            Kid::Element(ElementId(2)),
        ],
    );
    paragraph.lang = Some("de-DE".into());
    let mut first = page((0..5).map(|at| mark(at as f32)).collect());
    first.artifacts.push(Artifact {
        ops: 4..5,
        kind: ArtifactKind::Footer,
    });
    Document {
        pages: vec![first, page((0..3).map(|at| mark(at as f32)).collect())],
        lang: Some("en".into()),
        metadata: Some(Metadata {
            title: Some("Cats & <dogs>".into()),
            ..Metadata::default()
        }),
        structure: Some(Structure {
            elements: vec![
                element(Role::Heading(1), vec![content(0, 1..2)]),
                paragraph,
                figure,
            ],
            kids: vec![ElementId(0), ElementId(1)],
            ..Structure::default()
        }),
        ..Document::default()
    }
}

fn bytes(doc: &Document) -> Vec<u8> {
    write(doc, &WriteOptions::default()).unwrap().bytes
}

fn find(bytes: &[u8], text: &str, from: usize) -> Option<usize> {
    let found = bytes[from..]
        .windows(text.len())
        .position(|part| part == text.as_bytes());
    found.map(|at| from + at)
}

fn number(text: &str, key: &str) -> usize {
    let rest = &text[text.find(key).unwrap() + key.len()..];
    let digits: String = rest
        .trim_start()
        .chars()
        .take_while(char::is_ascii_digit)
        .collect();
    digits.parse().unwrap()
}

/// The dictionary and the inflated data of the stream object that starts at `start`.
fn stream(bytes: &[u8], start: usize) -> (String, Vec<u8>) {
    let at = find(bytes, "stream\n", start).unwrap();
    let dict = String::from_utf8_lossy(&bytes[start..at]).into_owned();
    let data = &bytes[at + 7..][..number(&dict, "/Length")];
    let mut inflated = Vec::new();
    flate2::read::ZlibDecoder::new(data)
        .read_to_end(&mut inflated)
        .unwrap();
    (dict, inflated)
}

/// Every object of a file as its cross-reference stream finds it.
fn objects(bytes: &[u8]) -> BTreeMap<usize, String> {
    let tail = String::from_utf8_lossy(&bytes[bytes.len() - 40..]).into_owned();
    let (dict, entries) = stream(bytes, number(&tail, "startxref"));
    assert!(dict.contains("/XRef"), "{dict}");
    let size = number(&dict, "/Size");
    let width = entries.len() / size;
    assert_eq!(entries.len(), size * width);
    let field = |entry: &[u8]| {
        entry[1..width - 2]
            .iter()
            .fold(0, |value, &byte| value << 8 | usize::from(byte))
    };
    let entries: Vec<_> = entries.chunks_exact(width).collect();
    let mut found = BTreeMap::new();
    for (id, entry) in entries.iter().enumerate() {
        let index = usize::from(entry[width - 2]) << 8 | usize::from(entry[width - 1]);
        let text = match entry[0] {
            1 => {
                let start = field(entry);
                let end = find(bytes, "endobj", start).unwrap();
                let text = String::from_utf8_lossy(&bytes[start..end]).into_owned();
                let head = format!("{id} 0 obj");
                assert!(text.starts_with(&head), "object {id} at {start}: {text}");
                text[head.len()..].to_owned()
            }
            2 => {
                let holder = entries[field(entry)];
                assert_eq!(holder[0], 1);
                let (dict, data) = stream(bytes, field(holder));
                assert!(dict.contains("/ObjStm"), "{dict}");
                let first = number(&dict, "/First");
                let head: Vec<usize> = std::str::from_utf8(&data[..first])
                    .unwrap()
                    .split_whitespace()
                    .map(|part| part.parse().unwrap())
                    .collect();
                assert_eq!(head.len(), 2 * number(&dict, "/N"));
                assert_eq!(head[2 * index], id);
                let end = head
                    .get(2 * index + 3)
                    .map_or(data.len(), |end| first + end);
                String::from_utf8_lossy(&data[first + head[2 * index + 1]..end]).into_owned()
            }
            _ => {
                assert_eq!(id, 0, "every object has a place");
                assert_eq!(field(entry), 0);
                continue;
            }
        };
        let text = text.split_whitespace().collect::<Vec<_>>().join(" ");
        let text = text
            .replace(" /", "/")
            .replace(" [", "[")
            .replace("[ ", "[");
        found.insert(id, text);
    }
    found
}

fn with<'a>(objects: &'a BTreeMap<usize, String>, text: &str) -> (usize, &'a str) {
    let mut found = objects.iter().filter(|(_, object)| object.contains(text));
    let (&id, object) = found
        .next()
        .unwrap_or_else(|| panic!("no object with {text}"));
    assert!(found.next().is_none(), "two objects with {text}");
    (id, object)
}

fn page_content(bytes: &[u8], objects: &BTreeMap<usize, String>, page: usize) -> String {
    let pages: Vec<_> = objects
        .values()
        .filter(|object| object.contains("/Type/Page/"))
        .collect();
    let id = number(pages[page], "/Contents");
    let start = find(bytes, &format!("\n{id} 0 obj"), 0).unwrap();
    String::from_utf8(stream(bytes, start).1).unwrap()
}

#[test]
fn each_element_points_to_its_content_and_back() {
    let bytes = bytes(&sample());
    let objects = objects(&bytes);
    let (document, root) = with(&objects, "/S/Document");
    let (heading, heading_text) = with(&objects, "/S/H1");
    let (paragraph, paragraph_text) = with(&objects, "/S/P");
    let (figure, figure_text) = with(&objects, "/S/Figure");
    assert!(
        root.contains(&format!("{heading} 0 R {paragraph} 0 R")),
        "{root}"
    );
    for (text, parent) in [
        (heading_text, document),
        (paragraph_text, document),
        (figure_text, paragraph),
    ] {
        assert!(text.contains(&format!("/P {parent} 0 R")), "{text}");
    }
    assert!(paragraph_text.contains("de-DE") && figure_text.contains("A cat"));
    assert!(
        paragraph_text.contains(&format!("{figure} 0 R")),
        "{paragraph_text}"
    );
    assert!(
        paragraph_text.contains("/MCID 0"),
        "the second page is named: {paragraph_text}"
    );

    let (_, tree) = with(&objects, "/Type/StructTreeRoot");
    assert!(tree.contains("/ParentTreeNextKey 2"), "{tree}");
    let parents = |page: usize| {
        let nums = &tree[tree.find("/Nums").unwrap()..];
        let id = number(nums, &format!("{page} "));
        objects[&id].clone()
    };
    assert_eq!(parents(0), format!("[{heading} 0 R {paragraph} 0 R]"));
    assert_eq!(parents(1), format!("[{paragraph} 0 R {figure} 0 R]"));
    for page in objects
        .values()
        .filter(|object| object.contains("/Type/Page/"))
    {
        assert!(
            page.contains("/StructParents") && page.contains("/Tabs"),
            "{page}"
        );
    }
    let (_, catalog) = with(&objects, "/Catalog");
    assert!(
        catalog.contains("/Marked true") && !catalog.contains("/Metadata"),
        "{catalog}"
    );
}

#[test]
fn everything_painted_is_content_or_an_artifact() {
    let bytes = bytes(&sample());
    let objects = objects(&bytes);
    for (page, marks) in [
        (0, ["/H1 <</MCID 0>>", "/P <</MCID 1>>"]),
        (1, ["/P <</MCID 0>>", "/Figure <</MCID 1>>"]),
    ] {
        let text = page_content(&bytes, &objects, page);
        let mut open = false;
        let mut painted = 0;
        for line in text.lines() {
            match line {
                line if line.ends_with("BDC") || line.ends_with("BMC") => {
                    assert!(!std::mem::replace(&mut open, true), "{text}");
                }
                "EMC" => assert!(std::mem::replace(&mut open, false), "{text}"),
                "f" => {
                    assert!(open, "{text}");
                    painted += 1;
                }
                _ => (),
            }
        }
        assert!(!open);
        assert_eq!(painted, [5, 3][page]);
        for mark in marks {
            assert_eq!(text.matches(mark).count(), 1, "{text}");
        }
        assert_eq!(text.matches("/Artifact BMC").count(), 1, "{text}");
    }
}

#[test]
fn more_elements_than_one_object_stream_holds_are_all_found() {
    let mut doc = sample();
    let count = 450;
    doc.pages = vec![page((0..count).map(|at| mark(at as f32 / 10.0)).collect())];
    doc.structure = Some(Structure {
        elements: (0..count)
            .map(|at| element(Role::Paragraph, vec![content(0, at..at + 1)]))
            .collect(),
        kids: (0..count as u32).map(ElementId).collect(),
        ..Structure::default()
    });
    let bytes = bytes(&doc);
    let objects = objects(&bytes);
    let paragraphs = objects
        .values()
        .filter(|object| object.contains("/StructElem"));
    assert_eq!(paragraphs.count(), count + 1);
    let streams = objects
        .values()
        .filter(|object| object.contains("/ObjStm"))
        .count();
    assert!(streams > 1, "{streams}");
}

#[test]
fn a_table_says_what_its_cells_head_and_how_far_they_reach() {
    let mut doc = sample();
    let mut head = element(Role::ColumnHeader, vec![content(0, 0..1)]);
    head.col_span = 2;
    let mut side = element(Role::RowHeader, vec![content(0, 1..2)]);
    side.row_span = 3;
    let holds = |ids: &[u32]| ids.iter().map(|&id| Kid::Element(ElementId(id))).collect();
    doc.structure = Some(Structure {
        elements: vec![
            element(Role::Table, holds(&[1, 3])),
            element(Role::Row, holds(&[2])),
            head,
            element(Role::Row, holds(&[4, 5])),
            side,
            element(Role::Cell, Vec::new()),
        ],
        kids: vec![ElementId(0)],
        ..Structure::default()
    });
    let objects = objects(&bytes(&doc));
    let count = |text: &str| {
        objects
            .values()
            .filter(|object| object.contains(text))
            .count()
    };
    assert_eq!(
        [count("/S/Table"), count("/S/TR"), count("/S/TH")],
        [1, 2, 2]
    );
    let (_, head) = with(&objects, "/Scope/Column");
    assert!(
        head.contains("/O/Table") && head.contains("/ColSpan 2"),
        "{head}"
    );
    assert!(!head.contains("/RowSpan"), "{head}");
    let (_, side) = with(&objects, "/Scope/Row");
    assert!(
        side.contains("/RowSpan 3") && !side.contains("/ColSpan"),
        "{side}"
    );
    let (_, empty) = with(&objects, "/S/TD");
    assert!(!empty.contains("/K") && !empty.contains("/A["), "{empty}");
}

#[test]
fn the_pieces_of_a_link_in_a_line_are_one_place() {
    let area = |x: f32, y: f32, height: f32| Op::Link {
        rects: vec![Rect {
            x,
            y,
            width: 5.0,
            height,
        }],
        target: LinkTarget::Uri("https://example.com/".into()),
    };
    let place = |x: f32| area(x, 1.0, 3.0);
    let mut doc = sample();
    doc.structure = None;
    let between = [Op::PushState, Op::PopState];
    doc.pages[0].ops.push(place(1.0));
    doc.pages[0].ops.extend(between);
    doc.pages[0].ops.extend([place(6.001), place(20.0)]);
    let plain = write(&doc, &WriteOptions::default()).unwrap().bytes;
    let plain = String::from_utf8_lossy(&plain);
    assert_eq!(plain.matches("/Subtype /Link").count(), 3);

    let at = |op: usize| Kid::Link { page: 0, op };
    doc.structure = Some(Structure {
        elements: vec![
            element(Role::Paragraph, vec![Kid::Element(ElementId(1))]),
            element(Role::Link, vec![content(0, 0..4), at(5), at(8), at(9)]),
        ],
        kids: vec![ElementId(0)],
        ..Structure::default()
    });
    let objects = objects(&bytes(&doc));
    let (_, held) = with(&objects, "/S/Link");
    assert_eq!(held.matches("/Type/OBJR").count(), 2, "{held}");
    let count = |text: &str| objects.values().filter(|part| part.contains(text)).count();
    assert_eq!(count("/Subtype/Link"), 2);

    doc.pages[0].ops[5] = area(1.0, 1.0, 0.05);
    doc.pages[0].ops[8] = area(1.0, 1.08, 0.05);
    let objects = self::objects(&bytes(&doc));
    let (_, held) = with(&objects, "/S/Link");
    assert_eq!(held.matches("/Type/OBJR").count(), 3, "{held}");
}

#[test]
fn words_as_they_are_read_stand_in_their_element() {
    let mut doc = sample();
    let mut words = element(Role::Span, vec![content(0, 1..2)]);
    words.words = Some("abc".into());
    doc.structure = Some(Structure {
        elements: vec![
            element(Role::Paragraph, vec![Kid::Element(ElementId(1))]),
            words,
        ],
        kids: vec![ElementId(0)],
        ..Structure::default()
    });
    let objects = objects(&bytes(&doc));
    let (_, span) = with(&objects, "/S/Span");
    assert!(span.contains("/ActualText(abc)"), "{span}");
}

#[test]
fn a_link_over_two_lines_is_one_element_with_both_its_places() {
    let place = |y: f32| Op::Link {
        rects: vec![Rect {
            x: 1.0,
            y,
            width: 5.0,
            height: 3.0,
        }],
        target: LinkTarget::Uri("https://example.com/".into()),
    };
    let file = |kids: Vec<Kid>| {
        let mut doc = sample();
        doc.pages[0].ops.extend([place(1.0), place(9.0)]);
        let mut figure = element(Role::Figure, vec![content(0, 0..4)]);
        figure.alt = Some("A cat".into());
        let holds = |id: u32| vec![Kid::Element(ElementId(id))];
        doc.structure = Some(Structure {
            elements: vec![
                element(Role::Paragraph, holds(1)),
                element(Role::Link, [holds(2), kids].concat()),
                figure,
            ],
            kids: vec![ElementId(0)],
            ..Structure::default()
        });
        write(&doc, &WriteOptions::default()).map(|output| output.bytes)
    };
    let at = |op: usize| Kid::Link { page: 0, op };
    let bytes = file(vec![at(5), at(6)]).unwrap();
    let objects = objects(&bytes);
    let (link, held) = with(&objects, "/S/Link");
    assert_eq!(held.matches("/Type/OBJR").count(), 2, "{held}");
    let (_, tree) = with(&objects, "/Type/StructTreeRoot");
    assert!(tree.contains("/ParentTreeNextKey 4"), "{tree}");
    for key in [2, 3] {
        assert!(tree.contains(&format!("{key} {link} 0 R")), "{tree}");
        let (id, annotation) = with(&objects, &format!("/StructParent {key}"));
        assert!(annotation.contains("/Subtype/Link"), "{annotation}");
        assert!(annotation.contains("/Contents (A cat)"), "{annotation}");
        assert!(held.contains(&format!("/Obj {id} 0 R")), "{held}");
    }
    assert!(file(vec![at(5)]).is_ok());
    for kids in [vec![at(5), at(5)], vec![at(4)], vec![at(7)]] {
        assert!(matches!(file(kids), Err(PdfError::InvalidDocument(_))));
    }
}

#[test]
fn the_limit_of_a_tagged_file_is_that_of_its_finished_size() {
    let mut doc = sample();
    let first = doc.pages[0].ops.len();
    let places = (0..300).map(|at| Op::Link {
        rects: vec![Rect {
            x: 1.0,
            y: at as f32 / 4.0,
            width: 5.0,
            height: 0.2,
        }],
        target: LinkTarget::Uri("https://example.com/".into()),
    });
    doc.pages[0].ops.extend(places);
    let mut figure = element(Role::Figure, vec![content(0, 0..4)]);
    figure.alt = Some("A cat ".repeat(100));
    let mut kids = vec![Kid::Element(ElementId(1))];
    kids.extend((first..first + 300).map(|op| Kid::Link { page: 0, op }));
    doc.structure = Some(Structure {
        elements: vec![element(Role::Link, kids), figure],
        kids: vec![ElementId(0)],
        ..Structure::default()
    });
    let size = bytes(&doc).len() as u64;
    let limited = |limit: u64| write(&doc, &WriteOptions::default().max_bytes(limit));
    assert_eq!(limited(size).unwrap().bytes.len() as u64, size);
    assert!(matches!(
        limited(size - 1),
        Err(PdfError::MaxBytesExceeded { .. })
    ));
}

#[test]
fn a_tagged_file_packs_every_object_that_is_no_stream() {
    let mut doc = sample();
    let tagged = bytes(&doc);
    let packed = objects(&tagged);
    let loose = |text: &str| String::from_utf8_lossy(&tagged).matches(text).count();
    assert_eq!(loose("\nendobj"), loose("\nendstream\nendobj"));
    doc.structure = None;
    let plain = String::from_utf8_lossy(&bytes(&doc)).into_owned();
    assert!(plain.contains("/Type /Pages") && !plain.contains("/ObjStm"));
    let (_, pages) = with(&packed, "/Type/Pages");
    assert!(pages.contains("/Count 2"), "{pages}");
    let (info, _) = with(&packed, "/Title (");
    let tail = String::from_utf8_lossy(&tagged[tagged.len() - 40..]).into_owned();
    let (trailer, _) = stream(&tagged, number(&tail, "startxref"));
    assert_eq!(number(&trailer, "/Info"), info, "{trailer}");
}

#[test]
fn a_structure_that_is_no_tree_is_refused() {
    let refused = |change: &dyn Fn(&mut Document)| {
        let mut doc = sample();
        change(&mut doc);
        matches!(
            write(&doc, &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        )
    };
    let elements = |doc: &mut Document, change: &dyn Fn(&mut Structure)| {
        change(doc.structure.as_mut().unwrap());
    };
    assert!(!refused(&|_| ()));
    assert!(refused(&|doc| elements(doc, &|tree| tree
        .kids
        .push(ElementId(1)))));
    assert!(refused(&|doc| elements(doc, &|tree| tree
        .kids
        .push(ElementId(9)))));
    assert!(refused(&|doc| elements(doc, &|tree| tree.kids.truncate(1))));
    assert!(refused(&|doc| elements(doc, &|tree| {
        tree.elements[2].kids.push(Kid::Element(ElementId(2)));
    })));
    for kid in [
        content(2, 0..1),
        content(0, 4..5),
        content(0, 1..2),
        content(0, 2..9),
    ] {
        assert!(refused(&|doc| elements(doc, &|tree| tree.elements[2]
            .kids
            .push(kid.clone()))));
    }
    assert!(refused(&|doc| {
        doc.pages[1].ops[2] = Op::PushState;
        elements(doc, &|tree| tree.elements[2].kids.push(content(1, 2..3)));
    }));
}

#[test]
fn a_language_that_is_no_tag_is_left_out() {
    let mut doc = sample();
    doc.structure.as_mut().unwrap().elements[1].lang = Some("no tag".into());
    let objects = objects(&bytes(&doc));
    assert!(!objects.values().any(|object| object.contains("no tag")));
}
