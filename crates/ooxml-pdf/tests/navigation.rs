use std::io::{self, Read};

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Affine, Artifact, ArtifactKind, Document, LinkTarget, Op, OutlineItem, Page, PdfError, Point,
    Rect, Warning, WarningKind, WriteOptions, write,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn page(ops: Vec<Op>) -> Page {
    Page {
        width: 120.0,
        height: 80.0,
        label: None,
        ops,
        artifacts: Vec::new(),
    }
}

fn document(ops: Vec<Op>) -> Document {
    Document {
        pages: vec![page(ops)],
        ..Document::default()
    }
}

fn rect() -> Rect {
    Rect {
        x: 2.0,
        y: 3.0,
        width: 4.0,
        height: 5.0,
    }
}

fn link(target: LinkTarget) -> Op {
    Op::Link {
        rects: vec![rect()],
        target,
    }
}

fn dest(name: &str, x: f32, y: f32) -> Op {
    Op::Dest {
        name: name.into(),
        point: Point { x, y },
    }
}

fn item(title: &str, dest: &str, children: Vec<OutlineItem>) -> OutlineItem {
    OutlineItem {
        title: title.into(),
        dest: dest.into(),
        children,
    }
}

fn has(bytes: &[u8], needle: &str) -> bool {
    bytes
        .windows(needle.len())
        .any(|window| window == needle.as_bytes())
}

fn missing(what: &str) -> io::Error {
    io::Error::other(format!("missing {what}"))
}

fn object_with<'a>(pdf: &'a str, marker: &str) -> io::Result<(&'a str, &'a str)> {
    pdf.split("\nendobj")
        .filter_map(|part| part.split_once(" obj\n"))
        .find(|(_, body)| body.contains(marker))
        .and_then(|(header, body)| header.lines().last().map(|line| (line, body)))
        .ok_or_else(|| missing(marker))
}

fn content(bytes: &[u8]) -> io::Result<String> {
    let marker = b"\nstream\n";
    let start = bytes
        .windows(marker.len())
        .position(|window| window == marker)
        .ok_or_else(|| missing("stream"))?;
    let data = bytes
        .get(start + marker.len()..)
        .ok_or_else(|| missing("stream data"))?;
    let mut content = String::new();
    ZlibDecoder::new(data).read_to_string(&mut content)?;
    Ok(content)
}

#[test]
fn writes_link_rectangles_in_page_space_with_quads_and_actions() -> TestResult {
    let doc = document(vec![
        Op::PushState,
        Op::Transform(Affine([0.0, 1.0, -1.0, 0.0, 30.0, 10.0])),
        Op::Group {
            opacity: 0.5,
            ops: vec![Op::Link {
                rects: vec![
                    rect(),
                    Rect { x: 12.0, ..rect() },
                    Rect {
                        width: 0.0,
                        ..rect()
                    },
                ],
                target: LinkTarget::Uri("HTTPS://example.test/".into()),
            }],
        },
        Op::PopState,
        link(LinkTarget::Dest("start".into())),
        Op::Transform(Affine([1.0, 0.0, 0.0, 0.0, 0.0, 0.0])),
        link(LinkTarget::Uri("mailto:person@example.test".into())),
        dest("start", 0.0, 0.0),
    ]);
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 3);
    assert_eq!(pdf.matches("/Border [0 0 0]").count(), 3);
    assert_eq!(pdf.matches("/QuadPoints").count(), 2);
    for marker in [
        "/Annots [",
        "/Rect [22 64 27 68]",
        "/QuadPoints [22 68 22 64 27 64 27 68]",
        "/Rect [22 54 27 58]",
        "/Rect [2 72 6 77]",
        "/S /URI",
        "/URI (HTTPS://example.test/)",
        "/S /GoTo",
        "/D (start)",
    ] {
        assert!(pdf.contains(marker), "missing {marker}");
    }
    Ok(())
}

#[test]
fn writes_uri_strings_without_changing_their_bytes() -> TestResult {
    let ascii = r"https://example.com/a(b)\c)";
    let unicode = r"https://example.com/a(b)\c?q=é";
    let doc = document(vec![
        link(LinkTarget::Uri(ascii.into())),
        link(LinkTarget::Uri(unicode.into())),
    ]);
    let output = write(&doc, &WriteOptions::default())?;
    assert!(has(
        &output.bytes,
        r"/URI (https://example.com/a\(b\)\\c\))"
    ));
    let hex = output
        .bytes
        .split(|&byte| byte == b'\n')
        .find_map(|line| {
            line.trim_ascii_start()
                .strip_prefix(b"/URI <")?
                .strip_suffix(b">")
        })
        .ok_or_else(|| missing("hexadecimal URI string"))?;
    let (pairs, remainder) = hex.as_chunks::<2>();
    assert!(remainder.is_empty());
    let decoded = pairs
        .iter()
        .map(|pair| Ok(u8::from_str_radix(std::str::from_utf8(pair)?, 16)?))
        .collect::<Result<Vec<_>, Box<dyn std::error::Error>>>()?;
    assert_eq!(decoded, unicode.as_bytes());
    Ok(())
}

#[test]
fn rejects_disallowed_uri_schemes() {
    for uri in [
        "javascript:alert(1)",
        "file:///tmp/example",
        "ftp://example.test",
        "//example.test",
        " https://example.test",
    ] {
        assert!(matches!(
            write(
                &document(vec![link(LinkTarget::Uri(uri.into()))]),
                &WriteOptions::default()
            ),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn rejects_ascii_controls_in_uris() {
    for byte in (0..=0x1f_u8).chain([0x7f]) {
        let uri = format!("https://example.com/a{}b", char::from(byte));
        assert!(
            matches!(
                write(
                    &document(vec![link(LinkTarget::Uri(uri))]),
                    &WriteOptions::default()
                ),
                Err(PdfError::InvalidDocument(_))
            ),
            "accepted control byte {byte:#04x}"
        );
    }
}

#[test]
fn writes_sorted_destinations_and_keeps_the_first_duplicate() -> TestResult {
    let mut doc = document(vec![
        dest("z", 1.0, 2.0),
        Op::Transform(Affine([1.0, 0.0, 0.0, 1.0, 5.0, 6.0])),
        dest("a", 3.0, 4.0),
        Op::Transform(Affine([1.0, 0.0, 0.0, 0.0, 0.0, 0.0])),
        Op::Group {
            opacity: 0.5,
            ops: vec![dest("singular", 3.0, 4.0)],
        },
    ]);
    doc.pages.push(page(vec![dest("a", 50.0, 60.0)]));
    let output = write(&doc, &WriteOptions::default())?;
    assert_eq!(output.warnings.len(), 1);
    assert!(
        output
            .warnings
            .iter()
            .any(|warning| warning.page == Some(1))
    );
    let pdf = String::from_utf8_lossy(&output.bytes);
    let (page, _) = object_with(&pdf, "/Type /Page\n")?;
    let (_, catalog) = object_with(&pdf, "/Type /Catalog")?;
    assert!(catalog.contains("/Names <<"));
    assert!(catalog.contains("/Dests "));
    let first = format!("(a) [{page} R /XYZ 8 70 null]");
    let last = format!("(z) [{page} R /XYZ 1 78 null]");
    let (_, tree) = object_with(&pdf, &first)?;
    let (_, remaining) = tree.split_once(&first).ok_or_else(|| missing(&first))?;
    assert!(remaining.contains(&format!("(singular) [{page} R /XYZ 8 74 null]")));
    assert!(remaining.contains(&last));
    assert_eq!(pdf.matches("(a)").count(), 1);
    Ok(())
}

#[test]
fn writes_name_tree_children_with_disjoint_sorted_limits() -> TestResult {
    let doc = document(
        (0..70)
            .rev()
            .map(|index| dest(&format!("name-{index:02}"), 0.0, 0.0))
            .collect(),
    );
    let output = write(&doc, &WriteOptions::default())?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    let (first, _) = object_with(&pdf, "/Limits [(name-00) (name-63)]")?;
    let (last, _) = object_with(&pdf, "/Limits [(name-64) (name-69)]")?;
    let (root, _) = object_with(&pdf, &format!("/Kids [{first} R {last} R]"))?;
    let (_, catalog) = object_with(&pdf, "/Type /Catalog")?;
    assert!(catalog.contains(&format!("/Dests {root} R")));
    Ok(())
}

#[test]
fn omits_actions_for_missing_destinations_and_warns() -> TestResult {
    let mut doc = document(vec![link(LinkTarget::Dest("missing-link".into()))]);
    doc.outline = vec![item("Missing", "missing-outline", Vec::new())];
    let output = write(&doc, &WriteOptions::default())?;
    for (page, name) in [(Some(0), "missing-link"), (None, "missing-outline")] {
        assert!(output.warnings.contains(&Warning {
            page,
            kind: WarningKind::DestinationMissing { name: name.into() },
        }));
    }
    let pdf = String::from_utf8_lossy(&output.bytes);
    let (_, link) = object_with(&pdf, "/Subtype /Link")?;
    let (_, item) = object_with(&pdf, "/Title (Missing)")?;
    assert!(!link.contains("/A "));
    assert!(!item.contains("/Dest "));
    assert!(!pdf.contains("/Dests "));
    Ok(())
}

#[test]
fn writes_open_outline_hierarchy_with_unicode_titles() -> TestResult {
    let mut doc = document(vec![dest("start", 0.0, 0.0)]);
    doc.outline = vec![
        item(
            "First",
            "start",
            vec![item(
                "章",
                "start",
                vec![item("Grandchild", "start", Vec::new())],
            )],
        ),
        item("Last", "start", Vec::new()),
    ];
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    let pdf = String::from_utf8_lossy(&output.bytes);
    let (root_id, root) = object_with(&pdf, "/Type /Outlines")?;
    let (first_id, first) = object_with(&pdf, "/Title (First)")?;
    let (last_id, last) = object_with(&pdf, "/Title (Last)")?;
    let (child_id, child) = object_with(&pdf, &format!("/Parent {first_id} R"))?;
    let (grandchild_id, grandchild) = object_with(&pdf, "/Title (Grandchild)")?;
    assert!(
        child
            .lines()
            .any(|line| line.trim().eq_ignore_ascii_case("/Title <FEFF7AE0>"))
    );
    for (body, key, id) in [
        (root, "First", first_id),
        (root, "Last", last_id),
        (first, "Parent", root_id),
        (last, "Parent", root_id),
        (first, "Next", last_id),
        (last, "Prev", first_id),
        (first, "First", child_id),
        (first, "Last", child_id),
        (child, "Parent", first_id),
        (child, "First", grandchild_id),
        (child, "Last", grandchild_id),
        (grandchild, "Parent", child_id),
    ] {
        assert!(body.contains(&format!("/{key} {id} R")));
    }
    for (body, count) in [(root, 4), (first, 2), (child, 1)] {
        assert!(body.contains(&format!("/Count {count}\n")));
    }
    for body in [first, last, child, grandchild] {
        assert!(body.contains("/Dest (start)"));
    }
    Ok(())
}

#[test]
fn writes_deep_outlines_without_recursing_on_the_input() -> TestResult {
    let mut doc = document(vec![dest("start", 0.0, 0.0)]);
    for _ in 0..2048 {
        doc.outline = vec![item("Section", "start", doc.outline)];
    }
    let result = write(&doc, &WriteOptions::default());
    while let Some(node) = doc.outline.pop() {
        doc.outline = node.children;
    }
    let output = result?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/Title (Section)").count(), 2048);
    let (_, root) = object_with(&pdf, "/Type /Outlines")?;
    assert!(root.contains("/Count 2048\n"));
    Ok(())
}

#[test]
fn writes_only_page_label_transitions_with_absolute_decimal_numbers() -> TestResult {
    let doc = Document {
        pages: [
            None,
            Some("A"),
            Some("A"),
            None,
            None,
            Some("B"),
            Some(""),
            None,
        ]
        .into_iter()
        .map(|label| Page {
            label: label.map(str::to_owned),
            ..page(Vec::new())
        })
        .collect(),
        ..Document::default()
    };
    let output = write(&doc, &WriteOptions::default())?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert!(pdf.contains("/PageLabels "));
    let (_, labels) = object_with(&pdf, "/Nums [")?;
    let normalized = labels.split_whitespace().collect::<Vec<_>>().join(" ");
    assert!(normalized.contains(concat!(
        "/Nums [0 << /S /D /St 1 >> 1 << /P (A) >> 3 << /S /D /St 4 >> ",
        "5 << /P (B) >> 6 << /P () >> 7 << /S /D /St 8 >>]"
    )));
    let blank = write(&document(Vec::new()), &WriteOptions::default())?;
    assert!(!has(&blank.bytes, "/PageLabels"));
    Ok(())
}

#[test]
fn writes_language_and_validates_nonempty_tags() -> TestResult {
    let doc = Document {
        lang: Some("en-Latn-US-123".into()),
        ..document(Vec::new())
    };
    let output = write(&doc, &WriteOptions::default())?;
    assert!(has(&output.bytes, "/Lang (en-Latn-US-123)"));
    let blank = write(&document(Vec::new()), &WriteOptions::default())?;
    assert!(!has(&blank.bytes, "/Lang "));
    for lang in ["", "en_US", "français", "has spaces", &"a".repeat(36)] {
        let doc = Document {
            lang: Some(lang.into()),
            ..document(Vec::new())
        };
        assert!(matches!(
            write(&doc, &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        ));
    }
    Ok(())
}

#[test]
fn wraps_top_level_artifacts_around_graphics_state_operators() -> TestResult {
    let mut doc = document(vec![
        Op::PushState,
        Op::PushState,
        Op::PopState,
        Op::PopState,
        Op::PushState,
        Op::PopState,
    ]);
    for page in &mut doc.pages {
        page.artifacts = vec![
            Artifact {
                ops: 4..6,
                kind: ArtifactKind::PageNumber,
            },
            Artifact {
                ops: 1..3,
                kind: ArtifactKind::Header,
            },
            Artifact {
                ops: 3..4,
                kind: ArtifactKind::Footer,
            },
            Artifact {
                ops: 6..6,
                kind: ArtifactKind::Other,
            },
        ];
    }
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    assert!(has(&output.bytes, "/MarkInfo <<"));
    assert!(has(&output.bytes, "/Marked true"));
    assert_eq!(
        content(&output.bytes)?,
        concat!(
            "1 0 0 -1 0 80 cm\nq\n",
            "/Artifact << /Type /Pagination /Subtype /Header >> BDC\nq\nQ\nEMC\n",
            "/Artifact << /Type /Pagination /Subtype /Footer >> BDC\nQ\nEMC\n",
            "/Artifact << /Type /Pagination >> BDC\nq\nQ\nEMC\n",
            "/Artifact << /Type /Pagination >> BDC\nEMC\n",
        )
    );
    let blank = write(&document(Vec::new()), &WriteOptions::default())?;
    assert!(!has(&blank.bytes, "/MarkInfo"));
    Ok(())
}

#[test]
fn rejects_overlapping_and_out_of_range_artifacts() {
    for ranges in [&[(0, 2), (1, 2)][..], &[(0, 3)]] {
        let mut doc = document(vec![Op::PushState, Op::PopState]);
        for page in &mut doc.pages {
            page.artifacts = ranges
                .iter()
                .map(|&(start, end)| Artifact {
                    ops: start..end,
                    kind: ArtifactKind::Other,
                })
                .collect();
        }
        assert!(matches!(
            write(&doc, &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn stops_under_a_small_memory_budget_for_links_and_outlines() {
    let links = vec![link(LinkTarget::Uri("http://example.test".into())); 20_000];
    let outline = vec![item("Outline", "start", Vec::new()); 20_000];
    let doc = document(links);
    let outlines_only = Document {
        outline: outline.clone(),
        ..document(vec![dest("start", 0.0, 0.0)])
    };
    let combined = Document {
        outline,
        ..doc.clone()
    };
    let limit = 4096;
    for doc in [doc, outlines_only, combined] {
        assert_eq!(
            write(&doc, &WriteOptions::default().max_memory(limit)),
            Err(PdfError::MemoryBudgetExceeded { limit })
        );
    }
}

#[test]
fn navigation_objects_count_towards_the_output_limit() -> TestResult {
    let mut doc = document(vec![
        dest("start", 0.0, 0.0),
        link(LinkTarget::Dest("start".into())),
    ]);
    for page in &mut doc.pages {
        page.label = Some("Intro".into());
    }
    doc.outline.push(item("Intro", "start", Vec::new()));
    let plain = write(&document(Vec::new()), &WriteOptions::default())?;
    let limit = plain.bytes.len() as u64;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_bytes(limit)),
        Err(PdfError::MaxBytesExceeded { limit })
    );
    let output = write(&doc, &WriteOptions::default())?;
    let limit = output.bytes.len() as u64 - 1;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_bytes(limit)),
        Err(PdfError::MaxBytesExceeded { limit })
    );
    assert!(write(&doc, &WriteOptions::default().max_bytes(limit + 1)).is_ok());
    Ok(())
}
