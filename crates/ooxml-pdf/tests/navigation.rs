use std::io::{self, Read};

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Affine, Artifact, ArtifactKind, Document, LinkTarget, Metadata, Op, OutlineItem, Page,
    PdfError, Point, Rect, Warning, WarningKind, WriteOptions, write,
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
    assert_eq!(pdf.matches("/F 4\n").count(), 3);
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
fn merges_touching_link_rectangles_and_keeps_gaps_and_lines_separate() -> TestResult {
    let first = rect();
    let touching = Rect { x: 6.0, ..first };
    let overlapping = Rect { x: 5.75, ..first };
    let taller = Rect {
        height: 5.015625,
        ..touching
    };
    let gap = Rect { x: -4.0, ..first };
    let next_line = Rect { y: 8.0, ..first };
    for (second, expected) in [
        (touching, &["[2 72 10 77]"][..]),
        (overlapping, &["[2 72 9.75 77]"]),
        (taller, &["[2 72 6 77]", "[6 71.984375 10 77]"]),
        (gap, &["[2 72 6 77]", "[-4 72 0 77]"]),
        (next_line, &["[2 72 6 77]", "[2 67 6 72]"]),
    ] {
        for split in [false, true] {
            let target = LinkTarget::Uri("https://example.test/".into());
            let ops = if split {
                vec![
                    link(target.clone()),
                    Op::Link {
                        rects: vec![second],
                        target,
                    },
                ]
            } else {
                vec![Op::Link {
                    rects: vec![first, second],
                    target,
                }]
            };
            let output = write(&document(ops), &WriteOptions::default())?;
            let pdf = String::from_utf8_lossy(&output.bytes);
            let rects: Vec<_> = pdf
                .lines()
                .filter_map(|line| line.trim().strip_prefix("/Rect "))
                .collect();
            assert_eq!(rects, expected);
        }
    }
    Ok(())
}

#[test]
fn merges_consecutive_link_rectangles_before_transforming() -> TestResult {
    let later = Rect { x: 10.0, ..rect() };
    let bridge = Rect { x: 6.0, ..rect() };
    let doc = document(vec![
        Op::Transform(Affine([0.0, 2.0, -1.0, 0.0, 30.0, 10.0])),
        Op::Link {
            rects: vec![rect(), bridge, later],
            target: LinkTarget::Uri("https://example.test/".into()),
        },
    ]);
    let output = write(&doc, &WriteOptions::default())?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 1);
    assert!(pdf.contains("/Rect [22 42 27 66]"));
    Ok(())
}

#[test]
fn merges_only_touching_link_rectangles_under_a_scale() -> TestResult {
    for (gap, expected) in [(0.0, 1), (0.25, 2)] {
        let doc = document(vec![
            Op::Transform(Affine([100.0, 0.0, 0.0, 100.0, 0.0, 0.0])),
            Op::Link {
                rects: vec![
                    Rect {
                        x: 0.0,
                        y: 0.0,
                        width: 0.25,
                        height: 0.25,
                    },
                    Rect {
                        x: 0.25 + gap,
                        y: 0.0,
                        width: 0.25,
                        height: 0.25,
                    },
                ],
                target: LinkTarget::Uri("https://example.test/".into()),
            },
        ]);
        let output = write(&doc, &WriteOptions::default())?;
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), expected, "{gap}");
    }
    Ok(())
}

#[test]
fn collapsed_link_rectangles_do_not_bridge_gaps() -> TestResult {
    let doc = document(vec![Op::Link {
        rects: vec![
            rect(),
            Rect {
                x: 6.0,
                width: 1e-20,
                ..rect()
            },
            Rect { x: 6.5, ..rect() },
            Rect {
                height: 0.0,
                x: 10.5,
                ..rect()
            },
        ],
        target: LinkTarget::Uri("https://example.test/".into()),
    }]);
    let output = write(&doc, &WriteOptions::default())?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 2);
    Ok(())
}

#[test]
fn merges_link_rectangles_only_under_an_axis_aligned_transform() -> TestResult {
    for (affine, expected) in [
        ([1.0, 0.0, 0.0, 1.0, 0.0, 0.0], 1),
        ([0.0, 2.0, -1.0, 0.0, 30.0, 10.0], 1),
        ([1.0, 1.0, -1.0, 1.0, 50.0, 30.0], 2),
        ([1.0, 1.0, 0.0, 1.0, 0.0, 0.0], 2),
        ([1.0, 0.0, 1.0, 1.0, 0.0, 0.0], 2),
        ([1.0, 1.0, -1.0, 0.0, 30.0, 10.0], 2),
        ([0.0, 1.0, -1.0, 1.0, 30.0, 10.0], 2),
    ] {
        let doc = document(vec![
            Op::Transform(Affine(affine)),
            Op::Link {
                rects: vec![rect(), Rect { x: 6.0, ..rect() }],
                target: LinkTarget::Uri("https://example.test/".into()),
            },
        ]);
        let output = write(&doc, &WriteOptions::default())?;
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert_eq!(
            pdf.matches("/Subtype /Link").count(),
            expected,
            "{affine:?}"
        );
    }
    Ok(())
}

#[test]
fn keeps_link_rectangles_apart_across_a_left_gap_or_a_different_top() -> TestResult {
    for second in [
        Rect { x: -2.5, ..rect() },
        Rect {
            x: 6.0,
            y: 3.015625,
            height: 4.984375,
            ..rect()
        },
    ] {
        let doc = document(vec![Op::Link {
            rects: vec![rect(), second],
            target: LinkTarget::Uri("https://example.test/".into()),
        }]);
        let output = write(&doc, &WriteOptions::default())?;
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), 2, "{second:?}");
    }
    Ok(())
}

#[test]
fn keeps_non_consecutive_link_rectangles_apart() -> TestResult {
    let later = Rect { x: 10.0, ..rect() };
    let bridge = Rect { x: 6.0, ..rect() };
    let doc = document(vec![Op::Link {
        rects: vec![rect(), later, bridge],
        target: LinkTarget::Uri("https://example.test/".into()),
    }]);
    let output = write(&doc, &WriteOptions::default())?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 2);
    Ok(())
}

#[test]
fn merges_link_rectangles_with_negative_dimensions() -> TestResult {
    for (x, width) in [(6.0, 4.0), (10.0, -4.0)] {
        let doc = document(vec![Op::Link {
            rects: vec![
                rect(),
                Rect {
                    x,
                    y: 8.0,
                    width,
                    height: -5.0,
                },
            ],
            target: LinkTarget::Uri("https://example.test/".into()),
        }]);
        let output = write(&doc, &WriteOptions::default())?;
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), 1);
        assert!(pdf.contains("/Rect [2 72 10 77]"));
    }
    Ok(())
}

#[test]
fn writes_large_link_rectangle_sets() -> TestResult {
    for (same_line, expected_annotations) in [(false, 50_000), (true, 1)] {
        let rects = (0..50_000)
            .rev()
            .map(|index| {
                let offset = index as f32 * 4.0;
                if same_line {
                    Rect {
                        x: offset,
                        ..rect()
                    }
                } else {
                    Rect {
                        y: offset * 2.0,
                        ..rect()
                    }
                }
            })
            .collect();
        let doc = document(vec![Op::Link {
            rects,
            target: LinkTarget::Uri("https://example.test/".into()),
        }]);
        let output = write(&doc, &WriteOptions::default())?;
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), expected_annotations);
    }
    Ok(())
}

#[test]
fn keeps_links_separate_across_other_ops_targets_and_pages() -> TestResult {
    let target = LinkTarget::Uri("https://example.test/".into());
    let other = LinkTarget::Uri("https://other.test/".into());
    let mut doc = document(vec![
        link(target.clone()),
        dest("start", 0.0, 0.0),
        link(target.clone()),
        link(other),
        link(target.clone()),
    ]);
    doc.pages.push(page(vec![link(target)]));
    let output = write(&doc, &WriteOptions::default())?;
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 5);
    Ok(())
}

#[test]
fn writes_uri_strings_without_changing_their_bytes() -> TestResult {
    let ascii = r"https://example.com/a(b)\c)";
    let unicode = r"https://example.com/a(b)\c?q=é";
    let doc = document(vec![
        link(LinkTarget::Uri(ascii.into())),
        link(LinkTarget::Uri(unicode.into())),
        link(LinkTarget::Uri("HtTp://example.test:8080/".into())),
        link(LinkTarget::Uri("MaIlTo:person@example.test".into())),
    ]);
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    assert!(has(
        &output.bytes,
        r"/URI (https://example.com/a\(b\)\\c\))"
    ));
    assert!(has(&output.bytes, "/URI (HtTp://example.test:8080/)"));
    assert!(has(&output.bytes, "/URI (MaIlTo:person@example.test)"));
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
fn drops_links_with_disallowed_uri_schemes() -> TestResult {
    for uri in [
        "javascript:alert(1)",
        "file:///tmp/example",
        "ftp://example.test",
        "tel:+123456789",
        "//example.test",
        "../chapter",
        " https://example.test",
    ] {
        let output = write(
            &document(vec![link(LinkTarget::Uri(uri.into()))]),
            &WriteOptions::default(),
        )?;
        assert_eq!(
            output.warnings,
            [Warning {
                page: Some(0),
                kind: WarningKind::LinkSchemeRejected,
            }],
            "{uri}"
        );
        assert!(!has(&output.bytes, "/Annots"), "{uri}");
        assert!(!has(&output.bytes, "/Subtype /Link"), "{uri}");
    }
    Ok(())
}

#[test]
fn rejects_control_characters_in_uris() {
    for byte in (0..=0x1f_u8).chain(0x7f..=0x9f) {
        let uri = format!("https://example.com/a{}b", char::from(byte));
        assert!(
            matches!(
                write(
                    &document(vec![link(LinkTarget::Uri(uri))]),
                    &WriteOptions::default()
                ),
                Err(PdfError::InvalidDocument(_))
            ),
            "accepted control character U+{byte:04X}"
        );
    }
}

#[test]
fn drops_links_when_a_transform_has_no_inverse() -> TestResult {
    let small_shear = f64::EPSILON as f32;
    let doc = document(vec![
        Op::Transform(Affine([2.0, 2.0, small_shear, 0.0, 0.0, 0.0])),
        Op::Transform(Affine([1.0, 1.0, 3.0, 3.0, 0.0, 0.0])),
        Op::Link {
            rects: vec![Rect {
                x: f32::MAX,
                ..rect()
            }],
            target: LinkTarget::Uri("https://example.test/".into()),
        },
    ]);
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    assert!(!has(&output.bytes, "/Annots"));
    Ok(())
}

#[test]
fn rejects_overflowing_link_coordinates() {
    let doc = document(vec![
        Op::Transform(Affine([2.0, 0.0, 0.0, 1.0, 0.0, 0.0])),
        Op::Link {
            rects: vec![Rect {
                x: f32::MAX,
                ..rect()
            }],
            target: LinkTarget::Uri("https://example.test/".into()),
        },
    ]);
    assert!(matches!(
        write(&doc, &WriteOptions::default()),
        Err(PdfError::InvalidDocument(_))
    ));
}

#[test]
fn drops_links_with_zero_mapped_area() -> TestResult {
    let doc = document(vec![
        Op::Transform(Affine([1.0, 1.0, 1.0, 2.0, 0.0, 0.0])),
        Op::Link {
            rects: vec![Rect {
                x: 67_108_864.0,
                y: 2.0,
                width: 16.0,
                height: f32::EPSILON,
            }],
            target: LinkTarget::Uri("https://example.test/".into()),
        },
    ]);
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    assert!(!has(&output.bytes, "/Annots"));
    assert!(!has(&output.bytes, "/Subtype /Link"));
    Ok(())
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
fn omits_language_when_empty_or_absent() -> TestResult {
    for lang in [None, Some(String::new())] {
        let doc = Document {
            lang,
            ..document(Vec::new())
        };
        let output = write(&doc, &WriteOptions::default())?;
        assert!(!has(&output.bytes, "/Lang "));
    }
    Ok(())
}

#[test]
fn displays_the_document_title_only_when_nonempty() -> TestResult {
    for (metadata, displays_title) in [
        (None, false),
        (Some(Metadata::default()), false),
        (
            Some(Metadata {
                title: Some(String::new()),
                ..Metadata::default()
            }),
            false,
        ),
        (
            Some(Metadata {
                title: Some("Example".into()),
                ..Metadata::default()
            }),
            true,
        ),
    ] {
        let doc = Document {
            metadata,
            ..document(Vec::new())
        };
        let output = write(&doc, &WriteOptions::default())?;
        let pdf = String::from_utf8_lossy(&output.bytes);
        let (_, catalog) = object_with(&pdf, "/Type /Catalog")?;
        if displays_title {
            let catalog = catalog.split_whitespace().collect::<Vec<_>>().join(" ");
            assert!(catalog.contains("/ViewerPreferences << /DisplayDocTitle true >>"));
        } else {
            assert!(!catalog.contains("/ViewerPreferences"));
        }
    }
    Ok(())
}

#[test]
fn writes_language_and_validates_nonempty_tags() -> TestResult {
    for lang in [
        "en",
        "en-Latn-US-123",
        "de-CH-1996",
        "i-klingon",
        "X-private",
        "zh-Latn-CN-variant1-a-extend1-x-priv",
    ] {
        let doc = Document {
            lang: Some(lang.into()),
            ..document(Vec::new())
        };
        let output = write(&doc, &WriteOptions::default())?;
        assert!(has(&output.bytes, &format!("/Lang ({lang})")), "{lang}");
    }
    for lang in [
        "-",
        "en--US",
        "-en",
        "en-",
        "123",
        "---",
        "e-US",
        "en_US",
        "français",
        "has spaces",
        "abcdefghi",
        "en-abcdefghi",
    ] {
        let doc = Document {
            lang: Some(lang.into()),
            ..document(Vec::new())
        };
        assert!(
            matches!(
                write(&doc, &WriteOptions::default()),
                Err(PdfError::InvalidDocument(_))
            ),
            "{lang}"
        );
    }
    Ok(())
}

#[test]
fn writes_artifacts_without_catalog_mark_info() -> TestResult {
    let mut doc = document(vec![Op::PushState, Op::PopState]);
    doc.pages[0].artifacts.push(Artifact {
        ops: 0..2,
        kind: ArtifactKind::Header,
    });
    let output = write(&doc, &WriteOptions::default())?;
    assert!(!has(&output.bytes, "/MarkInfo"));
    assert!(content(&output.bytes)?.contains("/Artifact"));
    Ok(())
}

#[test]
fn ignores_empty_artifact_ranges_regardless_of_order() -> TestResult {
    let mut doc = document(vec![Op::PushState, Op::PopState]);
    doc.pages[0].artifacts.push(Artifact {
        ops: 0..2,
        kind: ArtifactKind::Header,
    });
    let expected = write(&doc, &WriteOptions::default())?;
    assert_eq!(
        content(&expected.bytes)?,
        concat!(
            "1 0 0 -1 0 80 cm\n",
            "/Artifact << /Type /Pagination /Subtype /Header >> BDC\nq\nQ\nEMC\n",
        )
    );
    for index in [1, 0, 2] {
        doc.pages[0].artifacts.push(Artifact {
            ops: index..index,
            kind: ArtifactKind::Footer,
        });
        for _ in 0..2 {
            assert_eq!(write(&doc, &WriteOptions::default())?, expected);
            doc.pages[0].artifacts.reverse();
        }
        doc.pages[0].artifacts.truncate(1);
    }
    Ok(())
}

#[test]
fn requires_balanced_graphics_state_within_each_artifact() {
    let mut doc = document(vec![Op::PushState, Op::PopState]);
    for (ops, valid) in [(0..1, false), (1..2, false), (0..2, true)] {
        doc.pages[0].artifacts = vec![Artifact {
            ops,
            kind: ArtifactKind::Header,
        }];
        let result = write(&doc, &WriteOptions::default());
        if valid {
            assert!(result.is_ok());
        } else {
            assert!(matches!(result, Err(PdfError::InvalidDocument(_))));
        }
    }
}

#[test]
fn writes_artifact_properties_only_for_kinds_with_a_subtype() -> TestResult {
    let mut doc = document(vec![
        Op::PushState,
        Op::PopState,
        Op::PushState,
        Op::PopState,
        Op::PushState,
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
                ops: 0..2,
                kind: ArtifactKind::Header,
            },
            Artifact {
                ops: 2..4,
                kind: ArtifactKind::Footer,
            },
            Artifact {
                ops: 6..8,
                kind: ArtifactKind::Other,
            },
        ];
    }
    let output = write(&doc, &WriteOptions::default())?;
    assert!(output.warnings.is_empty());
    assert_eq!(
        content(&output.bytes)?,
        concat!(
            "1 0 0 -1 0 80 cm\n",
            "/Artifact << /Type /Pagination /Subtype /Header >> BDC\nq\nQ\nEMC\n",
            "/Artifact << /Type /Pagination /Subtype /Footer >> BDC\nq\nQ\nEMC\n",
            "/Artifact BMC\nq\nQ\nEMC\n",
            "/Artifact BMC\nq\nQ\nEMC\n",
        )
    );
    Ok(())
}

#[test]
fn rejects_overlapping_and_out_of_range_artifacts() {
    for ranges in [&[(0, 4), (2, 4)][..], &[(0, 5)], &[(5, 5)], &[(999, 999)]] {
        let mut doc = document(vec![
            Op::PushState,
            Op::PopState,
            Op::PushState,
            Op::PopState,
        ]);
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
    let links = (0..20_000)
        .map(|index| {
            link(LinkTarget::Uri(format!(
                "http://example.test/{}",
                index % 2
            )))
        })
        .collect();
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
