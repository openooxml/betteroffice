use std::collections::BTreeMap;
use std::fs;
use std::io::Read;
use std::ops::Range;
use std::path::Path;

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Affine, Cluster, Color, Document, Element, ElementId, Font, FontId, Glyph, GlyphRun, Kid,
    Language, LineCap, LineJoin, LinkTarget, Op, Page, Paint, PdfError, Point, Rect, Role, Stroke,
    Structure, TextMode, WriteOptions, write,
};

include!("support/fixture_font_metrics.rs");

const LATIN: &str = "crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf";
const KOREAN: &str = "crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf";

fn font(path: &str) -> Font {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join(path);
    Font {
        data: fs::read(path).unwrap().into(),
        index: 0,
        coords: Vec::new(),
    }
}

fn glyph_id(font: &Font, ch: char) -> u16 {
    let cmap = font_table(&font.data, b"cmap");
    let code = u32::from(ch);
    for index in 0..usize::from(u16_at(cmap, 2)) {
        let subtable = &cmap[u32_at(cmap, 8 + index * 8) as usize..];
        let id = match u16_at(subtable, 0) {
            4 => {
                let Ok(code) = u16::try_from(code) else {
                    continue;
                };
                let count = usize::from(u16_at(subtable, 6)) / 2;
                let end = 14;
                let start = end + 2 * count + 2;
                let delta = start + 2 * count;
                let offset = delta + 2 * count;
                let Some(segment) = (0..count).map(|i| i * 2).find(|&i| {
                    (u16_at(subtable, start + i)..=u16_at(subtable, end + i)).contains(&code)
                }) else {
                    continue;
                };
                let range_offset = usize::from(u16_at(subtable, offset + segment));
                let raw_id = if range_offset == 0 {
                    code
                } else {
                    let relative = usize::from(code - u16_at(subtable, start + segment));
                    u16_at(subtable, offset + segment + range_offset + 2 * relative)
                };
                if raw_id == 0 && range_offset != 0 {
                    continue;
                }
                raw_id.wrapping_add(u16_at(subtable, delta + segment))
            }
            12 => {
                let Some(group) = subtable[16..]
                    .as_chunks::<12>()
                    .0
                    .iter()
                    .take(u32_at(subtable, 12) as usize)
                    .find(|&group| (u32_at(group, 0)..=u32_at(group, 4)).contains(&code))
                else {
                    continue;
                };
                u16::try_from(u32_at(group, 8) + code - u32_at(group, 0)).unwrap()
            }
            _ => continue,
        };
        if id != 0 {
            return id;
        }
    }
    panic!("missing glyph for {ch:?}");
}

fn glyph(font: &Font, ch: char, x: f32, y: f32) -> Glyph {
    Glyph {
        id: glyph_id(font, ch),
        x,
        y,
        advance: 10.0,
    }
}

fn run(text: &str, glyphs: Vec<Glyph>, clusters: Vec<Cluster>) -> GlyphRun {
    GlyphRun {
        font: FontId(0),
        size: 20.0,
        origin: Point { x: 4.0, y: 30.0 },
        glyphs,
        clusters,
        text: text.into(),
        level: 0,
        paint: Paint::Solid(Color {
            r: 0,
            g: 0,
            b: 255,
            a: 128,
        }),
        mode: TextMode::Fill,
        reading_index: u32::MAX,
    }
}

fn document(font: Font, ops: Vec<Op>) -> Document {
    Document {
        pages: vec![Page {
            width: 120.0,
            height: 80.0,
            label: None,
            ops,
            artifacts: Vec::new(),
        }],
        fonts: vec![font],
        ..Document::default()
    }
}

fn content_streams(bytes: &[u8], count: usize) -> Vec<String> {
    let mut remaining = bytes;
    (0..count)
        .map(|_| {
            let start = remaining
                .windows(8)
                .position(|w| w == b"\nstream\n")
                .unwrap();
            let dictionary = String::from_utf8_lossy(&remaining[..start]);
            let (_, length) = dictionary.rsplit_once("/Length ").unwrap();
            let length: usize = length.split_whitespace().next().unwrap().parse().unwrap();
            let stream = &remaining[start + 8..][..length];
            remaining = &remaining[start + 8 + length..];
            assert!(remaining.starts_with(b"\nendstream"));
            let mut content = String::new();
            ZlibDecoder::new(stream)
                .read_to_string(&mut content)
                .unwrap();
            content
        })
        .collect()
}

fn simple_run(
    font: &Font,
    text: &str,
    positions: impl IntoIterator<Item = (f32, f32)>,
) -> GlyphRun {
    let glyphs = text
        .chars()
        .zip(positions)
        .map(|(ch, (x, y))| glyph(font, ch, x, y))
        .collect();
    let clusters = text
        .char_indices()
        .enumerate()
        .map(|(index, (start, ch))| Cluster {
            glyphs: index as u32..index as u32 + 1,
            text: start as u32..(start + ch.len_utf8()) as u32,
        })
        .collect();
    run(text, glyphs, clusters)
}

fn written_widths(bytes: &[u8]) -> BTreeMap<u16, i32> {
    let pdf = String::from_utf8_lossy(bytes);
    let (_, widths) = pdf.split_once("/W [").unwrap();
    let mut remaining = widths.trim_start();
    let mut result = BTreeMap::new();
    while !remaining.starts_with(']') {
        let (first, group) = remaining.split_once('[').unwrap();
        let (widths, rest) = group.split_once(']').unwrap();
        let first = first.trim().parse::<u16>().unwrap();
        for (index, width) in widths.split_whitespace().enumerate() {
            result.insert(first + index as u16, width.parse().unwrap());
        }
        remaining = rest.trim_start();
    }
    result
}

fn tj_arrays(stream: &str) -> impl Iterator<Item = &str> {
    stream
        .lines()
        .filter_map(|line| line.strip_prefix('[')?.strip_suffix("] TJ"))
}

fn array_glyphs(array: &str) -> impl Iterator<Item = (f64, u16)> + '_ {
    array.split_inclusive('>').map(|item| {
        let (adjustment, glyph) = item.split_once('<').unwrap();
        let adjustment = adjustment.trim();
        let adjustment = if adjustment.is_empty() {
            0.0
        } else {
            let adjustment = adjustment.parse::<f64>().unwrap();
            assert_ne!(adjustment, 0.0);
            adjustment
        };
        let cid = u16::from_str_radix(glyph.trim_end_matches('>'), 16).unwrap();
        (adjustment, cid)
    })
}

fn shown_glyphs(stream: &str) -> impl Iterator<Item = (f64, u16)> + '_ {
    tj_arrays(stream).flat_map(array_glyphs)
}

fn assert_glyph_positions(stream: &str, bytes: &[u8], run: &GlyphRun) {
    let size = stream
        .lines()
        .find_map(|line| line.strip_prefix("/F0 ")?.strip_suffix(" Tf"))
        .unwrap()
        .parse::<f64>()
        .unwrap();
    let widths = written_widths(bytes);
    let bound = 0.01 / 2.0 * size / 1000.0 + 1e-10;
    let mut glyphs = run.glyphs.iter().enumerate();
    let mut pen = None;
    for line in stream.lines() {
        if let Some(matrix) = line.strip_suffix(" Tm") {
            let mut coordinates = matrix.split_whitespace().skip(4);
            pen = Some([
                coordinates.next().unwrap().parse::<f64>().unwrap(),
                coordinates.next().unwrap().parse::<f64>().unwrap(),
            ]);
        }
        for (adjustment, cid) in shown_glyphs(line) {
            let (index, glyph) = glyphs.next().unwrap();
            let [pen_x, pen_y] = pen.as_mut().unwrap();
            *pen_x -= adjustment * size / 1000.0;
            let x = f64::from(run.origin.x) + f64::from(glyph.x);
            let y = f64::from(run.origin.y) + f64::from(glyph.y);
            assert!(
                (*pen_x - x).abs() <= bound,
                "glyph {index}: {pen_x} vs {x} (bound {bound})"
            );
            assert_eq!(*pen_y, y, "glyph {index} baseline");
            assert_eq!(cid, glyph.id);
            *pen_x += f64::from(widths[&cid]) * size / 1000.0;
        }
    }
    assert!(glyphs.next().is_none());
}

#[test]
fn uses_one_text_matrix_and_no_adjustments_at_exact_advances() {
    let font = font(LATIN);
    let mut run = simple_run(&font, "Cell", [(0.0, 0.0); 4]);
    let scale = 1.0 / 64.0;
    run.size = 1000.0 * scale;
    let glyph_ids = run.glyphs.iter().map(|glyph| glyph.id);
    let metrics = horizontal_positions(&font.data, glyph_ids, 1000.0);
    let mut x = 0.0;
    for (glyph, &(_, _, width)) in run.glyphs.iter_mut().zip(&metrics) {
        glyph.x = x;
        glyph.advance = width.round() * scale;
        x += glyph.advance;
    }
    let output = write(
        &document(font, vec![Op::GlyphRun(run)]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert_eq!(stream.matches(" Tm\n").count(), 1);
    assert_eq!(stream.matches(" TJ\n").count(), 1);
    let shown: Vec<_> = shown_glyphs(stream).collect();
    let expected: Vec<_> = metrics.iter().map(|&(id, _, _)| (0.0, id)).collect();
    assert_eq!(shown, expected);
}

/// The objects of a tagged file that are packed, as text without blanks around names.
fn packed_objects(bytes: &[u8]) -> String {
    let find = |text: &str, from: usize| {
        let mut parts = bytes[from..].windows(text.len());
        parts
            .position(|part| part == text.as_bytes())
            .map(|at| from + at)
    };
    let mut objects = String::new();
    let mut from = 0;
    while let Some(at) = find("/ObjStm", from) {
        let start = find("stream\n", at).unwrap() + 7;
        ZlibDecoder::new(&bytes[start..])
            .read_to_string(&mut objects)
            .unwrap();
        from = start;
    }
    objects
        .replace(" /", "/")
        .replace(" (", "(")
        .replace(" [", "[")
}

#[test]
fn marks_stand_side_by_side_and_move_no_glyph() {
    let font = font(LATIN);
    let positions = [0.0, 14.1, 28.5, 43.0, 57.4].map(|x| (x, 0.0));
    let run = simple_run(&font, "HHHHH", positions);
    let mut backwards = run.clone();
    backwards.level = 1;
    backwards.clusters = vec![Cluster {
        glyphs: 0..5,
        text: 0..5,
    }];
    let mut ops = Vec::new();
    for run in [run.clone(), run.clone(), backwards, run] {
        ops.extend([Op::PushState, Op::GlyphRun(run), Op::PopState]);
    }
    let file = |languages: Vec<(usize, Range<u32>, &str)>, is_tagged: bool| {
        let mut doc = document(font.clone(), ops.clone());
        let mut paragraph = Element::new(Role::Paragraph);
        paragraph.kids = vec![Kid::Content {
            page: 0,
            ops: 0..12,
        }];
        let languages = languages.into_iter().map(|(op, text, lang)| Language {
            page: 0,
            op,
            text,
            lang: lang.into(),
        });
        doc.structure = is_tagged.then(|| Structure {
            elements: vec![paragraph],
            kids: vec![ElementId(0)],
            languages: languages.collect(),
        });
        write(&doc, &WriteOptions::default()).map(|output| output.bytes)
    };
    let plain = content_streams(&file(Vec::new(), false).unwrap(), 1).remove(0);
    let parts = vec![(4, 3..4, "fr"), (4, 1..3, "de-CH"), (4, 4..5, "no tag")];
    let bytes = file(parts, true).unwrap();
    let marked = content_streams(&bytes, 1).remove(0);
    assert!(shown_glyphs(&marked).eq(shown_glyphs(&plain)));
    assert_eq!(marked.matches(" Tm\n").count(), 4);

    let mut numbers = Vec::new();
    let mut is_open = false;
    let mut open_at_text = false;
    for line in marked.lines() {
        match line {
            "BT" => open_at_text = is_open,
            "ET" => assert_eq!(is_open, open_at_text, "{marked}"),
            "EMC" => assert!(std::mem::replace(&mut is_open, false), "{marked}"),
            _ if line.ends_with(" BDC") => {
                assert!(!std::mem::replace(&mut is_open, true), "{marked}");
                let (_, number) = line.split_once("/MCID ").unwrap();
                numbers.push(number.split([' ', '>']).next().unwrap().to_owned());
            }
            _ if line.ends_with(" TJ") => assert!(is_open, "{marked}"),
            _ => {}
        }
    }
    assert_eq!(numbers, ["0", "1", "2", "3", "4", "5", "6"]);
    for stream in [&marked, &plain] {
        assert_eq!(stream.matches("/ActualText").count(), 1);
    }

    let objects = packed_objects(&bytes);
    let holds = |text: &str| objects.contains(text);
    assert!(
        holds("/Lang(de-CH)") && holds("/Lang(fr)") && !holds("no tag"),
        "{objects}"
    );
    assert_eq!(objects.matches("/S/Span").count(), 2);
    let refused = file(vec![(0, 0..1, "de")], true);
    assert!(matches!(refused, Err(PdfError::InvalidDocument(_))));
}

#[test]
fn right_to_left_letters_that_name_themselves_stay_in_the_open_mark() {
    let font = font(LATIN);
    let mut run = simple_run(&font, "HA", [(0.0, 0.0), (14.1, 0.0)]);
    run.level = 1;
    let ops = vec![Op::GlyphRun(run.clone()), Op::GlyphRun(run)];
    let mut doc = document(font, ops);
    let mut paragraph = Element::new(Role::Paragraph);
    paragraph.kids = vec![Kid::Content { page: 0, ops: 0..2 }];
    doc.structure = Some(Structure {
        elements: vec![paragraph],
        kids: vec![ElementId(0)],
        languages: Vec::new(),
    });
    let bytes = write(&doc, &WriteOptions::default()).unwrap().bytes;
    let content = content_streams(&bytes, 1).remove(0);
    assert_eq!(content.matches(" BDC\n").count(), 1, "{content}");
    assert!(!content.contains("/ActualText"), "{content}");
}

#[test]
fn a_mark_around_a_group_carries_its_text() {
    let font = font(LATIN);
    let mut run = simple_run(&font, "HH", [(0.0, 0.0), (14.1, 0.0)]);
    run.level = 1;
    run.clusters = vec![Cluster {
        glyphs: 0..2,
        text: 0..2,
    }];
    let unseen = Op::Group {
        opacity: 0.5,
        ops: vec![Op::GlyphRun(run.clone())],
    };
    let group = Op::Group {
        opacity: 0.5,
        ops: vec![
            Op::PushState,
            Op::Transform(Affine([0.0; 6])),
            unseen,
            Op::PopState,
            Op::GlyphRun(run),
        ],
    };
    let mut doc = document(font, vec![group]);
    let mut paragraph = Element::new(Role::Paragraph);
    paragraph.kids = vec![Kid::Content { page: 0, ops: 0..1 }];
    for is_tagged in [false, true] {
        doc.structure = is_tagged.then(|| Structure {
            elements: vec![paragraph.clone()],
            kids: vec![ElementId(0)],
            languages: Vec::new(),
        });
        let bytes = write(&doc, &WriteOptions::default()).unwrap().bytes;
        let [page, form] = [0, 1].map(|at| content_streams(&bytes, 2).remove(at));
        let (outer, inner) = if page.contains(" Do\n") {
            (page, form)
        } else {
            (form, page)
        };
        let mark = "/Span << /MCID 0 /ActualText <FEFF00480048> >> BDC\n";
        assert_eq!(outer.contains(mark), is_tagged, "{outer}");
        assert_eq!(inner.contains(" BDC\n"), !is_tagged, "{inner}");
        assert_eq!(inner.matches(" TJ").count(), 1, "{inner}");
    }
}

#[test]
fn a_gap_before_foreign_words_does_not_change_their_language() {
    let font = font(LATIN);
    let run = simple_run(&font, "HHH", [(0.0, 0.0), (40.0, 0.0), (54.1, 0.0)]);
    let mut doc = document(font, vec![Op::GlyphRun(run)]);
    let mut paragraph = Element::new(Role::Paragraph);
    paragraph.kids = vec![Kid::Content { page: 0, ops: 0..1 }];
    doc.structure = Some(Structure {
        elements: vec![paragraph],
        kids: vec![ElementId(0)],
        languages: vec![Language {
            page: 0,
            op: 0,
            text: 1..3,
            lang: "fr".into(),
        }],
    });
    let bytes = write(&doc, &WriteOptions::default()).unwrap().bytes;
    let content = content_streams(&bytes, 1).remove(0);
    let letters = content.split(" BDC\n").skip(1).map(|mark| {
        let (mark, _) = mark.split_once("EMC\n").unwrap();
        mark.matches('<').count()
    });
    assert_eq!(letters.collect::<Vec<_>>(), [1, 2], "{content}");
    assert_eq!(packed_objects(&bytes).matches("/Lang(fr)").count(), 1);
}

#[test]
fn a_link_says_raised_and_lowered_letters_in_their_line() {
    let font = font(LATIN);
    let word = |text: &str, x: f32, y: f32, size: f32| {
        let places = (0..text.len()).map(|at| (size * 0.72 * at as f32, 0.0));
        let mut run = simple_run(&font, text, places);
        run.origin = Point { x, y };
        run.size = size;
        run
    };
    let said = |runs: Vec<GlyphRun>| {
        let count = runs.len();
        let mut ops: Vec<_> = runs.into_iter().map(Op::GlyphRun).collect();
        ops.push(Op::Link {
            rects: vec![Rect {
                x: 4.0,
                y: 4.0,
                width: 60.0,
                height: 60.0,
            }],
            target: LinkTarget::Uri("https://example.com/".into()),
        });
        let mut doc = document(font.clone(), ops);
        let mut paragraph = Element::new(Role::Paragraph);
        paragraph.kids = vec![Kid::Element(ElementId(1))];
        let mut link = Element::new(Role::Link);
        link.kids = vec![
            Kid::Content {
                page: 0,
                ops: 0..count,
            },
            Kid::Link { page: 0, op: count },
        ];
        doc.structure = Some(Structure {
            elements: vec![paragraph, link],
            kids: vec![ElementId(0)],
            languages: Vec::new(),
        });
        let objects = packed_objects(&write(&doc, &WriteOptions::default()).unwrap().bytes);
        let (_, text) = objects.split_once("/Contents(").unwrap();
        text.split(')').next().unwrap().to_owned()
    };
    let sulfate = vec![
        word("SO", 4.0, 20.0, 20.0),
        word("4", 33.0, 24.0, 15.0),
        word("2", 45.0, 12.0, 15.0),
        word("H", 58.0, 20.0, 20.0),
        word("H", 4.0, 38.0, 20.0),
        word("O", 20.0, 62.0, 20.0),
    ];
    assert_eq!(said(sulfate), "SO42H H O");

    let mut backwards = word("HO", 40.0, 30.0, 20.0);
    backwards.level = 1;
    let mut raised = word("2", 28.0, 22.0, 15.0);
    raised.level = 2;
    assert_eq!(said(vec![backwards, raised]), "HO2");

    let centred = vec![word("HOH", 4.0, 20.0, 12.0), word("OH", 10.0, 30.0, 12.0)];
    assert_eq!(said(centred), "HOH OH");
    let raised_first = vec![
        word("H", 4.0, 20.0, 12.0),
        word("2", 14.0, 25.2, 9.0),
        word("O", 21.0, 30.0, 12.0),
    ];
    assert_eq!(said(raised_first), "H 2O");
    let smaller_line = vec![word("H", 4.0, 20.0, 12.0), word("O", 14.0, 30.0, 9.0)];
    assert_eq!(said(smaller_line), "H O");
}

#[test]
fn a_link_says_digits_right_after_words_told_as_they_are_read() {
    let font = font(LATIN);
    let word = |text: &str, x: f32, level: u8| {
        let places = (0..text.len()).map(|at| (14.1 * at as f32, 0.0));
        let mut run = simple_run(&font, text, places);
        run.origin = Point { x, y: 20.0 };
        run.level = level;
        Op::GlyphRun(run)
    };
    let ops = vec![
        word("HO", 40.0, 1),
        word("12", 4.0, 2),
        Op::Link {
            rects: vec![Rect {
                x: 4.0,
                y: 4.0,
                width: 60.0,
                height: 20.0,
            }],
            target: LinkTarget::Uri("https://example.com/".into()),
        },
    ];
    let mut doc = document(font.clone(), ops);
    let mut link = Element::new(Role::Link);
    link.kids = vec![
        Kid::Element(ElementId(1)),
        Kid::Content { page: 0, ops: 1..2 },
        Kid::Link { page: 0, op: 2 },
    ];
    let mut words = Element::new(Role::Span);
    words.words = Some("O\tH".into());
    words.kids = vec![Kid::Content { page: 0, ops: 0..1 }];
    doc.structure = Some(Structure {
        elements: vec![link, words],
        kids: vec![ElementId(0)],
        languages: Vec::new(),
    });
    let objects = packed_objects(&write(&doc, &WriteOptions::default()).unwrap().bytes);
    assert!(objects.contains("/Contents(O H12)"), "{objects}");
}

#[test]
fn a_link_says_words_that_begin_a_line_as_they_are_told() {
    let font = font(LATIN);
    let word = |text: &str, y: f32| {
        let places = (0..text.len()).map(|at| (14.1 * at as f32, 0.0));
        let mut run = simple_run(&font, text, places);
        run.origin = Point { x: 4.0, y };
        Op::GlyphRun(run)
    };
    let said = |told: &str| {
        let rects = vec![Rect {
            x: 4.0,
            y: 4.0,
            width: 60.0,
            height: 50.0,
        }];
        let target = LinkTarget::Uri("https://example.com/".into());
        let ops = vec![
            word("HO", 20.0),
            word("H", 44.0),
            Op::Link { rects, target },
        ];
        let mut doc = document(font.clone(), ops);
        let mut link = Element::new(Role::Link);
        link.kids = vec![
            Kid::Content { page: 0, ops: 0..1 },
            Kid::Element(ElementId(1)),
            Kid::Link { page: 0, op: 2 },
        ];
        let mut words = Element::new(Role::Span);
        words.words = Some(told.into());
        words.kids = vec![Kid::Content { page: 0, ops: 1..2 }];
        doc.structure = Some(Structure {
            elements: vec![link, words],
            kids: vec![ElementId(0)],
            languages: Vec::new(),
        });
        packed_objects(&write(&doc, &WriteOptions::default()).unwrap().bytes)
    };
    let (joined, apart) = (said("H"), said("\nH"));
    assert!(joined.contains("/Contents(HOH)"), "{joined}");
    assert!(apart.contains("/Contents(HO H)"), "{apart}");
}

#[test]
fn foreign_words_around_a_picture_are_told_once_each() {
    let font = font(LATIN);
    let run = simple_run(&font, "HH", [(0.0, 0.0), (14.1, 0.0)]);
    let mut doc = document(font, vec![Op::GlyphRun(run.clone()), Op::GlyphRun(run)]);
    let mut paragraph = Element::new(Role::Paragraph);
    paragraph.kids = [0, 1]
        .map(|op| Kid::Content {
            page: 0,
            ops: op..op + 1,
        })
        .to_vec();
    let languages = [0, 1].map(|op| Language {
        page: 0,
        op,
        text: 0..2,
        lang: "de".into(),
    });
    doc.structure = Some(Structure {
        elements: vec![paragraph],
        kids: vec![ElementId(0)],
        languages: languages.to_vec(),
    });
    let bytes = write(&doc, &WriteOptions::default()).unwrap().bytes;
    let objects = packed_objects(&bytes);
    assert_eq!(objects.matches("/S/Span").count(), 2, "{objects}");
    let (_, kids) = objects
        .split_once("/S/P/")
        .and_then(|(_, paragraph)| paragraph.split_once("/K["))
        .unwrap();
    let kids = kids.split(']').next().unwrap();
    assert_eq!(kids.matches(" 0 R").count(), 2, "{kids}");
}

#[test]
fn positions_five_jittered_glyphs_with_one_text_matrix() {
    let font = font(LATIN);
    let run = simple_run(
        &font,
        "HHHHH",
        [0.0, 14.1, 28.5, 43.0, 57.4].map(|x| (x, 0.0)),
    );
    let output = write(
        &document(font, vec![Op::GlyphRun(run.clone())]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert_eq!(stream.matches("BT\n").count(), 1);
    assert_eq!(stream.matches(" Tm\n").count(), 1);
    assert!(stream.contains("1 0 0 -1 4 30 Tm\n"));
    let widths = written_widths(&output.bytes);
    let size = f64::from(run.size);
    let mut pen = f64::from(run.origin.x);
    let shown: Vec<_> = shown_glyphs(stream).collect();
    assert_eq!(shown.len(), run.glyphs.len());
    for ((adjustment, cid), glyph) in shown.into_iter().zip(&run.glyphs) {
        let x = f64::from(run.origin.x) + f64::from(glyph.x);
        let expected = ((pen - x) * 1000.0 / size * 100.0).round() / 100.0;
        assert_eq!(cid, glyph.id);
        assert_eq!(adjustment, expected);
        pen -= adjustment * size / 1000.0;
        pen += f64::from(widths[&cid]) * size / 1000.0;
    }
}

#[test]
fn writes_integer_cid_widths_and_preserves_tj_positions() {
    let font = font(LATIN);
    let mut run = simple_run(&font, "eEњ", [(0.0, 0.0), (7.0, 0.0), (15.0, 0.0)]);
    run.size = 12.0;
    let glyph_ids = run.glyphs.iter().map(|glyph| glyph.id);
    let metrics = horizontal_positions(&font.data, glyph_ids, 1000.0);
    let expected: BTreeMap<_, _> = metrics
        .into_iter()
        .map(|(id, _, width)| (id, width.round() as i32))
        .collect();
    let output = write(
        &document(font, vec![Op::GlyphRun(run.clone())]),
        &WriteOptions::default(),
    )
    .unwrap();
    assert_eq!(written_widths(&output.bytes), expected);
    assert!(String::from_utf8_lossy(&output.bytes).contains("/DW 1000\n"));
    let stream = &content_streams(&output.bytes, 1)[0];
    assert_eq!(stream.matches(" Tm\n").count(), 1);
    assert_glyph_positions(stream, &output.bytes, &run);
}

#[test]
fn starts_a_new_text_matrix_at_the_second_baseline_under_a_transform() {
    let font = font(LATIN);
    let run = simple_run(
        &font,
        "ABCD",
        [(0.0, 0.0), (12.0, -0.0), (0.0, 24.0), (12.0, 24.0)],
    );
    let ops = vec![
        Op::Transform(Affine([0.0, 1.0, -1.0, 0.25, 100.0, 0.0])),
        Op::GlyphRun(run.clone()),
    ];
    let output = write(&document(font, ops), &WriteOptions::default()).unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert!(stream.contains("0 1 -1 0.25 100 0 cm\n"));
    assert_eq!(stream.matches("BT\n").count(), 1);
    assert_eq!(stream.matches(" Tm\n").count(), 2);
    assert!(stream.contains("1 0 0 -1 4 30 Tm\n"));
    assert!(stream.contains("1 0 0 -1 4 54 Tm\n"));
    assert_glyph_positions(stream, &output.bytes, &run);
}

#[test]
fn preserves_the_text_matrix_through_an_actual_text_span() {
    let font = font(LATIN);
    let mut run = simple_run(
        &font,
        "AbcD",
        [(0.0, 0.0), (14.0, 0.0), (24.0, 0.0), (34.0, 0.0)],
    );
    run.clusters.remove(2);
    run.clusters[1] = Cluster {
        glyphs: 1..3,
        text: 1..3,
    };
    let [a, b, c, d] = std::array::from_fn(|index| run.glyphs[index].id);
    let output = write(
        &document(font, vec![Op::GlyphRun(run.clone())]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert_eq!(stream.matches(" Tm\n").count(), 1);
    let (before, span) = stream
        .split_once("/Span << /ActualText <FEFF00620063> >> BDC\n")
        .unwrap();
    let (span, after) = span.split_once("EMC\n").unwrap();
    let cids = |stream| shown_glyphs(stream).map(|(_, cid)| cid).collect::<Vec<_>>();
    assert_eq!(cids(before), [a]);
    assert_eq!(cids(span), [b, c]);
    assert_eq!(cids(after), [d]);
    assert_glyph_positions(stream, &output.bytes, &run);
}

#[test]
fn keeps_large_gaps_in_both_directions_in_the_same_text_matrix() {
    let font = font(LATIN);
    let mut run = simple_run(&font, "ABC", [(0.0, 0.0), (90.0, 0.0), (4.0, 0.0)]);
    run.level = 1;
    let output = write(
        &document(font, vec![Op::GlyphRun(run)]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert_eq!(stream.matches(" Tm\n").count(), 1);
    let adjustments: Vec<_> = shown_glyphs(stream)
        .map(|(adjustment, _)| adjustment)
        .collect();
    assert_eq!(adjustments.len(), 3);
    assert!(adjustments[1] < -3000.0);
    assert!(adjustments[2] > 3000.0);
}

#[test]
fn uses_a_fresh_text_matrix_for_a_tiny_font_size() {
    assert_large_adjustment_uses_text_matrix(1e-36, 10.0);
}

#[test]
fn uses_a_fresh_text_matrix_for_a_precision_losing_gap() {
    assert_large_adjustment_uses_text_matrix(1.0, (1_u64 << 51) as f32);
}

fn assert_large_adjustment_uses_text_matrix(size: f32, second_x: f32) {
    let font = font(LATIN);
    let mut run = simple_run(&font, "HH", [(0.0, 0.0), (second_x, 0.0)]);
    run.size = size;
    run.origin.x = 0.0;
    let output = write(
        &document(font, vec![Op::GlyphRun(run.clone())]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    for number in stream
        .split(|ch: char| ch.is_ascii_whitespace() || matches!(ch, '[' | ']' | '>'))
        .filter_map(|token| token.parse::<f64>().ok())
    {
        assert!(number.is_finite() && number.abs() < 1e30, "{number}");
    }
    assert_eq!(stream.matches(" Tm\n").count(), 2);
    assert!(stream.contains(&format!("1 0 0 -1 {} 30 Tm\n", f64::from(second_x))));
    assert_glyph_positions(stream, &output.bytes, &run);
}

#[test]
fn splits_long_tj_arrays_without_accumulating_position_error() {
    const GLYPH_COUNT: usize = 10_000;
    const ADVANCE: f32 = 14.41;

    let font = font(LATIN);
    let mut run = simple_run(
        &font,
        &"H".repeat(GLYPH_COUNT),
        (0..GLYPH_COUNT).map(|index| {
            let jitter = ((index * 17 % 31) as f32 - 15.0) * 0.0137;
            (index as f32 * ADVANCE + jitter, 0.0)
        }),
    );
    run.size = 19.953;
    for glyph in &mut run.glyphs {
        glyph.advance = ADVANCE;
    }
    let output = write(
        &document(font, vec![Op::GlyphRun(run.clone())]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert_eq!(stream.matches(" Tm\n").count(), 1);
    for array in tj_arrays(stream) {
        let elements: usize = array_glyphs(array)
            .map(|(adjustment, _)| 1 + usize::from(adjustment != 0.0))
            .sum();
        assert!(elements <= 4096, "TJ array contains {elements} elements");
    }
    assert_glyph_positions(stream, &output.bytes, &run);
}

#[test]
fn writes_positioned_text_and_reuses_the_font_in_pages_and_forms() {
    let font = font(LATIN);
    let glyphs = vec![glyph(&font, 'é', 0.0, 0.0), glyph(&font, 'A', 10.0, -2.0)];
    let cids: Vec<_> = glyphs.iter().map(|glyph| glyph.id).collect();
    let run = Op::GlyphRun(run(
        "éA",
        glyphs,
        vec![
            Cluster {
                glyphs: 0..1,
                text: 0..2,
            },
            Cluster {
                glyphs: 1..2,
                text: 2..3,
            },
        ],
    ));
    let doc = document(
        font,
        vec![
            run.clone(),
            run.clone(),
            Op::Group {
                opacity: 0.5,
                ops: vec![run],
            },
        ],
    );
    let options = WriteOptions::default();
    let output = write(&doc, &options).unwrap();
    assert!(output.warnings.is_empty());
    assert_eq!(output, write(&doc, &options).unwrap());
    let streams = content_streams(&output.bytes, 2);
    for stream in streams {
        assert!(stream.contains(" gs\n0 0 1 rg\nBT\n/F0 20 Tf\n0 Tr\n"));
        assert!(stream.contains("ET\nQ\n"));
        for (cid, position) in cids.iter().zip(["4 30", "14 28"]) {
            assert!(stream.contains(&format!("1 0 0 -1 {position} Tm\n[<{cid:04X}>] TJ\n")));
        }
        assert!(!stream.contains("ActualText"));
    }
    let pdf = String::from_utf8_lossy(&output.bytes);
    let font_dicts: Vec<_> = pdf
        .lines()
        .filter_map(|line| line.trim().strip_prefix("/Font "))
        .collect();
    assert_eq!(font_dicts.len(), 2);
    let fonts: Vec<_> = font_dicts
        .iter()
        .map(|dictionary| {
            let id = dictionary.strip_suffix(" R").unwrap();
            let (_, object) = pdf.split_once(&format!("\n{id} obj\n")).unwrap();
            let (dictionary, _) = object.split_once("\nendobj").unwrap();
            let mut entries = dictionary
                .lines()
                .filter_map(|line| line.trim().strip_prefix("/F0 "));
            let first = entries.next().unwrap();
            assert!(entries.next().is_none());
            first
        })
        .collect();
    assert_eq!(fonts[0], fonts[1]);
    assert_eq!(pdf.matches("/Subtype /Type0").count(), 1);
    assert!(pdf.contains("/Encoding /Identity-H"));
    assert!(pdf.contains("/ToUnicode "));
    assert!(
        pdf.to_ascii_uppercase()
            .contains(&format!("<{:04X}> <00E9>", cids[0]))
    );
}

#[test]
fn writes_stroke_and_invisible_modes() {
    let font = font(LATIN);
    let mut run = run(
        "A",
        vec![glyph(&font, 'A', 0.0, 0.0)],
        vec![Cluster {
            glyphs: 0..1,
            text: 0..1,
        }],
    );
    let stroke = Stroke {
        width: 2.0,
        cap: LineCap::Round,
        join: LineJoin::Bevel,
        miter_limit: 4.0,
        dash: None,
    };
    let ops = [
        TextMode::Stroke(stroke.clone()),
        TextMode::FillStroke(stroke),
        TextMode::Invisible,
    ]
    .into_iter()
    .map(|mode| {
        run.mode = mode;
        Op::GlyphRun(run.clone())
    })
    .collect();
    let output = write(&document(font, ops), &WriteOptions::default()).unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    for mode in [1, 2, 3] {
        assert!(stream.contains(&format!("\n{mode} Tr\n")));
    }
    assert_eq!(stream.matches("0 0 1 RG").count(), 2);
    assert_eq!(stream.matches("2 w\n1 J\n2 j\n4 M\n").count(), 2);
    assert_eq!(stream.matches("0 0 1 rg").count(), 1);
}

#[test]
fn writes_actual_text_for_text_its_glyphs_do_not_name() {
    let font = font(LATIN);
    let mut rtl = run(
        "א😀",
        vec![glyph(&font, 'B', 0.0, 0.0), glyph(&font, 'A', 10.0, 0.0)],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 2..6,
            },
            Cluster {
                glyphs: 1..2,
                text: 0..2,
            },
        ],
    );
    rtl.level = 1;
    let mut pointed = run(
        "א\u{5bc}",
        vec![glyph(&font, 'A', 0.0, 0.0), glyph(&font, 'e', 2.0, -2.0)],
        vec![Cluster {
            glyphs: 0..2,
            text: 0..4,
        }],
    );
    pointed.level = 1;
    let mut spaced = run(
        "א ב",
        vec![glyph(&font, 'B', 0.0, 0.0), glyph(&font, 'A', 10.0, 0.0)],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 3..5,
            },
            Cluster {
                glyphs: 1..2,
                text: 0..2,
            },
        ],
    );
    spaced.level = 1;
    let mut unnamed = run(
        "אב",
        vec![
            glyph(&font, 'B', 0.0, 0.0),
            glyph(&font, '-', 10.0, 0.0),
            glyph(&font, 'A', 16.0, 0.0),
        ],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 2..4,
            },
            Cluster {
                glyphs: 1..2,
                text: 2..2,
            },
            Cluster {
                glyphs: 2..3,
                text: 0..2,
            },
        ],
    );
    unnamed.level = 1;
    let combined = run(
        "é",
        vec![glyph(&font, 'e', 0.0, 0.0), glyph(&font, 'A', 2.0, -2.0)],
        vec![Cluster {
            glyphs: 0..2,
            text: 0..2,
        }],
    );
    let glyphless = run(
        "\tA\t",
        vec![glyph(&font, 'A', 0.0, 0.0)],
        vec![
            Cluster {
                glyphs: 0..0,
                text: 0..1,
            },
            Cluster {
                glyphs: 0..1,
                text: 1..2,
            },
            Cluster {
                glyphs: 1..1,
                text: 2..3,
            },
        ],
    );
    let explicit_space = run(
        "H i",
        vec![
            glyph(&font, 'H', 0.0, 0.0),
            glyph(&font, ' ', 20.0, 0.0),
            glyph(&font, 'i', 40.0, 0.0),
        ],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 0..1,
            },
            Cluster {
                glyphs: 1..2,
                text: 1..2,
            },
            Cluster {
                glyphs: 2..3,
                text: 2..3,
            },
        ],
    );
    let gap = |text, x, second| {
        run(
            text,
            vec![glyph(&font, 'H', 0.0, 0.0), glyph(&font, 'i', x, 0.0)],
            vec![
                Cluster {
                    glyphs: 0..1,
                    text: 0..1,
                },
                Cluster {
                    glyphs: 1..2,
                    text: second,
                },
            ],
        )
    };
    let ops = vec![
        Op::GlyphRun(rtl),
        Op::GlyphRun(pointed),
        Op::GlyphRun(spaced),
        Op::GlyphRun(unnamed),
        Op::GlyphRun(combined),
        Op::GlyphRun(glyphless),
        Op::GlyphRun(explicit_space),
        Op::GlyphRun(gap("Hi", 20.0, 1..2)),
        Op::GlyphRun(gap("H i", 10.0, 2..3)),
    ];
    let output = write(&document(font, ops), &WriteOptions::default()).unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert!(!stream.contains("05D0D83DDE00"));
    assert!(stream.contains("/Span << /ActualText <FEFF05D005BC> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF05D0002005D1> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF05D005D1> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF00E9> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF000900410009> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF00480069> >> BDC"));
    assert_eq!(
        stream
            .matches("/Span << /ActualText <FEFF00480020> >> BDC")
            .count(),
        1
    );
    assert_eq!(stream.matches(" BDC").count(), 7);
    assert_eq!(
        stream.matches(" BDC").count(),
        stream.matches("EMC\n").count()
    );
}

#[test]
fn subsets_the_korean_cff_face_without_changing_cids() {
    let font = font(KOREAN);
    let run = run(
        "한글",
        vec![glyph(&font, '한', 0.0, 0.0), glyph(&font, '글', 10.0, 0.0)],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 0..3,
            },
            Cluster {
                glyphs: 1..2,
                text: 3..6,
            },
        ],
    );
    let output = write(
        &document(font, vec![Op::GlyphRun(run)]),
        &WriteOptions::default(),
    )
    .unwrap();
    assert!(output.warnings.is_empty());
    let streams = content_streams(&output.bytes, 1);
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert!(pdf.contains("/Subtype /CIDFontType0"));
    assert!(pdf.contains("/Encoding /Identity-H"));
    let unicode = pdf.to_ascii_uppercase();
    let shown: Vec<_> = shown_glyphs(&streams[0]).map(|(_, cid)| cid).collect();
    assert_eq!(shown, [58_199, 48_123]);
    for (cid, text) in [(58_199, "D55C"), (48_123, "AE00")] {
        assert!(unicode.contains(&format!("<{cid:04X}> <{text}>")));
    }
}

#[test]
fn cff_reused_cid_keeps_each_clusters_source_text() {
    for (first, second, replacement) in [("한", "😀", "D83DDE00"), ("", "a", "0061")] {
        let ops = [first, second]
            .into_iter()
            .enumerate()
            .map(|(index, text)| {
                Op::GlyphRun(run(
                    text,
                    vec![Glyph {
                        id: 96,
                        x: index as f32 * 10.0,
                        y: 0.0,
                        advance: 10.0,
                    }],
                    vec![Cluster {
                        glyphs: 0..1,
                        text: 0..text.len() as u32,
                    }],
                ))
            })
            .collect();
        let output = write(&document(font(KOREAN), ops), &WriteOptions::default()).unwrap();
        let stream = &content_streams(&output.bytes, 1)[0];
        assert_eq!(stream.matches("[<01D4>] TJ\n").count(), 2);
        assert!(stream.contains(&format!(
            "/Span << /ActualText <FEFF{replacement}> >> BDC\n1 0 0 -1 14 30 Tm\n[<01D4>] TJ\nEMC\n"
        )));
        let pdf = String::from_utf8_lossy(&output.bytes).to_ascii_uppercase();
        assert_eq!(pdf.contains("<01D4> <D55C>"), !first.is_empty());
        assert!(!pdf.contains(&format!("<01D4> <{replacement}>")));
    }
}

#[test]
fn combining_mark_does_not_create_a_word_gap() {
    let font = font(LATIN);
    let mut mark = glyph(&font, '\u{00b4}', 2.0, -2.0);
    mark.advance = 0.0;
    let run = run(
        "e\u{0301}s",
        vec![
            glyph(&font, 'e', 0.0, 0.0),
            mark,
            glyph(&font, 's', 10.0, 0.0),
        ],
        vec![
            Cluster {
                glyphs: 0..2,
                text: 0..3,
            },
            Cluster {
                glyphs: 2..3,
                text: 3..4,
            },
        ],
    );
    let output = write(
        &document(font, vec![Op::GlyphRun(run)]),
        &WriteOptions::default(),
    )
    .unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert!(stream.contains("/Span << /ActualText <FEFF00650301> >> BDC"));
    assert!(!stream.contains("03010020"));
}

#[test]
fn preserves_uncovered_whitespace_in_actual_text() {
    let font = font(LATIN);
    for (text, expected) in [
        ("Hello ", "006F0020"),
        ("H\u{00a0}i", "004800A0"),
        ("\tHi", "00090048"),
    ] {
        let mut glyphs = Vec::new();
        let mut clusters = Vec::new();
        for (start, ch) in text.char_indices().filter(|&(_, ch)| !ch.is_whitespace()) {
            let index = glyphs.len() as u32;
            glyphs.push(glyph(&font, ch, index as f32 * 10.0, 0.0));
            clusters.push(Cluster {
                glyphs: index..index + 1,
                text: start as u32..(start + ch.len_utf8()) as u32,
            });
        }
        let doc = document(
            font.clone(),
            vec![Op::GlyphRun(run(text, glyphs, clusters))],
        );
        let output = write(&doc, &WriteOptions::default()).unwrap();
        let stream = &content_streams(&output.bytes, 1)[0];
        assert!(stream.contains(&format!("/Span << /ActualText <FEFF{expected}> >> BDC")));
    }
}

#[test]
fn omits_empty_whitespace_and_default_ignorable_glyphless_runs() {
    let font = font(LATIN);
    let mut empty = run("", vec![], vec![]);
    empty.level = 1;
    let text = "\t\u{00a0}";
    let whitespace = run(
        text,
        vec![],
        vec![Cluster {
            glyphs: 0..0,
            text: 0..text.len() as u32,
        }],
    );
    let mut ops = vec![Op::GlyphRun(empty), Op::GlyphRun(whitespace)];
    for text in ["\u{200b}", "\u{00ad}", "\u{200f}"] {
        ops.push(Op::GlyphRun(run(text, vec![], vec![])));
    }
    let output = write(&document(font.clone(), ops), &WriteOptions::default()).unwrap();
    assert_eq!(
        output,
        write(&document(font, vec![]), &WriteOptions::default()).unwrap()
    );
}

#[test]
fn rejects_glyphless_runs_with_visible_text() {
    let doc = document(font(LATIN), vec![Op::GlyphRun(run("x", vec![], vec![]))]);
    assert!(matches!(
        write(&doc, &WriteOptions::default()),
        Err(PdfError::InvalidDocument(_))
    ));
}

#[test]
fn rejects_overlapping_cluster_text_ranges_even_in_skipped_groups() {
    let font = font(LATIN);
    let overlap = Op::GlyphRun(run(
        "abc",
        vec![glyph(&font, 'a', 0.0, 0.0), glyph(&font, 'b', 10.0, 0.0)],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 0..2,
            },
            Cluster {
                glyphs: 1..2,
                text: 1..3,
            },
        ],
    ));
    let direct = document(font.clone(), vec![overlap.clone()]);
    let skipped = document(
        font,
        vec![
            Op::Transform(Affine([0.0; 6])),
            Op::Group {
                opacity: 1.0,
                ops: vec![overlap],
            },
        ],
    );
    for (doc, opts) in [
        (direct, WriteOptions::default().max_bytes(0)),
        (skipped, WriteOptions::default()),
    ] {
        assert!(matches!(
            write(&doc, &opts),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn rejects_invalid_glyph_runs_before_serializing() {
    let font = font(LATIN);
    let valid = run(
        "éA",
        vec![glyph(&font, 'é', 0.0, 0.0), glyph(&font, 'A', 10.0, 0.0)],
        vec![
            Cluster {
                glyphs: 0..1,
                text: 0..2,
            },
            Cluster {
                glyphs: 1..2,
                text: 2..3,
            },
        ],
    );
    type Edit = (&'static str, fn(&mut GlyphRun));
    let edits: [Edit; 13] = [
        ("font index", |run| run.font = FontId(1)),
        ("zero size", |run| run.size = 0.0),
        ("negative size", |run| run.size = -1.0),
        ("nonfinite size", |run| run.size = f32::INFINITY),
        ("nonfinite x", |run| run.glyphs[0].x = f32::NAN),
        ("nonfinite y", |run| run.glyphs[0].y = f32::INFINITY),
        ("nonfinite advance", |run| {
            run.glyphs[0].advance = f32::NEG_INFINITY
        }),
        ("glyph gap", |run| run.clusters[0].glyphs = 0..0),
        ("glyph overlap", |run| run.clusters[1].glyphs.start = 0),
        ("glyph overflow", |run| run.clusters[1].glyphs.end = 3),
        ("uncovered glyph", |run| run.clusters.truncate(1)),
        ("text boundary", |run| run.clusters[0].text.end = 1),
        ("text overflow", |run| run.clusters[1].text.end = 4),
    ];
    for (name, edit) in edits {
        let mut run = valid.clone();
        edit(&mut run);
        let doc = document(font.clone(), vec![Op::GlyphRun(run)]);
        assert!(
            matches!(
                write(&doc, &WriteOptions::default().max_bytes(0)),
                Err(PdfError::InvalidDocument(_))
            ),
            "{name}"
        );
    }
}
