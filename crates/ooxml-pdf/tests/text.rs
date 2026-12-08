use std::fs;
use std::io::Read;
use std::path::Path;

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Affine, Cluster, Color, Document, Font, FontId, Glyph, GlyphRun, LineCap, LineJoin, Op, Page,
    Paint, PdfError, Point, Stroke, TextMode, Warning, WarningKind, WriteOptions, write,
};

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

fn u16_at(data: &[u8], offset: usize) -> u16 {
    u16::from_be_bytes(data[offset..offset + 2].try_into().unwrap())
}

fn u32_at(data: &[u8], offset: usize) -> u32 {
    u32::from_be_bytes(data[offset..offset + 4].try_into().unwrap())
}

fn glyph_id(font: &Font, ch: char) -> u16 {
    let data = &font.data;
    let table = data[12..]
        .as_chunks::<16>()
        .0
        .iter()
        .take(usize::from(u16_at(data, 4)))
        .find(|record| &record[..4] == b"cmap")
        .unwrap();
    let cmap = &data[u32_at(table, 8) as usize..];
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
fn writes_actual_text_for_rtl_clusters_and_unpainted_spaces() {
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
        Op::GlyphRun(combined),
        Op::GlyphRun(glyphless),
        Op::GlyphRun(explicit_space),
        Op::GlyphRun(gap("Hi", 20.0, 1..2)),
        Op::GlyphRun(gap("H i", 10.0, 2..3)),
    ];
    let output = write(&document(font, ops), &WriteOptions::default()).unwrap();
    let stream = &content_streams(&output.bytes, 1)[0];
    assert!(stream.contains("/Span << /ActualText <FEFF05D0D83DDE00> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF00E9> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF000900410009> >> BDC"));
    assert!(stream.contains("/Span << /ActualText <FEFF00480069> >> BDC"));
    assert_eq!(
        stream
            .matches("/Span << /ActualText <FEFF00480020> >> BDC")
            .count(),
        1
    );
    assert_eq!(stream.matches(" BDC").count(), 5);
    assert_eq!(
        stream.matches(" BDC").count(),
        stream.matches("EMC\n").count()
    );
}

#[test]
fn embeds_the_korean_cff_face_in_full() {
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
    assert_eq!(
        output.warnings,
        vec![Warning {
            page: None,
            kind: WarningKind::FontEmbeddedWhole { font: FontId(0) },
        }]
    );
    let streams = content_streams(&output.bytes, 1);
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert!(pdf.contains("/Subtype /CIDFontType0"));
    assert!(pdf.contains("/Encoding /Identity-H"));
    let unicode = pdf.to_ascii_uppercase();
    for (cid, text) in [(58_199, "D55C"), (48_123, "AE00")] {
        assert!(streams[0].contains(&format!("[<{cid:04X}>] TJ\n")));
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
