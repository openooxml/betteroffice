use std::{collections::BTreeMap, fs, io::Read, path::Path};

use flate2::read::ZlibDecoder;

use super::{FontSet, sfnt::Face, subset};
use crate::{
    Cluster, Color, Document, Embedding, Font, FontId, Glyph, GlyphRun, Op, Page, Paint, PdfError,
    Point, Tag4, TextMode, WarningKind, WriteOptions, font_embedding, write,
};

fn repo_font(path: &str) -> Font {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join(path);
    Font {
        data: fs::read(path).unwrap().into(),
        index: 0,
        coords: Vec::new(),
    }
}

fn word(data: &[u8], offset: usize) -> u16 {
    u16::from_be_bytes(data[offset..offset + 2].try_into().unwrap())
}

fn long(data: &[u8], offset: usize) -> u32 {
    u32::from_be_bytes(data[offset..offset + 4].try_into().unwrap())
}

fn stream(data: &[u8], object: u32) -> Vec<u8> {
    let object = pdf_object(data, object);
    let marker = b"\nstream\n";
    let header = object
        .windows(marker.len())
        .position(|window| window == marker)
        .unwrap();
    let dict = std::str::from_utf8(&object[..header]).unwrap();
    let length: usize = dict
        .split_once("/Length ")
        .unwrap()
        .1
        .split_whitespace()
        .next()
        .unwrap()
        .parse()
        .unwrap();
    let start = header + marker.len();
    let data = &object[start..start + length];
    if dict.contains("/FlateDecode") {
        let mut bytes = Vec::new();
        ZlibDecoder::new(data).read_to_end(&mut bytes).unwrap();
        bytes
    } else {
        data.to_vec()
    }
}

fn pdf_object(data: &[u8], object: u32) -> &[u8] {
    let prefix = format!("\n{object} 0 obj\n");
    let start = data
        .windows(prefix.len())
        .position(|window| window == prefix.as_bytes())
        .unwrap();
    let object = &data[start + prefix.len()..];
    let end = object
        .windows(8)
        .position(|bytes| bytes == b"\nendobj\n")
        .unwrap();
    &object[..end]
}

fn collection(first: &Font, second: &Font) -> Font {
    let mut bytes = b"ttcf\0\x01\0\0\0\0\0\x02\0\0\0\0\0\0\0\0".to_vec();
    for (index, font) in [first, second].into_iter().enumerate() {
        let start = bytes.len() as u32;
        bytes[12 + index * 4..16 + index * 4].copy_from_slice(&start.to_be_bytes());
        let mut face = font.data.to_vec();
        let count = usize::from(word(&face, 4));
        for row in (12..).step_by(16).take(count) {
            let offset = long(&face, row + 8);
            face[row + 8..row + 12].copy_from_slice(&(offset + start).to_be_bytes());
            if &face[row..row + 4] == b"head" {
                let offset = offset as usize;
                face[offset + 8..offset + 12].fill(0);
            }
        }
        bytes.extend(face);
        bytes.resize(bytes.len().next_multiple_of(4), 0);
    }
    Font {
        data: bytes.into(),
        index: 1,
        coords: Vec::new(),
    }
}

fn checksum(data: &[u8]) -> u32 {
    let padded = data.iter().copied().chain([0; 3]).collect::<Vec<_>>();
    padded.as_chunks::<4>().0.iter().fold(0u32, |sum, word| {
        sum.wrapping_add(u32::from_be_bytes(*word))
    })
}

fn assert_sfnt(data: &[u8]) {
    let count = usize::from(word(data, 4));
    let search = 1usize << word(data, 8);
    assert!(search <= count && count < search * 2);
    assert_eq!(usize::from(word(data, 6)), search * 16);
    assert_eq!(usize::from(word(data, 10)), (count - search) * 16);
    let mut previous = None;
    for row in data[12..12 + count * 16].as_chunks::<16>().0 {
        let tag = &row[..4];
        assert!(previous.is_none_or(|last| last < tag));
        previous = Some(tag);
        let offset = long(row, 8) as usize;
        let length = long(row, 12) as usize;
        assert_eq!(offset % 4, 0);
        assert!(
            data[offset + length..offset + length.next_multiple_of(4)]
                .iter()
                .all(|&byte| byte == 0)
        );
        let mut table = data[offset..offset + length].to_vec();
        if tag == b"head" {
            table[8..12].fill(0);
        }
        assert_eq!(checksum(&table), long(row, 4), "{tag:?}");
    }
    assert_eq!(checksum(data), 0xb1b0_afba);
}

fn synthetic_font(short: bool) -> Font {
    assemble_font(*b"\0\x01\0\0", synthetic_tables(short))
}

fn synthetic_tables(short: bool) -> BTreeMap<Tag4, Vec<u8>> {
    let mut head = vec![0; 54];
    head[..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    head[12..16].copy_from_slice(&0x5f0f_3cf5u32.to_be_bytes());
    head[18..20].copy_from_slice(&1000u16.to_be_bytes());
    head[50..52].copy_from_slice(&u16::from(!short).to_be_bytes());
    let mut hhea = vec![0; 36];
    hhea[..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    hhea[10..12].copy_from_slice(&500u16.to_be_bytes());
    hhea[34..36].copy_from_slice(&6u16.to_be_bytes());
    let hmtx = [0x01, 0xf4, 0, 0].repeat(6);
    let maxp = words([1, 0, 6, 1, 1, 2, 2, 1, 0, 0, 0, 0, 0, 1, 2, 2]);
    let glyph = [0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x31, 0];
    let component = [
        0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x42, 0, 4, 0, 0, 0x40, 0, 0x40, 0,
    ];
    let composite = [
        0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x2a, 0, 1, 0, 0, 0x40, 0, 1, 0x83, 0, 3, 0, 0, 0,
        0, 0x40, 0, 0, 0, 0, 0, 0x40, 0, 0, 1, 0x00, 0,
    ];
    let glyphs: [&[u8]; 6] = [&glyph, &component, &composite, &glyph, &glyph, &glyph];
    let offsets = std::iter::once(0u32).chain(glyphs.iter().scan(0, |offset, glyph| {
        *offset += glyph.len() as u32;
        Some(*offset)
    }));
    let glyf = glyphs.concat();
    let loca: Vec<u8> = if short {
        offsets
            .flat_map(|offset| ((offset / 2) as u16).to_be_bytes())
            .collect()
    } else {
        offsets.flat_map(u32::to_be_bytes).collect()
    };
    BTreeMap::from([
        (*b"head", head),
        (*b"hhea", hhea),
        (*b"hmtx", hmtx),
        (*b"maxp", maxp),
        (*b"loca", loca),
        (*b"glyf", glyf),
    ])
}

fn words(values: impl IntoIterator<Item = u16>) -> Vec<u8> {
    values.into_iter().flat_map(u16::to_be_bytes).collect()
}

fn assemble_font(tag: Tag4, tables: BTreeMap<Tag4, Vec<u8>>) -> Font {
    Font {
        data: subset::assemble(tag, tables).unwrap().into(),
        index: 0,
        coords: Vec::new(),
    }
}

fn name_table(records: impl IntoIterator<Item = (u16, u16, u16, u16)>, data: &[u8]) -> Vec<u8> {
    let rows = words(
        records
            .into_iter()
            .flat_map(|(platform, id, offset, length)| {
                let (encoding, language) = if platform == 3 { (1, 0x0409) } else { (0, 0) };
                [platform, encoding, language, id, length, offset]
            }),
    );
    let mut name = words([0, (rows.len() / 12) as u16, (rows.len() + 6) as u16]);
    name.extend(rows);
    name.extend_from_slice(data);
    name
}

enum Charset<'a> {
    Predefined(u16),
    Explicit(&'a [u8]),
}

fn cff_index(objects: &[&[u8]]) -> Vec<u8> {
    let mut index = words([objects.len() as u16]);
    index.push(1);
    let mut offset = 1u8;
    for object in objects {
        index.push(offset);
        offset += u8::try_from(object.len()).unwrap();
    }
    index.push(offset);
    index.extend(objects.iter().flat_map(|object| object.iter().copied()));
    index
}

fn cff_font(glyph_count: u16, ros: Option<[u16; 2]>, charset: Charset<'_>) -> Font {
    let mut cff = vec![1, 0, 4, 1];
    cff.extend(cff_index(&[b"BOTest"]));
    let strings = cff_index(&[b"Adobe", b"Test"]);
    let private = [248, 136, 20];
    let mut private_operator = [142, 28, 0, 0, 18];
    let mut top = Vec::new();
    if let Some([registry, ordering]) = ros {
        for sid in [registry, ordering, 0] {
            top.push(28);
            top.extend(sid.to_be_bytes());
        }
        top.extend([12, 30]);
    }
    top.extend([139, 139, 189, 189, 5]);
    let operators = top.len();
    top.extend([28, 0, 0, 15, 28, 0, 0, 17]);
    if ros.is_some() {
        top.extend([28, 0, 0, 12, 36, 28, 0, 0, 12, 37]);
    } else {
        top.extend(private_operator);
    }
    let mut glyphs: Vec<&[u8]> = vec![&[14]; usize::from(glyph_count)];
    if let Some(glyph) = glyphs.get_mut(1) {
        *glyph = &[139, 139, 21, 189, 139, 139, 189, 5, 14];
    }
    let charstrings = cff_index(&glyphs);
    let charstrings_offset = (cff.len() + 5 + top.len() + strings.len() + 2) as u16;
    let private_offset = charstrings_offset + charstrings.len() as u16;
    private_operator[2..4].copy_from_slice(&private_offset.to_be_bytes());
    let mut tail = private.to_vec();
    if ros.is_some() {
        let fd_array = cff_index(&[&private_operator]);
        let fd_array_offset = private_offset + tail.len() as u16;
        let fd_select_offset = fd_array_offset + fd_array.len() as u16;
        top[operators + 9..operators + 11].copy_from_slice(&fd_array_offset.to_be_bytes());
        top[operators + 14..operators + 16].copy_from_slice(&fd_select_offset.to_be_bytes());
        tail.extend(fd_array);
        tail.resize(tail.len() + 1 + usize::from(glyph_count), 0);
    } else {
        top[operators + 8..operators + 13].copy_from_slice(&private_operator);
    }
    let charset_offset = match charset {
        Charset::Predefined(offset) => offset,
        Charset::Explicit(_) => private_offset + tail.len() as u16,
    };
    top[operators + 1..operators + 3].copy_from_slice(&charset_offset.to_be_bytes());
    top[operators + 5..operators + 7].copy_from_slice(&charstrings_offset.to_be_bytes());
    cff.extend(cff_index(&[&top]));
    cff.extend(strings);
    cff.extend([0; 2]);
    cff.extend(charstrings);
    cff.extend(tail);
    if let Charset::Explicit(bytes) = charset {
        cff.extend_from_slice(bytes);
    }
    otto_font(glyph_count, cff, 0)
}

fn otto_font(glyph_count: u16, cff: Vec<u8>, rights: u16) -> Font {
    let mut tables = synthetic_tables(true);
    tables.remove(b"glyf");
    tables.remove(b"loca");
    tables.get_mut(b"head").unwrap()[40..44].copy_from_slice(&[0, 50, 0, 50]);
    tables.get_mut(b"hhea").unwrap()[34..36].copy_from_slice(&glyph_count.to_be_bytes());
    tables.insert(*b"hmtx", words([500, 0].repeat(usize::from(glyph_count))));
    tables.insert(*b"maxp", words([0, 0x5000, glyph_count]));
    tables.insert(*b"CFF ", cff);
    tables.insert(
        *b"cmap",
        words([
            0, 1, 3, 1, 0, 12, 4, 32, 0, 4, 4, 1, 0, 65, 0xffff, 0, 65, 0xffff, 0xffc0, 1, 0, 0,
        ]),
    );
    tables.insert(
        *b"name",
        name_table(
            [(1, 1, 0, 6), (1, 2, 7, 7), (1, 4, 0, 14), (1, 6, 0, 6)],
            b"BOTest Regular",
        ),
    );
    let mut os2 = vec![0; 96];
    os2[..10].copy_from_slice(&words([3, 500, 400, 5, rights]));
    os2[58..62].copy_from_slice(b"NONE");
    os2[62..68].copy_from_slice(&words([0x0040, 65, 65]));
    tables.insert(*b"OS/2", os2);
    let mut post = vec![0; 32];
    post[1] = 3;
    tables.insert(*b"post", post);
    assemble_font(*b"OTTO", tables)
}

const CALL_GLOBAL: &[u8] = &[139, 139, 21, 33, 29, 14];
const CALL_LOCAL: &[u8] = &[28, 255, 149, 10, 11];
const UNUSED: &[u8] = &[175, 177, 5, 11];

fn multi_fd_cff(glyph: &[u8], global: &[u8]) -> (Vec<u8>, usize) {
    let mut cff = vec![1, 0, 4, 2];
    cff.extend(cff_index(&[b"BOTest"]));
    let mut top = vec![248, 27, 248, 28, 141, 12, 30, 139, 139, 189, 189, 5];
    top.extend([
        30, 0x0a, 0x00, 0x1f, 139, 139, 30, 0x0a, 0x00, 0x1f, 139, 139, 12, 7,
    ]);
    let offsets = cff.len() + 5 + top.len();
    top.extend([
        28, 0, 0, 15, 28, 0, 0, 17, 28, 0, 0, 12, 36, 28, 0, 0, 12, 37,
    ]);
    cff.extend(cff_index(&[&top]));
    cff.extend(cff_index(&[
        b"Adobe", b"Test", b"First", b"Unused", b"Last",
    ]));
    cff.extend(cff_index(&[UNUSED, global, &[140, 148, 5, 11]]));
    let charset = cff.len();
    cff.extend([0, 0, 1, 1, 212, 0, 3]);
    let chars = cff.len();
    let mut long = vec![139, 139, 21];
    long.extend([140, 141, 5].repeat(30));
    long.push(14);
    cff.extend(cff_index(&[CALL_GLOBAL, &long, glyph, &[14]]));
    let mut fonts = Vec::new();
    for i in 0..3 {
        let mut fd = vec![248, 29 + i, 12, 38, 149, 28];
        fd.extend((cff.len() as u16).to_be_bytes());
        fd.push(18);
        fonts.push(fd);
        cff.extend([139, 149, 6, 248, 136, 20, 140, 21, 149, 19]);
        cff.extend(cff_index(&[&[150 + i, 160, 5, 34, 29, 11], UNUSED]));
    }
    let array = cff.len();
    cff.extend(cff_index(&[&fonts[0], &fonts[1], &fonts[2]]));
    let select = cff.len();
    cff.extend([3, 0, 3, 0, 0, 0, 0, 1, 1, 0, 2, 2, 0, 4]);
    for (field, value) in [(1, charset), (5, chars), (9, array), (14, select)] {
        let pos = offsets + field;
        cff[pos..pos + 2].copy_from_slice(&(value as u16).to_be_bytes());
    }
    (cff, offsets)
}

fn embed_cid_program(data: Vec<u8>, rights: u16, whole: bool) -> Vec<u8> {
    let font = otto_font(4, data.clone(), rights);
    let mode = if rights == 0 {
        Embedding::Subset
    } else {
        Embedding::Full
    };
    assert_eq!(font_embedding(&font), Ok(mode));
    let mut set = FontSet::new(std::slice::from_ref(&font));
    assert_eq!(set.use_run(&run("A", &[2])).unwrap(), [468]);
    let mut pdf = pdf_with_catalog();
    let (_, warnings) = set.write(&mut pdf, &mut 1, |_| Ok(())).unwrap();
    let bytes = pdf.finish();
    let program = stream(&bytes, 4);
    if whole {
        assert_eq!(warnings.len(), 1);
        assert_eq!(
            warnings[0].kind,
            WarningKind::FontEmbeddedWhole { font: FontId(0) }
        );
        assert_eq!(program, data);
        assert!(String::from_utf8_lossy(pdf_object(&bytes, 2)).contains("/BaseFont /BOTest\n"));
    } else {
        assert!(warnings.is_empty());
        assert!(program.len() < data.len());
    }
    program
}

#[test]
fn nested_global_calls_use_each_glyphs_local_subroutines_after_masks() {
    let mut glyph = vec![141];
    glyph.extend([140, 142].repeat(8));
    glyph.extend([18, 139, 140, 19, 10, 128, 20, 29, 128]);
    glyph.extend(CALL_GLOBAL);
    let (data, _) = multi_fd_cff(&glyph, CALL_LOCAL);
    let program = embed_cid_program(data, 0, false);
    let cff = super::Cff::parse(&program, 2).unwrap();
    assert_eq!(cff.cid(1), 468);
    assert_eq!(cff.supplement, 2);
    assert_eq!(cff.ordering, b"Test");
    let contains = |bytes: &[u8]| program.windows(bytes.len()).any(|w| w == bytes);
    assert!(contains(&cff_index(&[CALL_GLOBAL, &glyph])));
    assert!(contains(&cff_index(&[
        &[11],
        CALL_LOCAL,
        &[140, 148, 5, 11]
    ])));
    for i in [0, 2] {
        assert!(contains(&cff_index(&[
            &[150 + i, 160, 5, 34, 29, 11],
            &[11]
        ])));
    }
    assert!(!contains(UNUSED));
    assert!(!contains(&[248, 30, 12, 38]));
    assert!(contains(&[139, 149, 6, 248, 136, 20, 140, 21]));
    assert!(contains(&[30, 0x0a, 0x00, 0x1f, 139, 139, 12, 7]));
    assert!(program.ends_with(&[0, 0, 1]));
}

#[test]
fn unsafe_or_restricted_cid_subsets_embed_the_original_program_once() {
    let (valid, offsets) = multi_fd_cff(CALL_GLOBAL, CALL_LOCAL);
    embed_cid_program(valid.clone(), 0x0100, true);
    for (field, offset) in [(9, 0x7fffu16), (14, 1), (14, 0xffff)] {
        let mut damaged = valid.clone();
        let pos = offsets + field;
        damaged[pos..pos + 2].copy_from_slice(&offset.to_be_bytes());
        embed_cid_program(damaged, 0, true);
    }
    let mut damaged = valid;
    damaged.pop();
    embed_cid_program(damaged, 0, true);
    for glyph in [
        &[139, 139, 204, 205, 14][..],
        &[140, 139, 139, 204, 205, 14],
        &[140, 140, 12, 10, 10, 14],
        &[139, 139, 19],
        &[255, 0, 0, 0, 1, 29, 14],
    ] {
        embed_cid_program(multi_fd_cff(glyph, CALL_LOCAL).0, 0, true);
    }
    embed_cid_program(multi_fd_cff(CALL_GLOBAL, &[33, 29, 11]).0, 0, true);
    let mut glyph = vec![139; 49];
    glyph.extend([6, 14]);
    embed_cid_program(multi_fd_cff(&glyph, CALL_LOCAL).0, 0, true);
}

fn run(text: &str, gids: &[u16]) -> GlyphRun {
    GlyphRun {
        font: FontId(0),
        size: 12.0,
        origin: Point { x: 0.0, y: 0.0 },
        glyphs: gids
            .iter()
            .map(|&id| Glyph {
                id,
                x: 0.0,
                y: 0.0,
                advance: 1.0,
            })
            .collect(),
        clusters: vec![Cluster {
            glyphs: 0..gids.len() as u32,
            text: 0..text.len() as u32,
        }],
        text: text.into(),
        level: 0,
        paint: Paint::Solid(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 255,
        }),
        mode: TextMode::Fill,
        reading_index: 0,
    }
}

fn pdf_with_catalog() -> pdf_writer::Pdf {
    let mut pdf = pdf_writer::Pdf::new();
    let pages = pdf_writer::Ref::new(101);
    pdf.catalog(pdf_writer::Ref::new(100)).pages(pages);
    pdf.pages(pages).count(0);
    pdf
}

#[test]
fn subset_preserves_glyph_ids_and_checksums() {
    let font = repo_font("crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf");
    let face = Face::parse(&font, FontId(0)).unwrap();
    let kept = [1, 3];
    let bytes = subset::truetype(&face, kept).unwrap();
    assert_eq!(bytes, subset::truetype(&face, kept).unwrap());
    assert_sfnt(&bytes);
    let result = Font {
        data: bytes.into(),
        ..font.clone()
    };
    let result = Face::parse(&result, FontId(0)).unwrap();
    assert_eq!(result.glyph_count(), face.glyph_count());
    assert_eq!(
        result.table(b"head").unwrap()[50..52],
        face.table(b"head").unwrap()[50..52]
    );
    assert!(result.table(b"cmap").is_none());
    assert_eq!(long(result.table(b"post").unwrap(), 0), 0x0003_0000);
    for gid in [0, 1, 3] {
        assert_eq!(result.glyph(gid), face.glyph(gid));
    }
    assert!(result.glyph(300).unwrap().is_empty());
}

#[test]
fn composite_and_cjk_text_share_the_embedding_path() {
    for short in [false, true] {
        let font = synthetic_font(short);
        let face = Face::parse(&font, FontId(0)).unwrap();
        let bytes = subset::truetype(&face, [2]).unwrap();
        assert_sfnt(&bytes);
        let result = Font {
            data: bytes.into(),
            ..font.clone()
        };
        let result = Face::parse(&result, FontId(0)).unwrap();
        for gid in [0, 1, 2, 3, 4] {
            assert_eq!(result.glyph(gid), face.glyph(gid));
        }
        assert!(result.glyph(5).unwrap().is_empty());
        let maxp = result.table(b"maxp").unwrap();
        let composite = result.glyph(2).unwrap();
        let nested = result.glyph(word(composite, 12)).unwrap();
        assert_eq!(word(composite, 20), 3);
        assert_eq!(word(nested, 12), 4);
        assert_eq!(word(maxp, 14), 1);
        assert_ne!(word(composite, 10) & 0x20, 0);
        assert_eq!(word(composite, 18) & 0x20, 0);
        assert_eq!(word(nested, 0), 0xffff);
        assert_eq!(word(nested, 10) & 0x20, 0);
        assert!(word(maxp, 28) >= 2 && word(maxp, 30) >= 2);
        assert!(word(maxp, 26) >= word(composite, 34));
        let [
            _,
            (second_points, second_contours),
            (nested_points, nested_contours),
        ] = [0, 3, 4].map(|gid| {
            let glyph = result.glyph(gid).unwrap();
            let contours = word(glyph, 0);
            assert!((1..=word(maxp, 8)).contains(&contours));
            let points = word(glyph, 8 + 2 * usize::from(contours)) + 1;
            assert!(points <= word(maxp, 6));
            (points, contours)
        });
        assert!(second_points + nested_points <= word(maxp, 10));
        assert!(second_contours + nested_contours <= word(maxp, 12));
        let loca = result.table(b"loca").unwrap();
        let last = if short {
            usize::from(word(loca, loca.len() - 2)) * 2
        } else {
            long(loca, loca.len() - 4) as usize
        };
        assert_eq!(last, result.table(b"glyf").unwrap().len());

        let mut font_set = FontSet::new(std::slice::from_ref(&font));
        let mut cjk = run("漢", &[1, 2]);
        cjk.glyphs[1].advance = 2.0;
        let mut bad = cjk.clone();
        bad.clusters[0].text = 1..3;
        assert!(matches!(
            font_set.use_run(&bad),
            Err(PdfError::InvalidDocument(_))
        ));
        let mut bad = cjk.clone();
        bad.clusters[0].text = 0..4;
        assert!(matches!(
            font_set.use_run(&bad),
            Err(PdfError::InvalidDocument(_))
        ));
        assert_eq!(font_set.use_run(&cjk).unwrap(), [1, 2]);
        let emoji = run("😀", &[2]);
        let alias = font_set.use_run(&emoji).unwrap()[0];
        assert_eq!(alias, face.glyph_count());
        assert_eq!(font_set.use_run(&emoji).unwrap(), [alias]);

        let mut pdf = pdf_with_catalog();
        let (refs, warnings) = font_set.write(&mut pdf, &mut 1, |_| Ok(())).unwrap();
        assert_eq!(refs.len(), 1);
        assert!(warnings.is_empty());
        let bytes = pdf.finish();
        let unicode = String::from_utf8(stream(&bytes, 5))
            .unwrap()
            .to_ascii_uppercase();
        assert!(unicode.contains("<0001> <200B>"));
        assert!(unicode.contains("<0002> <6F22>"));
        assert!(unicode.contains(&format!("<{alias:04X}> <D83DDE00>")));
        assert_eq!(word(&stream(&bytes, 6), usize::from(alias) * 2), 2);
        assert_eq!(stream(&bytes, 4).as_slice(), result.standalone.unwrap());
        let pdf = String::from_utf8_lossy(&bytes);
        assert!(pdf.contains("/CIDToGIDMap 6 0 R"));
        assert!(pdf.contains("/FontFile2 4 0 R"));
    }
}

#[test]
fn cid_cff_subset_keeps_original_codes_in_collections_and_standalone_faces() {
    let font = repo_font("crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf");
    let ttc = collection(&synthetic_font(false), &font);
    let fonts = [ttc, font.clone()];
    let mut set = FontSet::new(&fonts);
    let mut hangul = run("한", &[96]);
    assert_eq!(set.use_run(&hangul).unwrap(), [468]);
    assert_eq!(set.use_run(&run("😀", &[96])).unwrap(), [468]);
    hangul.font = FontId(1);
    assert_eq!(set.use_run(&hangul).unwrap(), [468]);
    let mut pdf = pdf_with_catalog();
    let mut next = 1;
    let (_, warnings) = set.write(&mut pdf, &mut next, |_| Ok(())).unwrap();
    assert_eq!(next, 11);
    assert!(warnings.is_empty());
    let bytes = pdf.finish();
    assert_eq!(stream(&bytes, 4), stream(&bytes, 9));
    let pdf = String::from_utf8_lossy(&bytes);
    assert!(pdf.contains("/FontFile3 "));
    assert!(!pdf.contains("/CIDToGIDMap"));
    let face = Face::parse(&font, FontId(0)).unwrap();
    for (type0, descendant, file, unicode) in [(1, 2, 4, 5), (6, 7, 9, 10)] {
        let type0 = std::str::from_utf8(pdf_object(&bytes, type0)).unwrap();
        assert!(type0.contains("/Encoding /Identity-H"));
        let descendant = std::str::from_utf8(pdf_object(&bytes, descendant)).unwrap();
        assert!(descendant.contains("/Subtype /CIDFontType0\n"));
        let base = descendant
            .lines()
            .find_map(|line| line.trim().strip_prefix("/BaseFont /"))
            .unwrap();
        assert!(type0.contains(&format!("/BaseFont /{base}-Identity-H\n")));
        let file_object = String::from_utf8_lossy(pdf_object(&bytes, file));
        assert!(file_object.contains("/Subtype /CIDFontType0C\n"));
        let program = stream(&bytes, file);
        assert!(program.starts_with(&[1]));
        assert!(!program.starts_with(b"OTTO"));
        assert!(program.len() < face.table(b"CFF ").unwrap().len() / 4);
        assert!(base.as_bytes()[..6].iter().all(u8::is_ascii_uppercase));
        assert_eq!(base.as_bytes()[6], b'+');
        assert_eq!(&program[9..9 + base.len()], base.as_bytes());
        let cff = super::Cff::parse(&program, 2).unwrap();
        assert_eq!(cff.charset.as_deref(), Some(&[0, 468][..]));
        assert_eq!(cff.registry, b"Adobe");
        assert_eq!(cff.ordering, b"Identity");
        assert_eq!(cff.supplement, 0);
        assert!(descendant.contains(&format!("468 [{}]", face.width(96).unwrap())));
        let unicode = String::from_utf8(stream(&bytes, unicode))
            .unwrap()
            .to_ascii_uppercase();
        assert!(unicode.contains("<01D4> <D55C>"));
        assert!(!unicode.contains("<D83DDE00>"));
    }
}

#[test]
fn name_keyed_cff_uses_glyph_ids_and_first_text() {
    let font = cff_font(2, None, Charset::Explicit(&[0, 0, 34]));
    assert_eq!(font_embedding(&font), Ok(Embedding::Full));
    let mut set = FontSet::new(std::slice::from_ref(&font));
    for text in ["a", "z"] {
        assert_eq!(set.use_run(&run(text, &[1])).unwrap(), [1]);
    }
    let mut pdf = pdf_with_catalog();
    let mut next = 1;
    let (_, warnings) = set.write(&mut pdf, &mut next, |_| Ok(())).unwrap();
    assert_eq!(warnings.len(), 1);
    assert_eq!(
        warnings[0].kind,
        WarningKind::FontEmbeddedWhole { font: FontId(0) }
    );
    assert_eq!(next, 6);
    let bytes = pdf.finish();
    let type0 = std::str::from_utf8(pdf_object(&bytes, 1)).unwrap();
    assert!(type0.contains("/Encoding /Identity-H"));
    let descendant = std::str::from_utf8(pdf_object(&bytes, 2)).unwrap();
    assert!(descendant.contains("/Subtype /CIDFontType0"));
    assert!(!descendant.contains("/CIDToGIDMap"));
    let file = String::from_utf8_lossy(pdf_object(&bytes, 4));
    assert!(file.contains("/Subtype /OpenType\n"));
    assert_eq!(stream(&bytes, 4).as_slice(), font.data.as_ref());
    let unicode = String::from_utf8(stream(&bytes, 5))
        .unwrap()
        .to_ascii_uppercase();
    assert!(unicode.contains("<0001> <0061>"));
    assert!(!unicode.contains("<007A>"));
}

#[test]
fn whole_font_program_must_fit_the_memory_budget() {
    let mut tables = synthetic_tables(false);
    let mut os2 = vec![0; 78];
    os2[8..10].copy_from_slice(&0x0100u16.to_be_bytes());
    tables.insert(*b"OS/2", os2);
    tables.insert(*b"TEST", vec![0; 64 * 1024]);
    let font = assemble_font(*b"\0\x01\0\0", tables);
    let collection = collection(&synthetic_font(false), &font);
    assert_eq!(font_embedding(&collection), Ok(Embedding::Full));
    assert_eq!(font_embedding(&font), Ok(Embedding::Full));
    let mut doc = Document {
        fonts: vec![collection],
        pages: vec![Page {
            width: 120.0,
            height: 80.0,
            label: None,
            ops: vec![Op::GlyphRun(run("a", &[1]))],
            artifacts: Vec::new(),
        }],
        ..Document::default()
    };
    let limit = 8 * 1024;
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert!((output.bytes.len() as u64) < limit);
    let options = WriteOptions::default().max_memory(limit);
    assert_eq!(
        write(&doc, &options),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );

    doc.fonts[0] = font;
    let output = write(&doc, &options).unwrap();
    assert!((output.bytes.len() as u64) < limit);
}

#[test]
fn cff_validates_charset_and_resolves_standard_ros_strings() {
    for charset in [
        Charset::Explicit(&[0, 0, 34, 0, 35]),
        Charset::Explicit(&[1, 0, 34, 1]),
        Charset::Explicit(&[2, 0, 34, 0, 1]),
    ] {
        let font = cff_font(3, Some([34, 390]), charset);
        assert_eq!(font_embedding(&font), Ok(Embedding::Subset));
        let mut set = FontSet::new(std::slice::from_ref(&font));
        assert_eq!(set.use_run(&run("A", &[1])).unwrap(), [34]);
        let mut pdf = pdf_with_catalog();
        let (_, warnings) = set.write(&mut pdf, &mut 1, |_| Ok(())).unwrap();
        assert_eq!(warnings.len(), 1);
        assert_eq!(
            warnings[0].kind,
            WarningKind::FontEmbeddedWhole { font: FontId(0) }
        );
        let bytes = pdf.finish();
        let face = Face::parse(&font, FontId(0)).unwrap();
        assert_eq!(stream(&bytes, 4), face.table(b"CFF ").unwrap());
        let type0 = std::str::from_utf8(pdf_object(&bytes, 1)).unwrap();
        assert!(type0.contains("/Encoding /Identity-H"));
        let descendant = std::str::from_utf8(pdf_object(&bytes, 2)).unwrap();
        assert!(descendant.contains("/Registry (A)"));
        assert!(descendant.contains("/Ordering (Semibold)"));
        let unicode = String::from_utf8(stream(&bytes, 5))
            .unwrap()
            .to_ascii_uppercase();
        assert!(unicode.contains("<0022> <0041>"));
    }
    for (charset, glyph_count) in [(0, 229), (1, 166), (2, 87)] {
        let fit = cff_font(glyph_count, None, Charset::Predefined(charset));
        let overflow = cff_font(glyph_count + 1, None, Charset::Predefined(charset));
        assert_eq!(font_embedding(&fit), Ok(Embedding::Full));
        assert_eq!(
            font_embedding(&overflow),
            Err(PdfError::MalformedFont { font: FontId(0) })
        );
    }
    for (ros, charset) in [
        (None, &[3, 0, 34, 0, 35][..]),
        (None, &[0, 0, 34, 0]),
        (None, &[1, 0, 34, 2]),
        (None, &[2, 0, 34, 0, 0]),
        (Some([391, 392]), &[0, 0, 34, 0, 34]),
        (Some([391, 392]), &[1, 0, 0, 1]),
    ] {
        let font = cff_font(3, ros, Charset::Explicit(charset));
        assert_eq!(
            font_embedding(&font),
            Err(PdfError::MalformedFont { font: FontId(0) })
        );
    }
    let invalid_format = cff_font(1, None, Charset::Explicit(&[3]));
    assert_eq!(
        font_embedding(&invalid_format),
        Err(PdfError::MalformedFont { font: FontId(0) })
    );
}

#[test]
fn cid_alias_uses_last_available_code() {
    let count = usize::from(u16::MAX);
    let mut tables = synthetic_tables(true);
    tables.get_mut(b"maxp").unwrap()[4..6].copy_from_slice(&u16::MAX.to_be_bytes());
    tables.get_mut(b"hhea").unwrap()[34..36].copy_from_slice(&1u16.to_be_bytes());
    tables.get_mut(b"hmtx").unwrap().resize(2 * (count + 1), 0);
    tables.insert(*b"loca", vec![0; 2 * (count + 1)]);
    tables.insert(*b"glyf", vec![0; 4]);
    let font = assemble_font(*b"\0\x01\0\0", tables);
    let mut set = FontSet::new(std::slice::from_ref(&font));
    assert_eq!(set.use_run(&run("a", &[1])).unwrap(), [1]);
    assert_eq!(set.use_run(&run("b", &[1])).unwrap(), [u16::MAX]);
    assert!(matches!(
        set.use_run(&run("c", &[1])),
        Err(PdfError::InvalidDocument(_))
    ));
    assert_eq!(set.use_run(&run("b", &[1])).unwrap(), [u16::MAX]);
}

#[test]
fn cluster_text_accepts_rtl_and_empty_ranges() {
    let font = synthetic_font(false);
    let mut set = FontSet::new(std::slice::from_ref(&font));
    let mut rtl = run("abc", &[1, 2]);
    rtl.clusters = vec![
        Cluster {
            glyphs: 0..1,
            text: 1..3,
        },
        Cluster {
            glyphs: 1..2,
            text: 0..1,
        },
        Cluster {
            glyphs: 2..2,
            text: 2..2,
        },
    ];
    assert_eq!(set.use_run(&rtl).unwrap(), [1, 2]);
}

#[test]
fn empty_subset_has_glyf_padding_and_keeps_empty_loca_ranges() {
    for short in [false, true] {
        let mut tables = synthetic_tables(short);
        tables.get_mut(b"loca").unwrap().fill(0);
        tables.insert(*b"glyf", vec![0; 4]);
        let source = assemble_font(*b"\0\x01\0\0", tables);
        let data = {
            let face = Face::parse(&source, FontId(0)).unwrap();
            subset::truetype(&face, []).unwrap()
        };
        assert_sfnt(&data);
        let subset = Font {
            data: data.into(),
            ..source
        };
        let subset = Face::parse(&subset, FontId(0)).unwrap();
        assert_eq!(subset.table(b"glyf").unwrap(), &[0; 4]);
        assert!(subset.table(b"loca").unwrap().iter().all(|&byte| byte == 0));
        let post = subset.table(b"post").unwrap();
        assert_eq!(post.len(), 32);
        assert_eq!(long(post, 0), 0x0003_0000);
    }
}

#[test]
fn subset_preserves_os2_and_post_header_and_normalizes_true() {
    let mut tables = synthetic_tables(false);
    let mut post = vec![0; 4096];
    post[..16].copy_from_slice(&[0, 2, 0, 0, 0xff, 0xfe, 0, 0, 0, 8, 0, 7, 0, 0, 0, 1]);
    let mut os2 = vec![0; 4096];
    os2[1] = 3;
    tables.insert(*b"post", post.clone());
    tables.insert(*b"OS/2", os2.clone());
    tables.insert(*b"name", vec![0; 4096]);
    let font = assemble_font(*b"true", tables);
    let data = {
        let face = Face::parse(&font, FontId(0)).unwrap();
        let whole = subset::whole(&face, |_| Ok(())).unwrap();
        assert_eq!(&whole[..4], b"\0\x01\0\0");
        assert_sfnt(&whole);
        subset::truetype(&face, [1]).unwrap()
    };
    assert_sfnt(&data);
    let font = Font {
        data: data.into(),
        ..font
    };
    let face = Face::parse(&font, FontId(0)).unwrap();
    assert_eq!(&face.tag, b"\0\x01\0\0");
    assert_eq!(face.table(b"OS/2").unwrap(), os2);
    assert!(face.table(b"name").is_none());
    post.truncate(32);
    post[1] = 3;
    assert_eq!(face.table(b"post").unwrap(), post);
}

#[test]
fn subset_zeroes_metrics_from_a_truncated_post_header() {
    let mut tables = synthetic_tables(false);
    tables.insert(*b"post", vec![0, 2, 0, 0, 0xff]);
    let font = assemble_font(*b"\0\x01\0\0", tables);
    let face = Face::parse(&font, FontId(0)).unwrap();
    let subset = Font {
        data: subset::truetype(&face, [1]).unwrap().into(),
        ..font
    };
    let subset = Face::parse(&subset, FontId(0)).unwrap();
    let post = subset.table(b"post").unwrap();
    assert_eq!(long(post, 0), 0x0003_0000);
    assert_eq!(&post[4..], &[0; 28]);
}

#[test]
fn postscript_name_skips_long_and_invalid_records() {
    let mut tables = synthetic_tables(false);
    let data = [b'A'; 64]
        .into_iter()
        .chain(*b"\0X\0/\0B\0O")
        .collect::<Vec<_>>();
    let records = [
        (1, 6, 0, 64),
        (3, 6, 64, 4),
        (3, 6, 64, 4),
        (1, 6, 68, 4),
        (3, 6, 68, 4),
    ];
    tables.insert(*b"name", name_table(records, &data));
    let font = assemble_font(*b"\0\x01\0\0", tables);
    let face = Face::parse(&font, FontId(0)).unwrap();
    assert_eq!(face.name().as_deref(), Some("BO"));
}

#[test]
fn variable_collection_font_warns_once_and_keeps_default_outlines() {
    let mut tables = synthetic_tables(false);
    tables.insert(
        *b"fvar",
        [
            words([1, 0, 16, 2, 1, 20, 0, 8]),
            b"wght".to_vec(),
            words([100, 0, 400, 0, 900, 0, 0, 256]),
        ]
        .concat(),
    );
    let variable = assemble_font(*b"\0\x01\0\0", tables);
    let mut font = collection(&synthetic_font(true), &variable);
    font.coords.push((*b"wght", 700.0));
    let mut set = FontSet::new(std::slice::from_ref(&font));
    for text in ["a", "b"] {
        set.use_run(&run(text, &[2])).unwrap();
    }
    let mut pdf = pdf_with_catalog();
    let (_, warnings) = set.write(&mut pdf, &mut 1, |_| Ok(())).unwrap();
    let kinds: Vec<_> = warnings.into_iter().map(|warning| warning.kind).collect();
    assert_eq!(
        kinds,
        [WarningKind::FontVariationIgnored { font: FontId(0) }]
    );
    let program = stream(&pdf.finish(), 4);
    let extracted = Font {
        data: program.into(),
        index: 0,
        coords: vec![],
    };
    let extracted = Face::parse(&extracted, FontId(0)).unwrap();
    let original = Face::parse(&variable, FontId(0)).unwrap();
    assert!(extracted.table(b"fvar").is_none());
    assert_eq!(extracted.glyph(2), original.glyph(2));
}
