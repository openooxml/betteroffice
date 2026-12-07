use std::{collections::BTreeMap, fs, io::Read, path::Path};

use flate2::read::ZlibDecoder;

use super::{FontSet, sfnt::Face, subset};
use crate::{
    Cluster, Color, Font, FontId, Glyph, GlyphRun, Paint, PdfError, Point, TextMode, WarningKind,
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
    let prefix = format!("\n{object} 0 obj\n");
    let start = data
        .windows(prefix.len())
        .position(|window| window == prefix.as_bytes())
        .unwrap();
    let object = &data[start + prefix.len()..];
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
    data.iter()
        .copied()
        .chain([0; 3])
        .collect::<Vec<_>>()
        .chunks_exact(4)
        .fold(0u32, |sum, word| {
            sum.wrapping_add(u32::from_be_bytes(word.try_into().unwrap()))
        })
}

fn assert_sfnt(data: &[u8]) {
    let count = usize::from(word(data, 4));
    let search = 1usize << word(data, 8);
    assert!(search <= count && count < search * 2);
    assert_eq!(usize::from(word(data, 6)), search * 16);
    assert_eq!(usize::from(word(data, 10)), (count - search) * 16);
    let mut previous = None;
    for row in data[12..12 + count * 16].chunks_exact(16) {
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
    let mut head = vec![0; 54];
    head[..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    head[12..16].copy_from_slice(&0x5f0f_3cf5u32.to_be_bytes());
    head[18..20].copy_from_slice(&1000u16.to_be_bytes());
    head[50..52].copy_from_slice(&u16::from(!short).to_be_bytes());
    let mut hhea = vec![0; 36];
    hhea[..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    hhea[34..36].copy_from_slice(&5u16.to_be_bytes());
    let hmtx = [0x01, 0xf4, 0, 0].repeat(5);
    let mut maxp = vec![0; 32];
    maxp[..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    maxp[4..6].copy_from_slice(&5u16.to_be_bytes());
    let glyph = [0; 12];
    let component = [
        0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x42, 0, 4, 0, 0, 0x40, 0, 0x40, 0,
    ];
    let composite = [
        0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x2a, 0, 1, 0, 0, 0x40, 0, 1, 0x83, 0, 0, 0, 0, 0,
        0, 0x40, 0, 0, 0, 0, 0, 0x40, 0, 0, 1, 0x00, 0,
    ];
    let glyphs: [&[u8]; 5] = [&glyph, &component, &composite, &glyph, &glyph];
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
    let tables = BTreeMap::from([
        (*b"head", head),
        (*b"hhea", hhea),
        (*b"hmtx", hmtx),
        (*b"maxp", maxp),
        (*b"loca", loca),
        (*b"glyf", glyf),
    ]);
    Font {
        data: subset::assemble(*b"\0\x01\0\0", tables).unwrap().into(),
        index: 0,
        coords: Vec::new(),
    }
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
        for gid in [0, 1, 2, 4] {
            assert_eq!(result.glyph(gid), face.glyph(gid));
        }
        assert!(result.glyph(3).unwrap().is_empty());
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
        bad.clusters[0].text = 0..4;
        assert!(matches!(
            font_set.use_run(&bad),
            Err(PdfError::InvalidDocument(_))
        ));
        assert_eq!(font_set.use_run(&cjk).unwrap(), [1, 2]);
        let emoji = run("😀", &[2]);
        let alias = font_set.use_run(&emoji).unwrap()[0];
        assert!(alias > face.glyph_count());
        assert_eq!(font_set.use_run(&emoji).unwrap(), [alias]);

        let mut pdf = pdf_with_catalog();
        let (refs, warnings) = font_set.write(&mut pdf, &mut 1).unwrap();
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
fn cff_reports_whole_embedding() {
    let font = repo_font("crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf");
    let ttc = collection(&synthetic_font(false), &font);
    let mut set = FontSet::new(std::slice::from_ref(&ttc));
    assert_eq!(set.use_run(&run("한", &[96])).unwrap(), [96]);
    let alias = set.use_run(&run("😀", &[96])).unwrap()[0];
    let mut pdf = pdf_with_catalog();
    let (_, warnings) = set.write(&mut pdf, &mut 1).unwrap();
    assert_eq!(warnings.len(), 1);
    assert_eq!(
        warnings[0].kind,
        WarningKind::FontEmbeddedWhole { font: FontId(0) }
    );
    let bytes = pdf.finish();
    let pdf = String::from_utf8_lossy(&bytes);
    assert!(pdf.contains("/Subtype /CIDFontType0"));
    assert!(pdf.contains("/Subtype /OpenType"));
    assert!(pdf.contains("/FontFile3 "));
    assert!(!pdf.contains("/CIDToGIDMap"));
    let cff_encoding = String::from_utf8(stream(&bytes, 6)).unwrap();
    assert!(cff_encoding.contains("<0060> 468"));
    assert!(cff_encoding.contains(&format!("<{alias:04X}> 468")));
    let program = stream(&bytes, 4);
    assert!(program.starts_with(b"OTTO"));
    assert_sfnt(&program);
    let extracted = Font {
        data: program.into(),
        ..font.clone()
    };
    let extracted = Face::parse(&extracted, FontId(0)).unwrap();
    let font = Face::parse(&font, FontId(0)).unwrap();
    assert_eq!(extracted.glyph_count(), font.glyph_count());
    assert_eq!(extracted.table(b"CFF "), font.table(b"CFF "));
}
