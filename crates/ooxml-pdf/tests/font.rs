use std::{fs, path::Path};

use ooxml_pdf::{Embedding, Font, FontId, PdfError, font_embedding};

fn repo_font(path: &str) -> Vec<u8> {
    fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../..")
            .join(path),
    )
    .unwrap()
}

fn font(data: Vec<u8>, index: u32) -> Font {
    Font {
        data: data.into(),
        index,
        coords: Vec::new(),
    }
}

fn table(data: &[u8], tag: &[u8; 4]) -> (usize, usize, usize) {
    let count = u16::from_be_bytes(data[4..6].try_into().unwrap());
    for row in (12..).step_by(16).take(usize::from(count)) {
        if &data[row..row + 4] == tag {
            let offset = u32::from_be_bytes(data[row + 8..row + 12].try_into().unwrap());
            let length = u32::from_be_bytes(data[row + 12..row + 16].try_into().unwrap());
            return (row, offset as usize, length as usize);
        }
    }
    panic!("missing table {tag:?}");
}

fn latin() -> Vec<u8> {
    repo_font("crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf")
}

#[test]
fn embedding_permissions() {
    let data = latin();
    let (row, os2, length) = table(&data, b"OS/2");
    assert!(length >= 96);
    for (flags, expected) in [
        (0x0000u16, Embedding::Subset),
        (0x0004, Embedding::Subset),
        (0x0008, Embedding::Subset),
        (0x0006, Embedding::Subset),
        (0x000a, Embedding::Subset),
        (0x000c, Embedding::Subset),
        (0x000e, Embedding::Subset),
        (0x0100, Embedding::Full),
        (0x0104, Embedding::Full),
        (0x0106, Embedding::Full),
        (0x0108, Embedding::Full),
        (0x0002, Embedding::Forbidden),
        (0x0102, Embedding::Forbidden),
        (0x0200, Embedding::Forbidden),
        (0x0202, Embedding::Forbidden),
        (0x0208, Embedding::Forbidden),
    ] {
        let mut bytes = data.clone();
        bytes[row + 12..row + 16].copy_from_slice(&96u32.to_be_bytes());
        bytes[os2..os2 + 2].copy_from_slice(&3u16.to_be_bytes());
        bytes[os2 + 8..os2 + 10].copy_from_slice(&flags.to_be_bytes());
        assert_eq!(
            font_embedding(&font(bytes, 0)),
            Ok(expected),
            "{flags:#06x}"
        );
    }

    let mut missing = data.clone();
    missing[row..row + 4].copy_from_slice(b"none");
    assert_eq!(font_embedding(&font(missing, 0)), Ok(Embedding::Subset));

    let mut short = data.clone();
    short[os2..os2 + 2].copy_from_slice(&3u16.to_be_bytes());
    short[os2 + 8..os2 + 10].fill(0);
    short[row + 12..row + 16].copy_from_slice(&95u32.to_be_bytes());
    assert_eq!(font_embedding(&font(short, 0)), Ok(Embedding::Forbidden));

    let mut bitmap = data;
    let (glyf, _, _) = table(&bitmap, b"glyf");
    bitmap[glyf..glyf + 4].copy_from_slice(b"CBDT");
    assert_eq!(font_embedding(&font(bitmap, 0)), Ok(Embedding::Forbidden));
}

#[test]
fn rejects_68_byte_version_zero_os2_table() {
    let mut data = latin();
    let (row, os2, _) = table(&data, b"OS/2");
    data[row + 12..row + 16].copy_from_slice(&68u32.to_be_bytes());
    data[os2..os2 + 2].fill(0);
    data[os2 + 8..os2 + 10].fill(0);
    assert_eq!(font_embedding(&font(data, 0)), Ok(Embedding::Forbidden));
}

#[test]
fn rejects_malformed_sfnt() {
    let expected = Err(PdfError::MalformedFont { font: FontId(0) });
    let data = latin();
    for len in [0, 3, 11, data.len() / 2] {
        assert_eq!(font_embedding(&font(data[..len].to_vec(), 0)), expected);
    }
    assert_eq!(font_embedding(&font(data.clone(), 1)), expected);

    let (row, _, _) = table(&data, b"glyf");
    let mut bad_offset = data.clone();
    bad_offset[row + 8..row + 12].copy_from_slice(&u32::MAX.to_be_bytes());
    assert_eq!(font_embedding(&font(bad_offset, 0)), expected);

    let (_, loca, len) = table(&data, b"loca");
    for range in [loca..loca + 4, loca + len - 2..loca + len] {
        let mut bad_loca = data.clone();
        bad_loca[range].fill(0xff);
        assert_eq!(font_embedding(&font(bad_loca, 0)), expected);
    }

    let collection = b"ttcf\0\x01\0\0\0\0\0\x01\0\0\0\x10".to_vec();
    assert_eq!(font_embedding(&font(collection, 1)), expected);
}

#[test]
fn cid_cff_allows_subsets_and_cff2_is_forbidden() {
    let mut bytes = repo_font("crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf");
    let (row, _, _) = table(&bytes, b"CFF ");
    assert_eq!(
        font_embedding(&font(bytes.clone(), 0)),
        Ok(Embedding::Subset)
    );
    bytes[row..row + 4].copy_from_slice(b"CFF2");
    assert_eq!(font_embedding(&font(bytes, 0)), Ok(Embedding::Forbidden));

    let mut glyf = latin();
    let (row, _, _) = table(&glyf, b"OS/2");
    glyf[row..row + 4].copy_from_slice(b"CFF2");
    assert_eq!(font_embedding(&font(glyf, 0)), Ok(Embedding::Forbidden));
}
