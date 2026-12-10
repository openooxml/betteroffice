#![cfg(feature = "woff2")]

use betteroffice_fonts::{
    Codec, DecodeError, FaceError, WOFF2T_MAX_OUTPUT, decode_face, decode_font_face_js,
};
use sha2::{Digest, Sha256};

const REGULAR: &[u8] = include_bytes!("fixtures/Synthetic-Regular.woff2");
const BOLD: &[u8] = include_bytes!("fixtures/Synthetic-Bold.woff2");
const REFERENCE_SHA256_REGULAR: &str =
    "82f68c00d05d85acb6393df3a6ced1b89cd44bb879b505b69eff507236209cd0";
const REFERENCE_SHA256_BOLD: &str =
    "6c8fd285923807d9311bd806418a55ef145a3d8827c6e9d0057e42c7051af9ab";

#[test]
fn matches_reference_decoder() {
    for (bytes, hash) in [
        (REGULAR, REFERENCE_SHA256_REGULAR),
        (BOLD, REFERENCE_SHA256_BOLD),
    ] {
        let decoded = decode_face(bytes, None, Codec::Woff2, WOFF2T_MAX_OUTPUT).unwrap();
        assert_eq!(format!("{:x}", Sha256::digest(&decoded.font)), hash);
    }
}

#[test]
fn decodes_standard_faces_through_the_worker_entry() {
    for bytes in [REGULAR, BOLD] {
        let decoded = decode_font_face_js(bytes, "woff2", None, None).unwrap();
        assert!(decoded.font.starts_with(b"\0\x01\0\0"));
        assert_eq!(decoded.payload, None);
        assert_eq!(
            decode_font_face_js(bytes, "woff2", Some(&[]), None),
            Err(FaceError::Decode(DecodeError::Woff2Reconstruction))
        );
    }
    assert_eq!(
        decode_font_face_js(b"not a font", "woff2", None, None),
        Err(FaceError::Decode(DecodeError::Woff2Reconstruction))
    );
    assert_eq!(
        decode_font_face_js(REGULAR, "woff2", None, Some(1.5)),
        Err(FaceError::Decode(DecodeError::Woff2Reconstruction))
    );
}

#[test]
fn rejects_truncation_at_every_offset() {
    let mut bytes = REGULAR.to_vec();
    for end in (0..REGULAR.len()).rev() {
        bytes.truncate(end);
        if let Some(length) = bytes.get_mut(8..12) {
            length.copy_from_slice(&(end as u32).to_be_bytes());
        }
        assert_rejected(&bytes, WOFF2T_MAX_OUTPUT);
    }
}

#[test]
fn rejects_brotli_streams_truncated_at_every_byte() {
    let stream = u32::from_be_bytes(REGULAR[20..24].try_into().unwrap());
    for cut in 1..=stream {
        let end = REGULAR.len() - cut as usize;
        let mut bytes = REGULAR[..end].to_vec();
        write_u32(&mut bytes, 8, end as u32);
        write_u32(&mut bytes, 20, stream - cut);
        assert_rejected(&bytes, WOFF2T_MAX_OUTPUT);
    }
}

#[test]
fn rejects_truncated_brotli_with_matching_header_lengths() {
    let directory = [5, 4];
    let mut bytes = container(&directory, 1, 32, &uncompressed(b"abcd"));
    let end = bytes.len() - 4;
    bytes.truncate(end);
    write_u32(&mut bytes, 8, end as u32);
    write_u32(&mut bytes, 20, (end - 48 - directory.len()) as u32);
    assert_rejected(&bytes, 32);
}

#[test]
fn rejects_bad_headers_and_sizes() {
    for (offset, value) in [
        (4, u32::from_be_bytes(*b"ttcf")),
        (8, 0),
        (12, 0),
        (12, 4096 << 16),
        (12, (1 << 16) | 1),
        (20, u32::MAX),
    ] {
        let mut bytes = container(&[5, 1], 1, 32, &uncompressed(b"a"));
        write_u32(&mut bytes, offset, value);
        assert_rejected(&bytes, usize::MAX);
    }
    assert_rejected(&container(&[5, 1], 1, 32, &uncompressed(b"a")), 31);
    let mut directory = vec![10, 4];
    directory.extend_from_slice(&base128(WOFF2T_MAX_OUTPUT as u32));
    directory.extend_from_slice(&[11, 4, 0, 5, 1]);
    assert_rejected(
        &container(&directory, 3, 72, &uncompressed(b"a")),
        usize::MAX,
    );
}

#[test]
fn rejects_out_of_bounds_and_overlapping_blocks() {
    let compressed = uncompressed(b"a");
    let bytes = container(&[5, 1], 1, 32, &compressed);
    let compressed_start = 50;
    let metadata_start = bytes.len() as u32;
    let mut with_metadata = bytes;
    with_metadata.extend_from_slice(&[0; 8]);
    let len = with_metadata.len() as u32;
    write_u32(&mut with_metadata, 8, len);
    write_u32(&mut with_metadata, 28, metadata_start);
    write_u32(&mut with_metadata, 32, 4);
    write_u32(&mut with_metadata, 36, 4);
    write_u32(&mut with_metadata, 40, metadata_start + 4);
    write_u32(&mut with_metadata, 44, 4);
    assert!(decode_face(&with_metadata, None, Codec::Woff2, 32).is_ok());

    for (offset, value) in [
        (28, compressed_start),
        (32, 9),
        (40, metadata_start + 1),
        (44, 5),
    ] {
        let mut bytes = with_metadata.clone();
        write_u32(&mut bytes, offset, value);
        assert_rejected(&bytes, 32);
    }
}

#[test]
fn rejects_duplicate_tags_and_invalid_base128() {
    let compressed = uncompressed(b"ab");
    for (directory, tables) in [
        ([5, 1, 5, 1].as_slice(), 2),
        (&[5, 1, 63, b'n', b'a', b'm', b'e', 1], 2),
        (&[5, 0x80, 2], 1),
        (&[5, 0x90, 0x80, 0x80, 0x80, 0], 1),
        (&[5, 0x81, 0x80, 0x80, 0x80, 0x80, 0], 1),
        (&[10, 1, 0x80, 2], 1),
    ] {
        assert_rejected(&container(directory, tables, 64, &compressed), 64);
    }
}

#[test]
fn requires_brotli_output_to_match_the_declared_stream_size() {
    let compressed = uncompressed(b"ab");
    let bytes = container(&[5, 2], 1, 32, &compressed);
    assert!(decode_face(&bytes, None, Codec::Woff2, 32).is_ok());
    for declared in [1, 3] {
        assert_rejected(&container(&[5, declared], 1, 32, &compressed), 32);
    }
    let compressed = repeated_byte_stream();
    let bytes = container(&[5, 68], 1, 96, &compressed);
    let decoded = decode_face(&bytes, None, Codec::Woff2, 96).unwrap();
    assert_eq!(&decoded.font[28..], &[b'a'; 68]);
    assert_rejected(&container(&[5, 67], 1, 96, &compressed), 96);
}

#[test]
fn rejects_maximum_brotli_metablock_for_a_one_byte_table() {
    let mut bits = Bits::default();
    bits.write(15, 4);
    bits.write(0, 1);
    bits.write(2, 2);
    bits.write((1 << 24) - 1, 24);
    bits.write(1, 1);
    assert_rejected(&container(&[5, 1], 1, 32, &bits.bytes), 32);
}

#[test]
fn reconstructs_short_loca_with_odd_length_glyphs() {
    let mut glyf = vec![0; 36];
    glyf[5] = 2;
    for (index, size) in [4, 2, 2, 4, 0, 4, 0].into_iter().enumerate() {
        write_u32(&mut glyf, 8 + 4 * index, size);
    }
    glyf.extend_from_slice(&[0, 1, 0, 1, 1, 1, 20, 20]);
    glyf.extend_from_slice(&[0; 8]);
    let bytes = container(&[10, 36, 52, 11, 6, 0], 2, 88, &uncompressed(&glyf));
    let decoded = decode_face(&bytes, None, Codec::Woff2, 92).unwrap();
    assert_eq!(decoded.font.len(), 92);
    assert_eq!(&decoded.font[84..90], &[0, 0, 0, 10, 0, 20]);
    assert_rejected(&bytes, 91);
}

#[test]
fn reconstructs_transformed_horizontal_metrics() {
    let bytes = transformed_horizontal_metrics(&[3, 0x01, 0xf4]);
    let decoded = decode_face(&bytes, None, Codec::Woff2, 120).unwrap();
    assert_eq!(&decoded.font[116..], &[0x01, 0xf4, 0, 0]);
    assert_rejected(&bytes, 119);
}

#[test]
fn rejects_unreadable_transformed_horizontal_metrics() {
    for hmtx in [b"".as_slice(), &[3, 0x01], &[0xff, 0x01, 0xf4]] {
        assert_rejected(&transformed_horizontal_metrics(hmtx), 120);
    }
}

fn transformed_horizontal_metrics(hmtx: &[u8]) -> Vec<u8> {
    let mut stream = vec![0; 42];
    stream[5] = 1;
    write_u32(&mut stream, 8, 2);
    write_u32(&mut stream, 28, 4);
    stream.extend_from_slice(&[0; 34]);
    stream.extend_from_slice(&[0, 1]);
    stream.extend_from_slice(hmtx);
    let directory = [10, 0, 42, 11, 4, 0, 2, 36, 0x43, 4, hmtx.len() as u8];
    container(&directory, 4, 120, &uncompressed(&stream))
}

#[test]
fn rejects_truncated_glyph_substreams_and_nested_woff2() {
    let mut glyf = vec![0; 36];
    glyf[5] = 1;
    write_u32(&mut glyf, 8, 2);
    assert_rejected(
        &container(&[10, 0, 36, 11, 4, 0], 2, 48, &uncompressed(&glyf)),
        48,
    );

    let mut directory = vec![5];
    directory.extend_from_slice(&base128(REGULAR.len() as u32));
    let mut nested = container(&directory, 1, 4096, &uncompressed(REGULAR));
    nested[4..8].copy_from_slice(b"wOF2");
    assert_rejected(&nested, 4096);
}

fn assert_rejected(bytes: &[u8], limit: usize) {
    assert_eq!(
        decode_face(bytes, None, Codec::Woff2, limit),
        Err(DecodeError::Woff2Reconstruction)
    );
}

fn container(directory: &[u8], tables: u16, sfnt_size: u32, compressed: &[u8]) -> Vec<u8> {
    let mut bytes = vec![0; 48];
    bytes[..8].copy_from_slice(b"wOF2\0\x01\0\0");
    bytes[12..14].copy_from_slice(&tables.to_be_bytes());
    write_u32(&mut bytes, 16, sfnt_size);
    write_u32(&mut bytes, 20, compressed.len() as u32);
    bytes.extend_from_slice(directory);
    bytes.extend_from_slice(compressed);
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    let len = bytes.len() as u32;
    write_u32(&mut bytes, 8, len);
    bytes
}

fn write_u32(bytes: &mut [u8], offset: usize, value: u32) {
    bytes[offset..offset + 4].copy_from_slice(&value.to_be_bytes());
}

fn base128(mut value: u32) -> Vec<u8> {
    let mut bytes = vec![(value & 127) as u8];
    value >>= 7;
    while value != 0 {
        bytes.push((value & 127) as u8 | 128);
        value >>= 7;
    }
    bytes.reverse();
    bytes
}

#[derive(Default)]
struct Bits {
    bytes: Vec<u8>,
    len: usize,
}

impl Bits {
    fn write(&mut self, value: u32, width: usize) {
        for bit in 0..width {
            if self.len.is_multiple_of(8) {
                self.bytes.push(0);
            }
            self.bytes[self.len / 8] |= (((value >> bit) & 1) as u8) << (self.len % 8);
            self.len += 1;
        }
    }
}

fn uncompressed(data: &[u8]) -> Vec<u8> {
    let mut bits = Bits::default();
    bits.write(0, 1);
    for block in data.chunks(1 << 16) {
        bits.write(0, 3);
        bits.write(block.len() as u32 - 1, 16);
        bits.write(1, 1);
        bits.bytes.extend_from_slice(block);
        bits.len = bits.bytes.len() * 8;
    }
    bits.write(3, 2);
    bits.bytes
}

fn repeated_byte_stream() -> Vec<u8> {
    let mut bits = Bits::default();
    bits.write(2, 5);
    bits.write(67, 16);
    bits.write(0, 13);
    // Singleton trees encode literal 'a', then insert four and copy 54–69 from distance four.
    for (symbol, width) in [(u32::from(b'a'), 8), (103, 10), (0, 6)] {
        bits.write(1, 4);
        bits.write(symbol, width);
    }
    bits.write(10, 4);
    bits.bytes
}
