#[cfg(feature = "wasm")]
use betteroffice_fonts::{
    Codec, DecodeError, FaceError, WOFF2T_MAX_OUTPUT, decode_face, decode_font_face_js,
};
#[cfg(feature = "wasm")]
use sha2::{Digest, Sha256};

const LIBERATION_SANS: &[u8] = include_bytes!("fonts/LiberationSans-Regular.woff2");
#[cfg(feature = "wasm")]
const REFERENCE_SHA256_LIBERATION_SANS: &str = "TO-BE-FILLED-BY-REFERENCE-RUN";

#[test]
fn decode_web_fonts_without_changing_registered_fonts() {
    let raw = include_bytes!("fonts/LiberationSans-Regular.ttf");
    for font in [
        include_bytes!("fonts/LiberationSans-Regular.woff").as_slice(),
        LIBERATION_SANS,
    ] {
        let decoded = docx_edit::decode_resident_font(font).unwrap();
        let mut registry = ooxml_text::FontStore::new();
        registry.register(decoded).unwrap();
        assert_eq!(registry.font_count(), 1);
    }
    assert_eq!(docx_edit::decode_resident_font(raw).unwrap(), raw);
    for font in [b"wOF2".as_slice(), b"wOFF".as_slice(), &[1, 2, 3]] {
        assert!(docx_edit::decode_resident_font(font).is_err());
    }
}

#[cfg(feature = "wasm")]
#[test]
#[ignore = "requires reference-decoder SHA-256 digests"]
fn liberation_sans_matches_reference_decoder() {
    let decoded = decode_face(LIBERATION_SANS, None, Codec::Woff2, WOFF2T_MAX_OUTPUT).unwrap();
    assert_eq!(
        format!("{:x}", Sha256::digest(&decoded.font)),
        REFERENCE_SHA256_LIBERATION_SANS
    );
}

#[cfg(feature = "wasm")]
#[test]
fn decodes_liberation_sans_through_the_worker_entry() {
    let decoded = decode_font_face_js(LIBERATION_SANS, "woff2", None, None).unwrap();
    assert!(decoded.font.starts_with(b"\0\x01\0\0"));
    assert_eq!(decoded.payload, None);
    assert_eq!(
        decode_font_face_js(LIBERATION_SANS, "woff2", Some(&[]), None),
        Err(FaceError::Decode(DecodeError::Woff2Reconstruction))
    );
}
