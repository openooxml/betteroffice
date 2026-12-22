#![no_main]

use betteroffice_fonts::{Codec, DecodeError, decode_face};
use libfuzzer_sys::fuzz_target;

const MAX_OUTPUT: usize = 1 << 20;

fuzz_target!(|bytes: &[u8]| {
    match decode_face(bytes, None, Codec::Woff2, MAX_OUTPUT) {
        Ok(decoded) => {
            assert!(decoded.font.len() <= MAX_OUTPUT);
            assert!(matches!(
                decoded.font.get(..4),
                Some(b"\0\x01\0\0" | b"true" | b"OTTO")
            ));
            assert!(decoded.payload.is_none());
        }
        Err(error) => assert_eq!(error, DecodeError::Woff2Reconstruction),
    }
});
