use std::borrow::Cow;

use betteroffice_fonts::{FaceError, decode_font_face};

pub fn decode(bytes: &[u8], max_input: usize) -> Result<Cow<'_, [u8]>, FaceError> {
    if bytes.len() <= max_input && bytes.starts_with(b"wOF2") {
        let decoded = decode_font_face(bytes, "woff2", None, None)?;
        Ok(Cow::Owned(decoded.font))
    } else {
        Ok(Cow::Borrowed(bytes))
    }
}
