use std::borrow::Cow;

use crate::fonts::{FaceError, decode_font_face};

pub(super) fn decode(bytes: &[u8]) -> Result<Cow<'_, [u8]>, FaceError> {
    if bytes.starts_with(b"wOF2") {
        let decoded = decode_font_face(bytes, "woff2", None, None)?;
        Ok(Cow::Owned(decoded.font))
    } else {
        Ok(Cow::Borrowed(bytes))
    }
}
