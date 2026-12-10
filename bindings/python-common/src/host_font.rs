use std::borrow::Cow;

use betteroffice_fonts::decode_font_face;

pub fn decode(bytes: &[u8], limit: usize) -> Cow<'_, [u8]> {
    if bytes.len() <= limit
        && bytes.starts_with(b"wOF2")
        && let Ok(decoded) = decode_font_face(bytes, "woff2", None, Some(limit))
    {
        return Cow::Owned(decoded.font);
    }
    Cow::Borrowed(bytes)
}
