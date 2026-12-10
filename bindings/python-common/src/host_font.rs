use std::borrow::Cow;

use betteroffice_fonts::decode_font_face;

pub fn decode(bytes: &[u8], max_input: usize) -> Cow<'_, [u8]> {
    if bytes.len() <= max_input
        && bytes.starts_with(b"wOF2")
        && let Ok(decoded) = decode_font_face(bytes, "woff2", None, None)
    {
        return Cow::Owned(decoded.font);
    }
    Cow::Borrowed(bytes)
}
