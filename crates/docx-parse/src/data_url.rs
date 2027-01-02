//! Pictures that are written into an address, read as browsers read them.

use base64::Engine as _;
use base64::alphabet;
use base64::engine::general_purpose::STANDARD;
use base64::engine::{DecodePaddingMode, GeneralPurpose, GeneralPurposeConfig};

/// Takes any last letter; the padding is taken off before.
const FORGIVING: GeneralPurpose = GeneralPurpose::new(
    &alphabet::STANDARD,
    GeneralPurposeConfig::new()
        .with_decode_allow_trailing_bits(true)
        .with_decode_padding_mode(DecodePaddingMode::RequireNone),
);

/// `url` without the blanks a browser leaves out in front.
fn trimmed(url: &str) -> &str {
    url.trim_start_matches(|letter| letter <= ' ')
}

pub fn is_data_url(url: &str) -> bool {
    trimmed(url)
        .get(..5)
        .is_some_and(|scheme| scheme.eq_ignore_ascii_case("data:"))
}

/// The media type in small letters, without parameters, and the bytes. The
/// address may be in capitals, have parameters, percent signs and white space,
/// and lack the padding of its base64. `None` where a browser finds no bytes.
pub fn read(url: &str) -> Option<(String, Vec<u8>)> {
    if !is_data_url(url) {
        return None;
    }
    let (kind, body) = trimmed(url)[5..].split_once(',')?;
    let kind = kind.replace(['\t', '\n', '\r'], "");
    let kind = kind.trim();
    let body = body.split_once('#').map_or(body, |(body, _)| body);
    let mut bytes = percent_decoded(body);
    let encoded = kind
        .len()
        .checked_sub("base64".len())
        .filter(|at| {
            kind.get(*at..)
                .is_some_and(|end| end.eq_ignore_ascii_case("base64"))
        })
        .and_then(|at| kind[..at].trim_end_matches(' ').strip_suffix(';'));
    if encoded.is_some() {
        bytes.retain(|byte| !byte.is_ascii_whitespace());
        for _ in 0..2 {
            bytes.pop_if(|byte| *byte == b'=');
        }
        bytes = FORGIVING.decode(&bytes).ok()?;
    }
    let essence = encoded.unwrap_or(kind).split(';').next()?;
    (!bytes.is_empty()).then(|| (essence.trim().to_ascii_lowercase(), bytes))
}

/// The address of a picture as this library writes it, or `None` where it is
/// written so already or cannot be read.
pub fn plain(url: &str) -> Option<String> {
    let is_plain = url
        .strip_prefix("data:")
        .and_then(|rest| rest.split_once(";base64,"))
        .is_some_and(|(kind, body)| {
            kind.bytes()
                .all(|byte| matches!(byte, b'a'..=b'z' | b'0'..=b'9' | b'/' | b'+' | b'.' | b'-'))
                && body.len().is_multiple_of(4)
                && body.len().checked_sub(4).is_some_and(|end| {
                    // The last letter may hold bits that no byte has.
                    STANDARD.decode(&body.as_bytes()[end..]).is_ok()
                })
                && !body
                    .bytes()
                    .any(|byte| byte == b'%' || byte.is_ascii_whitespace())
        });
    if is_plain {
        return None;
    }
    let (kind, bytes) = read(url)?;
    Some(format!("data:{kind};base64,{}", STANDARD.encode(bytes)))
}

fn percent_decoded(text: &str) -> Vec<u8> {
    let text = text.as_bytes();
    let mut bytes = Vec::with_capacity(text.len());
    let mut at = 0;
    while at < text.len() {
        let digit = |offset: usize| char::from(*text.get(at + offset)?).to_digit(16);
        if text[at] == b'%'
            && let (Some(high), Some(low)) = (digit(1), digit(2))
        {
            bytes.push((high * 16 + low) as u8);
            at += 3;
        } else {
            bytes.push(text[at]);
            at += 1;
        }
    }
    bytes
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;

    /// One picture of the bytes 251, 255, 191, 1, in the ways a browser reads.
    pub(crate) const FORMS: [&str; 12] = [
        "data:image/png;base64,+/+/AQ==",
        "data:image/png;BASE64,+/+/AQ==",
        "DATA:IMAGE/PNG;base64,+/+/AQ==",
        "data:image/png;base64,+/+/AQ",
        "data:image/png;base64,+/+/AR==",
        "data:image/png;base64, +/+/\r\n\tAQ== ",
        "data:image/png;charset=utf-8;name=a.png;base64,+/+/AQ==",
        "data:image/png ; base64,+/+/AQ==",
        "data:image/png;base64,%2B/%2b/AQ%3D%3D#top",
        "data:image/png,%FB%FF%BF%01",
        " \n data:image/png;base64,+/+/AQ==",
        "data:image/png;base64,+/+/AQ=",
    ];

    pub(crate) const UNREADABLE: [&str; 6] = [
        "data:image/png;base64,",
        "data:image/png;base64,AQIDB",
        "data:image/png;base64,A-_D",
        "data:image/png;base64,AQI=D",
        "data:image/png",
        "data:",
    ];

    #[test]
    fn an_address_is_read_as_a_browser_reads_it() {
        for url in FORMS {
            assert_eq!(
                read(url),
                Some(("image/png".to_owned(), vec![251, 255, 191, 1])),
                "{url}"
            );
        }
        let svg = read("data:image/svg+xml;utf8,<svg width='100%'/>").unwrap();
        assert_eq!(svg.0, "image/svg+xml");
        assert_eq!(svg.1, b"<svg width='100%'/>");
        for url in UNREADABLE.into_iter().chain(["", "dat", "http://a/b.png"]) {
            assert_eq!(read(url), None, "{url}");
            assert_eq!(plain(url), None, "{url}");
        }
    }

    #[test]
    fn an_address_is_written_anew_only_when_it_is_not_plain() {
        assert_eq!(plain(FORMS[0]), None);
        for url in &FORMS[1..] {
            assert_eq!(plain(url).as_deref(), Some(FORMS[0]), "{url}");
        }
    }
}
