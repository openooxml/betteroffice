use serde::de::DeserializeOwned;

use crate::ParseError;
use crate::nesting::{MAX_JSON_DEPTH, limit, with_nesting_stack};

#[doc(hidden)]
pub fn nesting_depth(json: &[u8], part: &str) -> Result<usize, ParseError> {
    ooxml_drawingml::docx_json::nesting_depth(json, MAX_JSON_DEPTH)
        .ok_or_else(|| limit("nestingDepth", part))
}

#[doc(hidden)]
pub fn with_json_stack<R>(
    json: &[u8],
    part: &str,
    f: impl FnOnce() -> R,
) -> Result<R, ParseError> {
    let depth = nesting_depth(json, part)?;
    Ok(with_nesting_stack(depth, f))
}

#[doc(hidden)]
pub fn decode<T: DeserializeOwned>(json: impl AsRef<[u8]>, part: &str) -> Result<T, ParseError> {
    let json = json.as_ref();
    with_json_stack(json, part, || {
        ooxml_drawingml::docx_json::deserialize(json).map_err(canonical)
    })?
}

pub(crate) fn canonical(error: serde_json::Error) -> ParseError {
    ParseError::Canonical(error.to_string())
}

#[cfg(feature = "wasm")]
pub(crate) fn js_parse_error(error: ParseError) -> wasm_bindgen::JsValue {
    if let ParseError::ResourceLimit { kind: "nestingDepth", .. } = error {
        let value = js_sys::Error::new(&error.to_string());
        let _ = js_sys::Reflect::set(&value, &"code".into(), &"nestingDepth".into());
        value.into()
    } else {
        wasm_bindgen::JsValue::from_str(&error.to_string())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ignores_escaped_quotes_and_brackets_in_strings() {
        let json = br#"["[{\"}]\\", {"value": []}]"#;
        assert_eq!(nesting_depth(json, "test").unwrap(), 3);
        assert!(decode::<serde_json::Value>(json, "test").is_ok());
    }

    #[test]
    fn refuses_before_decoding_above_the_cap() {
        let json = format!("{}null{}", "[".repeat(MAX_JSON_DEPTH + 1), "]".repeat(MAX_JSON_DEPTH + 1));
        assert!(matches!(decode::<serde_json::Value>(json, "test"),
            Err(ParseError::ResourceLimit { kind: "nestingDepth", .. })));
    }
}
