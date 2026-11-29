use serde::de::DeserializeOwned;

use crate::ParseError;
use crate::nesting::{json_depth_bound, limit, with_nesting_stack};

const SERDE_JSON_RECURSION_LIMIT: usize = 128;

/// Reads JSON using the nesting depth measured in its source package.
#[doc(hidden)]
pub fn reparse_scanned_model<T: DeserializeOwned>(
    json: &str,
    scanned_depth: usize,
) -> Result<T, ParseError> {
    let bound = json_depth_bound(scanned_depth);
    let canonical = |error: serde_json::Error| ParseError::Canonical(error.to_string());
    if bound < SERDE_JSON_RECURSION_LIMIT {
        return serde_json::from_str(json).map_err(canonical);
    }

    let mut depth = 0usize;
    let mut quoted = false;
    let mut escaped = false;
    for byte in json.bytes() {
        if quoted {
            if escaped {
                escaped = false;
            } else if byte == b'\\' {
                escaped = true;
            } else if byte == b'"' {
                quoted = false;
            }
            continue;
        }
        match byte {
            b'"' => quoted = true,
            b'[' | b'{' => {
                depth += 1;
                if depth > bound {
                    return Err(limit("nestingDepth", "DOCX model JSON"));
                }
            }
            b']' | b'}' => depth = depth.saturating_sub(1),
            _ => {}
        }
    }

    with_nesting_stack(scanned_depth, || {
        let mut deserializer = serde_json::Deserializer::from_str(json);
        deserializer.disable_recursion_limit();
        let value = T::deserialize(&mut deserializer).map_err(canonical)?;
        deserializer.end().map_err(canonical)?;
        Ok(value)
    })
}

#[cfg(feature = "wasm")]
pub(crate) fn js_parse_error(error: ParseError) -> wasm_bindgen::JsValue {
    if let ParseError::ResourceLimit {
        kind: "nestingDepth",
        ..
    } = error
    {
        let value = js_sys::Error::new(&error.to_string());
        let _ = js_sys::Reflect::set(&value, &"code".into(), &"nestingDepth".into());
        value.into()
    } else {
        wasm_bindgen::JsValue::from_str(&error.to_string())
    }
}
