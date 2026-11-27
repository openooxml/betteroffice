use serde::de::DeserializeOwned;

#[cfg(feature = "wasm")]
use crate::ParseError;

/// Decodes engine output on the stack selected by the package scan.
#[doc(hidden)]
pub fn reparse_scanned_model<T: DeserializeOwned>(json: &str) -> serde_json::Result<T> {
    let mut deserializer = serde_json::Deserializer::from_str(json);
    deserializer.disable_recursion_limit();
    let value = T::deserialize(&mut deserializer)?;
    deserializer.end()?;
    Ok(value)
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
