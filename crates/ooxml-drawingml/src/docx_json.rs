use serde::de::DeserializeOwned;

pub const MAX_NESTING_DEPTH: usize =
    nesting_bound(option_env!("BETTEROFFICE_DOCX_TEST_NESTING_DEPTH"));
pub const MAX_JSON_DEPTH: usize = 10 * (2 * MAX_NESTING_DEPTH) + 2 * (MAX_NESTING_DEPTH / 4) + 32;

const fn nesting_bound(value: Option<&str>) -> usize {
    match value {
        None => 64,
        Some(value) => match value.as_bytes() {
            b"64" => 64,
            b"128" => 128,
            _ => panic!("BETTEROFFICE_DOCX_TEST_NESTING_DEPTH must be 64 or 128"),
        },
    }
}

pub fn nesting_depth(json: &[u8], limit: usize) -> Option<usize> {
    let mut depth: usize = 0;
    let mut deepest = 0;
    let mut quoted = false;
    let mut escaped = false;
    for &byte in json {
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
                if depth > limit {
                    return None;
                }
                deepest = deepest.max(depth);
            }
            b']' | b'}' => depth = depth.saturating_sub(1),
            _ => {}
        }
    }
    Some(deepest)
}

pub fn deserialize<T: DeserializeOwned>(json: &[u8]) -> serde_json::Result<T> {
    let mut deserializer = serde_json::Deserializer::from_slice(json);
    deserializer.disable_recursion_limit();
    let value = T::deserialize(&mut deserializer)?;
    deserializer.end()?;
    Ok(value)
}
