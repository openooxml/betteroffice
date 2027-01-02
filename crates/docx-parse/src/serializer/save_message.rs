//! A save request as the page sends it, a Hyperfly message. The Rust types are the source of its
//! schema; `the_page_has_the_schema_and_the_limits` writes what TypeScript loads.

use hyperfly_core::typed::{Typed, TypedCodec};
use hyperfly_core::{ErrorCode, INT_MAX, Limits};

use super::s13::{BodySourceOrdinals, S13SaveRequest, SaveWire};
use crate::nesting::{MAX_NESTING_DEPTH, json_depth_bound, limit};
use crate::xml::ParseError;

#[derive(Typed)]
#[serde(rename_all = "camelCase")]
struct SaveMessage {
    request: S13SaveRequest,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    ordinals: Option<BodySourceOrdinals>,
    /// How the document was opened; see [`crate::xml::read_fields_in_changes`].
    #[serde(default)]
    fields_in_changes: bool,
}

include!("save_message/fingerprint.rs");

/// As high as both ends can count: a picture travels as text, and JSON had no limit either.
fn limits(max_depth: u32) -> Limits {
    let most = INT_MAX as u64;
    let mut limits = Limits::default();
    limits.max_depth = max_depth;
    limits.max_items = most;
    limits.max_byte_length = most;
    limits.max_amplification = most;
    limits.max_total_items = most;
    limits.max_total_bytes = most;
    limits.max_byte_amplification = most;
    limits
}

/// How deep a message may nest: as JSON for a file of `depth`, or enough for a model with
/// [`MAX_NESTING_DEPTH`] tables inside each other, which are six values each.
fn depth_bound(depth: usize) -> u32 {
    json_depth_bound(depth).max(6 * MAX_NESTING_DEPTH + 64) as u32
}

pub(super) fn read(message: &[u8], depth: usize) -> Result<SaveWire, ParseError> {
    TypedCodec::<SaveMessage>::with_fingerprint(FINGERPRINT, limits(depth_bound(depth)))
        .decode(message)
        .map(|message| SaveWire(message.request, message.ordinals, message.fields_in_changes))
        .map_err(|error| match error.code() {
            ErrorCode::Depth => limit("nestingDepth", "DOCX model"),
            _ => ParseError::Canonical(error.to_string()),
        })
}

#[cfg(test)]
mod tests {
    use hyperfly_core::{Plan, fingerprint_of, serialize_artifact, serialize_node};

    use super::*;

    /// `WRITE_SAVE_MESSAGE=1` writes both files anew.
    #[test]
    fn the_page_has_the_schema_and_the_limits() {
        let node = TypedCodec::<SaveMessage>::schema();
        let mut ir = String::new();
        serialize_node(&node, &mut ir);
        let fingerprint = fingerprint_of(&serialize_artifact(&node, Plan::Pooled, None));
        let hex: String = fingerprint.iter().map(|b| format!("{b:02x}")).collect();
        // the page leaves the depth to the engine, whose error names the limit
        let most = limits(1 << 16);
        let limits = format!(
            r#"{{"maxDepth":{},"maxItems":{},"maxByteLength":{},"maxAmplification":{},"maxTotalItems":{},"maxTotalBytes":{},"maxByteAmplification":{}}}"#,
            most.max_depth,
            most.max_items,
            most.max_byte_length,
            most.max_amplification,
            most.max_total_items,
            most.max_total_bytes,
            most.max_byte_amplification,
        );
        let root = env!("CARGO_MANIFEST_DIR");
        for (path, text) in [
            (
                format!("{root}/src/serializer/save_message/fingerprint.rs"),
                format!("const FINGERPRINT: [u8; 16] = {fingerprint:?};\n"),
            ),
            (
                format!("{root}/../../packages/docx/src/docx/saveMessage.json"),
                format!(
                    "{{\"schema\":{{\"ir\":{ir},\"fingerprint\":\"{hex}\"}},\"limits\":{limits}}}\n"
                ),
            ),
        ] {
            if std::env::var_os("WRITE_SAVE_MESSAGE").is_some() {
                std::fs::write(&path, &text).unwrap();
            }
            assert!(
                std::fs::read_to_string(&path).is_ok_and(|now| now == text),
                "{path} is stale"
            );
        }
    }
}
