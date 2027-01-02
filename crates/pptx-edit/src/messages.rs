//! What every message between the engine and the browser package has in common. A message is a
//! Hyperfly envelope; the Rust types are the source of its schema.

use std::marker::PhantomData;

use hyperfly_core::Limits;
use hyperfly_core::typed::{Encode, Typed, TypedCodec};

use crate::engine::EngineError;

/// A kind of message: its name in the files its schema is written to, and that schema's
/// fingerprint.
pub struct Message<T> {
    name: &'static str,
    fingerprint: [u8; 16],
    value: PhantomData<fn() -> T>,
}

impl<T> Message<T> {
    pub const fn new(name: &'static str, fingerprint: [u8; 16]) -> Self {
        Self {
            name,
            fingerprint,
            value: PhantomData,
        }
    }
}

impl<T: Encode> Message<T> {
    pub fn write(&self, value: &T) -> Result<Vec<u8>, EngineError> {
        TypedCodec::with_fingerprint(self.fingerprint, limits())
            .encode(value)
            .map_err(|error| EngineError::message(error.to_string()))
    }

    /// The Rust constant and the member of the JSON file that stand for this message. The member is
    /// text, so a page that starts builds nothing of a schema it may never need. A test beside the
    /// types keeps both files current.
    pub fn schema(&self) -> (String, String) {
        let mut ir = String::new();
        hyperfly_core::serialize_node(&TypedCodec::<T>::schema(), &mut ir);
        let codec = TypedCodec::<T>::new(limits()).expect("the schema is valid");
        let fingerprint = codec.fingerprint();
        let hex: String = fingerprint.iter().map(|b| format!("{b:02x}")).collect();
        let name = self.name;
        (
            format!(
                "pub const {}: [u8; 16] = {fingerprint:?};\n",
                name.to_uppercase()
            ),
            format!(
                r#""{name}":{}"#,
                serde_json::Value::from(format!(r#"{{"ir":{ir},"fingerprint":"{hex}"}}"#))
            ),
        )
    }

    /// Whether the fingerprint is that of the type.
    pub fn is_current(&self) -> bool {
        TypedCodec::<T>::with_fingerprint(self.fingerprint, limits())
            .check()
            .is_ok()
    }
}

impl<T: Typed> Message<T> {
    pub fn read(&self, message: &[u8]) -> Result<T, EngineError> {
        TypedCodec::with_fingerprint(self.fingerprint, limits())
            .decode(message)
            .map_err(|error| EngineError::message(error.to_string()))
    }
}

/// Both ends are ours, so a message holds as much as its length can carry, and a text may repeat
/// as often as a deck repeats it. TypeScript reads the same limits from `messageLimits.json`.
fn limits() -> Limits {
    let mut limits = Limits::default();
    let unbounded = 1 << 52;
    limits.max_items = unbounded;
    limits.max_total_items = unbounded;
    limits.max_byte_length = unbounded;
    limits.max_total_bytes = unbounded;
    limits.max_byte_amplification = 1 << 20;
    // A slide nests groups as deep as its XML may go, 256, and each is two levels of a message.
    limits.max_depth = 1024;
    limits
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `WRITE_PPTX_MESSAGES=1` writes the file anew.
    #[test]
    fn limits_are_those_of_typescript() {
        let limits = limits();
        let text = [
            ("maxByteAmplification", limits.max_byte_amplification),
            ("maxByteLength", limits.max_byte_length),
            ("maxDepth", u64::from(limits.max_depth)),
            ("maxItems", limits.max_items),
            ("maxTotalBytes", limits.max_total_bytes),
            ("maxTotalItems", limits.max_total_items),
        ]
        .map(|(name, limit)| format!("\"{name}\":{limit}"))
        .join(",");
        let text = format!("{{{text}}}\n");
        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../packages/pptx/src/wasm/messageLimits.json"
        );
        if std::env::var_os("WRITE_PPTX_MESSAGES").is_some() {
            std::fs::write(path, &text).unwrap();
        }
        assert!(
            std::fs::read_to_string(path).is_ok_and(|now| now == text),
            "{path} is stale"
        );
    }

    #[test]
    fn a_message_holds_groups_as_deep_as_xml_nests_them() {
        #[derive(Debug, Default, PartialEq, Typed)]
        struct Group {
            children: Vec<Group>,
        }
        let mut slide = Group::default();
        for _ in 0..256 {
            slide = Group {
                children: vec![slide],
            };
        }
        let groups = Message::<Group>::new("groups", [7; 16]);
        assert_eq!(groups.read(&groups.write(&slide).unwrap()).unwrap(), slide);
    }

    #[test]
    fn a_message_is_read_by_its_own_fingerprint_alone() {
        let message = Message::new("texts", [7; 16]);
        let value = vec![Some("slide:1".to_owned()), None];
        let written = message.write(&value).unwrap();
        assert_eq!(message.read(&written).unwrap(), value);
        assert!(!message.is_current());
        let other = Message::<Vec<Option<String>>>::new("texts", [8; 16]);
        let error = other.read(&written).unwrap_err();
        assert!(error.message.contains("does not match"), "{error}");
    }
}
