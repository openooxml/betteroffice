use hyperfly_core::typed::{Typed, from_value_with_depth};
use serde::Deserialize;
use serde::de::DeserializeOwned;

use crate::ParseError;
use crate::nesting::{json_depth_bound, limit, with_nesting_stack};

const SERDE_JSON_RECURSION_LIMIT: usize = 128;

/// Reads a value of the model from JSON text.
#[doc(hidden)]
pub fn read_model<T: Typed>(json: &str) -> serde_json::Result<T> {
    read_model_tree(&serde_json::from_str(json)?)
}

/// Reads a value of the model from a JSON tree.
#[doc(hidden)]
pub fn read_model_tree<T: Typed>(tree: &serde_json::Value) -> serde_json::Result<T> {
    from_value_with_depth(tree, 1 << 16).map_err(serde::de::Error::custom)
}

/// Reads a part of the model inside a value that serde reads.
#[doc(hidden)]
pub fn by_message<'de, D: serde::Deserializer<'de>, T: Typed>(
    deserializer: D,
) -> Result<T, D::Error> {
    let tree = serde_json::Value::deserialize(deserializer)?;
    read_model_tree(&tree).map_err(serde::de::Error::custom)
}

/// A list of pairs for a message, which has no form for a list of two types: a record of `$0`, `$1`.
macro_rules! pairs {
    ($list:ident of $pair:ident ($a:ty, $b:ty)) => {
        #[doc(hidden)]
        #[derive(Clone, hyperfly_core::typed::Typed)]
        pub struct $pair {
            #[serde(rename = "$0")]
            first: $a,
            #[serde(rename = "$1")]
            second: $b,
        }

        #[doc(hidden)]
        #[derive(Clone, hyperfly_core::typed::Typed)]
        pub struct $list(Vec<$pair>);

        impl From<Vec<($a, $b)>> for $list {
            fn from(pairs: Vec<($a, $b)>) -> Self {
                let pair = |(first, second)| $pair { first, second };
                Self(pairs.into_iter().map(pair).collect())
            }
        }

        impl From<$list> for Vec<($a, $b)> {
            fn from(pairs: $list) -> Self {
                let pair = |pair: $pair| (pair.first, pair.second);
                pairs.0.into_iter().map(pair).collect()
            }
        }
    };
}
pub(crate) use pairs;

/// A list that holds one kind of node. In a message its nodes have their `type` from here, as those
/// of a mixed list have it from their union.
macro_rules! only {
    ($list:ident, $one:ident, $node:ident) => {
        #[doc(hidden)]
        #[derive(Clone, hyperfly_core::typed::Typed)]
        pub struct $list(Vec<$one>);

        #[doc(hidden)]
        #[derive(Clone, hyperfly_core::typed::Typed)]
        #[serde(tag = "type", rename_all = "camelCase")]
        pub enum $one {
            $node($node),
        }

        impl From<Vec<$node>> for $list {
            fn from(nodes: Vec<$node>) -> Self {
                Self(nodes.into_iter().map($one::$node).collect())
            }
        }

        impl From<$list> for Vec<$node> {
            fn from($list(nodes): $list) -> Self {
                nodes.into_iter().map(|$one::$node(node)| node).collect()
            }
        }
    };
}
pub(crate) use only;

/// [`reparse_scanned_model`] for a value of the model.
#[doc(hidden)]
pub fn reparse_scanned_typed<T: Typed>(json: &str, scanned_depth: usize) -> Result<T, ParseError> {
    let tree = reparse_scanned_model::<serde_json::Value>(json, scanned_depth)?;
    with_nesting_stack(scanned_depth, || read_model_tree(&tree))
        .map_err(|error| ParseError::Canonical(error.to_string()))
}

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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_node_in_a_list_of_one_kind_names_its_type() {
        let comment = |paragraph: &str| {
            let json = format!(
                r#"{{"id":1,"author":"","date":null,"content":[{paragraph}],"status":""}}"#
            );
            let typed = read_model::<crate::comments::Comment>(&json);
            let serde = serde_json::from_str::<crate::comments::Comment>(&json);
            assert_eq!(typed.is_ok(), serde.is_ok(), "{json}");
            typed
                .ok()
                .map(|comment| comment.content[0].node_type.clone())
        };
        let named = comment(r#"{"type":"paragraph","content":[]}"#);
        assert_eq!(named.as_deref(), Some("paragraph"));
        assert_eq!(comment(r#"{"content":[]}"#), None);
        assert_eq!(comment(r#"{"type":"table","rows":[]}"#), None);
    }

    #[test]
    fn an_unknown_field_is_refused_where_serde_refuses_it() {
        use crate::paragraph_patch::{DonorV1, SlotV1};
        use crate::serializer::FieldOrigins;
        use crate::serializer::paragraph_ids::S13ParagraphId;

        fn refused<T: Typed + DeserializeOwned>(json: &str) -> bool {
            let refused = read_model::<T>(json).is_err();
            assert_eq!(refused, serde_json::from_str::<T>(json).is_err(), "{json}");
            refused
        }

        let id = r#"{"part":"word/document.xml","ordinal":1,"paraId":"00000001""#;
        assert!(!refused::<S13ParagraphId>(&format!("{id}}}")));
        assert!(refused::<S13ParagraphId>(&format!(r#"{id},"extra":0}}"#)));
        assert!(refused::<SlotV1>(
            r#"{"state":"present","value":5.0,"extra":1}"#
        ));
        refused::<SlotV1>(r#"{"state":"missing","extra":5.0}"#);
        for (fields, no) in [
            ("[1,0,2],[3,1,2]", false),
            ("[1,0]", true),
            ("[1,0,2,3]", true),
        ] {
            let origins = format!(r#"{{"part":"word/document.xml","fields":[{fields}]}}"#);
            assert_eq!(refused::<FieldOrigins>(&origins), no, "{origins}");
        }
        refused::<DonorV1>(r#"{"kind":"pilcrow","extra":1}"#);
        for kind in [r#""kind":"alpha","value":1"#, r#""kind":"comp""#] {
            let color = format!(r#"{{"rgb":"FF0000","transforms":[{{{kind},"extra":2}}]}}"#);
            refused::<ooxml_drawingml::ColorValue>(&color);
        }
    }
    #[test]
    fn a_node_reads_the_same_behind_any_number_of_strings() {
        let nodes = [
            r#"{"type":"run","content":[{"type":"text","text":"last"}]}"#,
            r#"{"type":"insertion","info":{"id":1,"author":"Ada"},"content":[]}"#,
            r#"{"type":"commentRangeStart","id":1}"#,
            r#"{"type":"hyperlink","href":"https://example.com","children":[]}"#,
        ];
        for (count, node) in (0..=64).flat_map(|count| nodes.map(|node| (count, node))) {
            let words: String = (0..count)
                .map(|at| {
                    format!(r#"{{"type":"run","content":[{{"type":"text","text":"word {at}"}}]}},"#)
                })
                .collect();
            let json = format!(
                r#"{{"content":[{{"type":"paragraph","content":[{words}{node}]}},{{"type":"paragraph","content":[]}}]}}"#
            );
            let typed = read_model::<crate::DocumentBody>(&json).unwrap();
            let serde = serde_json::from_str::<crate::DocumentBody>(&json).unwrap();
            assert_eq!(typed, serde, "behind {count} strings: {node}");
        }
    }
}
