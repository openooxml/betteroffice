use std::collections::HashMap;

use serde_json::Value;
use yrs::Any;

pub(crate) fn visit(content: &Any, visitor: &mut impl FnMut(&HashMap<String, Any>)) {
    let Any::Array(children) = content else {
        return;
    };
    for child in children.iter() {
        let Any::Map(child) = child else { continue };
        visitor(child);
        if let Some(Any::Map(payload)) = child.get("payload")
            && let Some(content) = payload.get("content")
        {
            visit(content, visitor);
        }
    }
}

/// The words of a field's `displayText`, or one U+FFFC if it shows none.
pub(crate) fn field_words(display: Option<&Any>) -> &str {
    match display {
        Some(Any::String(words)) if !words.trim().is_empty() => words,
        _ => "\u{FFFC}",
    }
}

/// The words of a node of a field's result, as the field's model holds them. Of what is nested
/// in it, hidden runs are left out, as the field itself leaves them out.
pub(crate) fn node_words(node: &Value, nested: bool, words: &mut String) {
    match node["type"].as_str() {
        Some("run") if !nested || node["formatting"]["hidden"] != true => {
            for item in node["content"].as_array().into_iter().flatten() {
                match item["type"].as_str() {
                    Some("text") => words.push_str(item["text"].as_str().unwrap_or_default()),
                    Some("tab") => words.push('\t'),
                    Some("break") => words.push('\n'),
                    _ => {}
                }
            }
        }
        Some("complexField" | "simpleField" | "hyperlink" | "inlineSdt") => {
            let keys = ["fieldResult", "structuredChildren", "children", "content"];
            let inner = std::iter::once(&node["structuredResult"]["inline"])
                .chain(keys.map(|key| &node[key]))
                .find_map(Value::as_array);
            for node in inner.into_iter().flatten() {
                node_words(node, true, words);
            }
        }
        _ => {}
    }
}

fn append_text(child: &HashMap<String, Any>, text: &mut String) {
    match child.get("kind").and_then(|value| match value {
        Any::String(value) => Some(value.as_ref()),
        _ => None,
    }) {
        Some("text") => {
            if let Some(Any::String(value)) = child.get("text") {
                text.push_str(value);
            }
        }
        Some("tab") => text.push('\t'),
        Some("break") => text.push('\n'),
        Some("sdt") => {}
        Some("field") => {
            let display = match child.get("payload") {
                Some(Any::Map(payload)) => payload.get("displayText"),
                _ => None,
            };
            text.push_str(field_words(display));
        }
        _ => text.push('\u{FFFC}'),
    }
}

pub(crate) fn revision_text(content: &Any, id: &str, key: &str, inherited: bool) -> String {
    let Any::Array(children) = content else {
        return String::new();
    };
    let mut text = String::new();
    for child in children.iter() {
        let Any::Map(child) = child else { continue };
        let matched = inherited
            || matches!(child.get("attrs"), Some(Any::Map(attrs))
            if attrs.get(key).is_some_and(|value| match value {
                Any::Array(changes) => changes.iter().any(|value| crate::queries::revision_parts(value).is_some_and(|(revision, ..)| revision == id)),
                value => crate::queries::revision_parts(value).is_some_and(|(revision, ..)| revision == id),
            }));
        if let Some(Any::Map(payload)) = child.get("payload")
            && let Some(content) = payload.get("content")
        {
            text.push_str(&revision_text(content, id, key, matched));
        } else if matched {
            append_text(child, &mut text);
        }
    }
    text
}
