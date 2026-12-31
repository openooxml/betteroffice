//! Answers as JSON with the keys of every object in order, as a map of values would write them.

use std::borrow::Cow;
use std::ops::Range;

use serde::Serialize;

/// `value` as JSON with sorted keys.
pub(crate) fn sorted_json(value: &impl Serialize) -> serde_json::Result<String> {
    serde_json::to_string(value).map(|text| sorted(&text))
}

/// [`sorted_json`] of an answer, tagged with `ok` in place of one of its own.
pub(crate) fn tagged_json(value: &impl Serialize, ok: bool) -> serde_json::Result<String> {
    let mut text = serde_json::to_string(value)?;
    if text.starts_with('{') {
        let comma = if text == "{}" { "" } else { "," };
        text.pop();
        text.push_str(&format!(r#"{comma}"ok":{ok}}}"#));
    }
    Ok(sorted(&text))
}

fn sorted(text: &str) -> String {
    let mut out = Vec::with_capacity(text.len());
    copy_value(text.as_bytes(), 0, &mut out);
    String::from_utf8(out).expect("whole tokens of a text")
}

/// Copies the value that begins at `at`, objects with their keys sorted, and returns where it ends.
/// `text` is what serde_json writes, without a space between its tokens.
fn copy_value(text: &[u8], mut at: usize, out: &mut Vec<u8>) -> usize {
    match text[at] {
        b'{' => copy_object(text, at, out),
        b'[' => {
            out.push(b'[');
            at += 1;
            while text[at] != b']' {
                if text[at] == b',' {
                    out.push(b',');
                    at += 1;
                }
                at = copy_value(text, at, out);
            }
            out.push(b']');
            at + 1
        }
        b'"' => {
            let end = string_end(text, at);
            out.extend_from_slice(&text[at..end]);
            end
        }
        _ => {
            let rest = text[at..].iter();
            let end = rest.take_while(|byte| !b",]}".contains(byte)).count() + at;
            out.extend_from_slice(&text[at..end]);
            end
        }
    }
}

fn copy_object(text: &[u8], mut at: usize, out: &mut Vec<u8>) -> usize {
    out.push(b'{');
    let body = out.len();
    let mut fields: Vec<(Cow<'_, [u8]>, Range<usize>)> = Vec::new();
    at += 1;
    while text[at] != b'}' {
        if text[at] == b',' {
            out.push(b',');
            at += 1;
        }
        let (start, end) = (out.len(), string_end(text, at));
        let name = key(&text[at..end]);
        out.extend_from_slice(&text[at..=end]);
        at = copy_value(text, end + 1, out);
        fields.push((name, start..out.len()));
    }
    if !fields.is_sorted_by(|left, right| left.0 < right.0) {
        fields.sort_by(|left, right| left.0.cmp(&right.0));
        let copied = out.split_off(body);
        for (index, (name, field)) in fields.iter().enumerate() {
            // of a key written twice the last counts
            if fields.get(index + 1).is_some_and(|next| next.0 == *name) {
                continue;
            }
            if out.len() > body {
                out.push(b',');
            }
            out.extend_from_slice(&copied[field.start - body..field.end - body]);
        }
    }
    out.push(b'}');
    at + 1
}

/// The bytes a quoted key stands for.
fn key(quoted: &[u8]) -> Cow<'_, [u8]> {
    if quoted.contains(&b'\\')
        && let Ok(name) = serde_json::from_slice::<String>(quoted)
    {
        return Cow::Owned(name.into_bytes());
    }
    Cow::Borrowed(&quoted[1..quoted.len() - 1])
}

/// Just past the closing quote of the string that begins at `at`.
fn string_end(text: &[u8], mut at: usize) -> usize {
    at += 1;
    while text[at] != b'"' {
        at += if text[at] == b'\\' { 2 } else { 1 };
    }
    at + 1
}

#[cfg(test)]
mod tests {
    use serde_json::{Map, Value, json};

    use super::*;

    /// `value` as JSON with the keys of its objects from last to first.
    fn backwards(value: &Value) -> String {
        match value {
            Value::Object(fields) => {
                let fields: Vec<String> = fields
                    .iter()
                    .rev()
                    .map(|(name, value)| {
                        format!("{}:{}", Value::from(name.as_str()), backwards(value))
                    })
                    .collect();
                format!("{{{}}}", fields.join(","))
            }
            Value::Array(items) => {
                let items: Vec<String> = items.iter().map(backwards).collect();
                format!("[{}]", items.join(","))
            }
            value => value.to_string(),
        }
    }

    #[test]
    fn a_text_is_sorted_as_a_map_of_values_writes_it() {
        let mut state = 0x9e37_79b9_7f4a_7c15u64;
        let mut random = |below: u64| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            (state >> 16) % below
        };
        let names = [
            "", "a", "ab", "a b", "a!", "a\"b", "a\\", "\n", "\u{1}", "é", "😂", "z{", "z}", "[,]:",
        ];
        fn value(depth: u32, names: &[&str], random: &mut impl FnMut(u64) -> u64) -> Value {
            let count = random(5);
            match random(if depth == 0 { 6 } else { 9 }) {
                0 => json!(names[random(names.len() as u64) as usize]),
                1 => json!(f64::from_bits(random(1 << 48) << 15)),
                2 => json!(random(1 << 40) as i64 - (1 << 39)),
                3 => json!(random(2) == 0),
                4 => json!(null),
                5 => json!(0.1 * random(100) as f64),
                6 => (0..count)
                    .map(|_| value(depth - 1, names, random))
                    .collect(),
                _ => {
                    let mut fields = Map::new();
                    for _ in 0..count {
                        let name = names[random(names.len() as u64) as usize];
                        fields.insert(name.to_owned(), value(depth - 1, names, random));
                    }
                    Value::Object(fields)
                }
            }
        }
        for _ in 0..20_000 {
            let value = value(4, &names, &mut random);
            let text = value.to_string();
            assert_eq!(sorted(&backwards(&value)), text);
            assert_eq!(sorted(&text), text);
        }
    }

    #[test]
    fn an_answer_is_tagged_in_order() {
        let tagged = |value: Value| tagged_json(&value, true).unwrap();
        assert_eq!(
            tagged(json!({"a": 1, "z": 2})),
            r#"{"a":1,"ok":true,"z":2}"#
        );
        assert_eq!(tagged(json!({})), r#"{"ok":true}"#);
        assert_eq!(tagged(json!(null)), "null");
        assert_eq!(
            tagged_json(&json!({"p": []}), false).unwrap(),
            r#"{"ok":false,"p":[]}"#
        );
    }

    /// A struct flattened into another can write a field a second time.
    #[test]
    fn of_a_key_written_twice_the_last_counts() {
        assert_eq!(sorted(r#"{"b":1,"a":2,"a":3}"#), r#"{"a":3,"b":1}"#);
        assert_eq!(
            sorted(r#"{"a":[1],"a":{"d":1,"c":2}}"#),
            r#"{"a":{"c":2,"d":1}}"#
        );
        assert_eq!(
            tagged_json(&json!({"a": 1, "ok": false}), true).unwrap(),
            r#"{"a":1,"ok":true}"#
        );
    }
}
