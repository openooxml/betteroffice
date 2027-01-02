use crate::ShareResponse;
use crate::json::Reader;

pub(super) fn parse(text: &str) -> Result<ShareResponse, String> {
    let mut reader = Reader::new(text.as_bytes());
    let mut id = None;
    let mut url = None;
    let sequence = match reader.peek() {
        Some(b'{') => false,
        Some(b'[') => true,
        _ => return Err(wrong_type(&mut reader, "struct ShareResponse")),
    };
    reader.entries(|reader, key| {
        let field = match key.as_deref() {
            Some("id") => &mut id,
            Some("url") => &mut url,
            Some(_) => {
                reader.colon()?;
                return skip(reader);
            }
            None if id.is_none() => &mut id,
            None if url.is_none() => &mut url,
            None => return Err(reader.unexpected("trailing characters")),
        };
        if let Some(key) = key {
            if field.is_some() {
                return Err(reader.error(&format!("duplicate field `{key}`")));
            }
            reader.colon()?;
        }
        if reader.peek() != Some(b'"') {
            return Err(wrong_type(reader, "a string"));
        }
        *field = Some(reader.string()?);
        if sequence && url.is_some() && !matches!(reader.peek(), Some(b',' | b']') | None) {
            return Err(reader.unexpected("trailing characters"));
        }
        Ok(())
    })?;
    let missing = |field: &str, count: usize| {
        if sequence {
            reader.error(&format!(
                "invalid length {count}, expected struct ShareResponse with 2 elements"
            ))
        } else {
            reader.error(&format!("missing field `{field}`"))
        }
    };
    let id = id.ok_or_else(|| missing("id", 0))?;
    let url = url.ok_or_else(|| missing("url", 1))?;
    reader.finish()?;
    Ok(ShareResponse { id, url })
}

fn wrong_type(reader: &mut Reader<'_>, expected: &str) -> String {
    let found = match reader.peek() {
        Some(b'{') => "map".into(),
        Some(b'[') => "sequence".into(),
        Some(b'"') => match reader.string() {
            Ok(value) => format!("string {value:?}"),
            Err(error) => return error,
        },
        _ => match reader.literal() {
            Err(error) => return error,
            Ok("null") => "null".into(),
            Ok(word @ ("true" | "false")) => format!("boolean `{word}`"),
            Ok(n) if n != "-0" && (n.parse::<u64>().is_ok() || n.parse::<i64>().is_ok()) => {
                format!("integer `{n}`")
            }
            Ok(n) => match n.parse::<f64>() {
                Ok(value) if value.is_finite() => {
                    let mut number = format!("{value:?}");
                    if let Some((_, exponent)) = number.split_once('e')
                        && !exponent.starts_with('-')
                    {
                        number.insert(number.len() - exponent.len(), '+');
                    }
                    format!("floating point `{number}`")
                }
                _ => return reader.error("number out of range"),
            },
        },
    };
    reader.error(&format!("invalid type: {found}, expected {expected}"))
}

fn skip(reader: &mut Reader<'_>) -> Result<(), String> {
    let mut stack = Vec::new();
    loop {
        match reader.peek() {
            Some(b'{' | b'[') => stack.push(reader.open()),
            Some(b'"') => drop(reader.quoted(true)?),
            _ => {
                reader.literal()?;
            }
        }
        while let Some(container) = stack.last_mut() {
            if reader.next_entry(container, true)? {
                break;
            }
            stack.pop();
        }
        if stack.is_empty() {
            return Ok(());
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn upload_answers_and_diagnostics_match() {
        for text in [
            r#"{"url":"u","id":"i","extra":[{"id":"other"},1e9999]}"#,
            r#"{"\u0069d":"\ud83d\udc1d","url":"https:\/\/example.org\/אב"}"#,
            r#"["i","u"]"#,
            r#"{"id":"i","url":"\ud800"}"#,
            r#"{"id":"i","url":false}"#,
            r#"{"id":null,"url":"u"}"#,
            r#"{"id":42}"#,
            r#"{"id":1e21}"#,
            r#"{"id":"ok","url":"ok","extra":"\ud800"}"#,
            r#"{"id":"ok","url":"ok","extra":[1,]}"#,
            r#"{"id":"ok","url":"ok","extra":{"x":"\uZ000"}}"#,
            r#"{"id":"ok","#,
            r#"["i","u"x]"#,
            r#"{"id":"i","id":"i","url":"u"}"#,
            r#"{"id":"i"}"#,
            r#"{"url":"u"}"#,
            r#"{"id":"i","url":"u"} true"#,
            r#"{"id":"i","url":"u",}"#,
            r#"{"id":}"#,
            r#"["i"]"#,
            "[]",
            "{}",
            "null",
            "invalid",
            "",
        ] {
            let old = serde_json::from_str::<ShareResponse>(text).map_err(|e| e.to_string());
            assert_eq!(parse(text), old, "{text}");
        }
    }
}
