use std::collections::HashMap;

use serde_json::Value;
use yrs::Any;

use super::{InlineKind, source};
use crate::bridge::any_bool;
use crate::read_types::payload_str;

fn checkbox(checked: bool) -> InlineKind {
    let value = if checked { "☒" } else { "☐" };
    InlineKind::Text {
        text: value.to_owned(),
        display_text: Some(value.to_owned()),
    }
}

fn blank_run(run: &Value) -> bool {
    run["type"] == "run"
        && run["content"].as_array().is_some_and(|items| {
            items.iter().all(|item| {
                item["type"] == "text"
                    && item["text"]
                        .as_str()
                        .is_some_and(|text| text.trim().is_empty())
            })
        })
}

pub(super) fn field(kind: &str, data: &Value, nodes: &[Value]) -> Option<InlineKind> {
    if !matches!(kind, "FORMCHECKBOX" | "FORMDROPDOWN")
        || docx_parse::StructuredFieldContent::value_spans_paragraphs(data.get("structuredResult"))
        || !nodes.iter().all(blank_run)
    {
        return None;
    }
    let xml = source::parse_fragment(data.get("rawFormDataXml")?.as_str()?)?;
    let form = xml.root().filter(|root| root.matches_name("w", "ffData"))?;
    if kind == "FORMCHECKBOX" {
        let control = form.child("w", "checkBox")?;
        let checked = control
            .child("w", "checked")
            .or_else(|| control.child("w", "default"))
            .is_some_and(|value| value.parse_boolean("w"));
        return Some(checkbox(checked));
    }
    let list = form.child("w", "ddList")?;
    let selection = list
        .child("w", "result")
        .or_else(|| list.child("w", "default"));
    let index = match selection {
        Some(index) => index.attribute(Some("w"), "val")?.trim().parse().ok()?,
        None => 0,
    };
    let entry = list.children_named("w", "listEntry").nth(index)?;
    let value = entry.attribute(Some("w"), "val")?;
    (!value.is_empty()).then(|| InlineKind::Text {
        text: value.to_owned(),
        display_text: None,
    })
}

pub(super) fn control(payload: &HashMap<String, Any>) -> Option<InlineKind> {
    if payload_str(payload.get("sdtType")) != Some("checkbox") {
        return None;
    }
    let authored = match payload.get("value") {
        Some(Any::Map(value)) if payload_str(value.get("kind")) == Some("checkbox") => {
            value.get("checked").and_then(any_bool)
        }
        _ => None,
    };
    Some(checkbox(
        authored
            .or_else(|| payload.get("checked").and_then(any_bool))
            .unwrap_or(false),
    ))
}
