//! What the methods of this crate read as JSON, for hosts that offer them to a model as tools.

use std::sync::OnceLock;

use serde::de::DeserializeOwned;
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

use crate::{DocumentToolError, Result};

/// The steps of `dry_run` as JSON.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DryRunRequest<S> {
    pub edits: Vec<S>,
}

/// The requests for Word files: `requests` holds by method its JSON Schema (draft 2020-12) and
/// `examples`, a small one and a real one. `version` changes whenever one of them does. Has the
/// methods of this build: those that draw or look at a page come with the feature `raster`.
pub fn docx_schemas() -> &'static str {
    static HELD: OnceLock<String> = OnceLock::new();
    offered(include_str!("../schemas/docx.json"), &HELD)
}

/// As [`docx_schemas`], for Excel workbooks.
pub fn xlsx_schemas() -> &'static str {
    static HELD: OnceLock<String> = OnceLock::new();
    offered(include_str!("../schemas/xlsx.json"), &HELD)
}

/// As [`docx_schemas`], for PowerPoint presentations.
pub fn pptx_schemas() -> &'static str {
    static HELD: OnceLock<String> = OnceLock::new();
    offered(include_str!("../schemas/pptx.json"), &HELD)
}

const OF_RASTER: [&str; 4] = ["check", "renderAround", "renderLabeled", "renderChange"];

fn offered(file: &'static str, held: &'static OnceLock<String>) -> &'static str {
    if cfg!(feature = "raster") {
        return file;
    }
    held.get_or_init(|| without_raster(file))
}

fn without_raster(file: &str) -> String {
    let mut file: Value = serde_json::from_str(file).expect("the file is JSON");
    if let Some(requests) = file["requests"].as_object_mut() {
        requests.retain(|method, _| !OF_RASTER.contains(&method.as_str()));
    }
    let version = file["version"].as_str().unwrap_or_default();
    file["version"] = json!(format!("{version}-no-raster"));
    file.to_string()
}

/// Reads `value` as the request of `method` in `schemas`, one of the texts above. A refusal names
/// the place that is wrong in `details.pointer`, a JSON Pointer such as `/edits/3/target/range`.
pub fn read_request<T: DeserializeOwned>(schemas: &str, method: &str, value: Value) -> Result<T> {
    let error = match serde_json::from_value(value.clone()) {
        Ok(request) => return Ok(request),
        Err(error) => error,
    };
    let schemas: Value = serde_json::from_str(schemas).map_err(DocumentToolError::engine)?;
    let schema = &schemas["requests"][method]["schema"];
    let place = wrong(schema, schema, &value, "").unwrap_or_default();
    let at = if place.is_empty() { "" } else { " at " };
    Err(DocumentToolError {
        details: Some(json!({ "pointer": place })),
        ..DocumentToolError::new("INVALID_ARGUMENT", format!("{error}{at}{place}"))
    })
}

/// The JSON Pointer to the deepest place where `value` differs from `schema`, `None` where it does
/// not. Knows the keywords the schemas of this crate use.
fn wrong(root: &Value, schema: &Value, value: &Value, at: &str) -> Option<String> {
    let schema = held(root, schema)?;
    let here = || Some(at.to_owned());
    if schema.get("const").is_some_and(|only| only != value) {
        return here();
    }
    let names = schema.get("enum").and_then(Value::as_array);
    if names.is_some_and(|names| !names.contains(value)) {
        return here();
    }
    let is = |kind: &str| match kind {
        "null" => value.is_null(),
        "boolean" => value.is_boolean(),
        "string" => value.is_string(),
        // One without a `minimum` is signed, and ends where `i64` does.
        "integer" => value.is_i64() || value.is_u64() && schema.get("minimum").is_some(),
        "number" => value.is_number(),
        "array" => value.is_array(),
        _ => value.is_object(),
    };
    let typed = match schema.get("type") {
        Some(Value::Array(kinds)) => kinds.iter().filter_map(Value::as_str).any(is),
        Some(kind) => kind.as_str().is_some_and(is),
        None => true,
    };
    let encoded = schema.get("contentEncoding").and(value.as_str());
    let number = value.as_f64();
    let limit = |name| schema.get(name).and_then(Value::as_f64).zip(number);
    if !typed
        || encoded.is_some_and(|text| !base64(text))
        || limit("minimum").is_some_and(|(least, number)| number < least)
        || limit("maximum").is_some_and(|(most, number)| number > most)
    {
        return here();
    }
    for (keyword, one) in [("oneOf", true), ("anyOf", false)] {
        if let Some(schemas) = schema.get(keyword).and_then(Value::as_array) {
            let schemas: Vec<_> = schemas.iter().filter_map(|one| held(root, one)).collect();
            let mut own = schemas.iter().filter(|one| tagged(one, value));
            if let Some(one) = own.next() {
                return wrong(root, one, value, at);
            }
            let places = schemas.iter().map(|one| wrong(root, one, value, at));
            let places: Vec<_> = places.collect();
            let right = places.iter().filter(|place| place.is_none()).count();
            if right == 0 {
                // No kind has this name: the name is what is wrong.
                let name = schemas.iter().find_map(|one| tags(one).next());
                let name = name.filter(|(name, _)| value.get(name).is_some());
                let deepest = places.into_iter().flatten().max_by_key(String::len);
                return name
                    .map(|(name, _)| format!("{at}/{name}"))
                    .or(deepest)
                    .or_else(here);
            }
            if one && right > 1 {
                return here();
            }
        }
    }
    if let Some(object) = value.as_object() {
        let required = schema.get("required").and_then(Value::as_array);
        let mut required = required.into_iter().flatten().filter_map(Value::as_str);
        if required.any(|name| !object.contains_key(name)) {
            return here();
        }
        let others = schema.get("additionalProperties");
        return object.iter().find_map(|(name, held)| {
            let below = format!("{at}/{}", name.replace('~', "~0").replace('/', "~1"));
            let known = schema.get("properties").and_then(|known| known.get(name));
            match known.or(others) {
                Some(Value::Bool(false)) => Some(below),
                Some(schema) => wrong(root, schema, held, &below),
                None => None,
            }
        });
    }
    let items = value.as_array()?;
    let first = schema.get("prefixItems").and_then(Value::as_array);
    let count = |name| schema.get(name).and_then(Value::as_u64);
    if count("minItems").is_some_and(|least| (items.len() as u64) < least)
        || count("maxItems").is_some_and(|most| items.len() as u64 > most)
    {
        return here();
    }
    items.iter().enumerate().find_map(|(index, held)| {
        let item = first.and_then(|first| first.get(index));
        let item = item.or_else(|| schema.get("items"))?;
        wrong(root, item, held, &format!("{at}/{index}"))
    })
}

fn base64(text: &str) -> bool {
    let bytes = text.trim_end_matches('=');
    let plain = |byte: u8| byte.is_ascii_alphanumeric() || matches!(byte, b'+' | b'/');
    text.len().is_multiple_of(4) && text.len() - bytes.len() < 3 && bytes.bytes().all(plain)
}

/// `schema`, or what it refers to.
fn held<'s>(root: &'s Value, schema: &'s Value) -> Option<&'s Value> {
    match schema.get("$ref").and_then(Value::as_str) {
        Some(name) => root.pointer(name.strip_prefix('#')?),
        None => Some(schema),
    }
}

/// The fields of `schema` that tell the kinds of an object apart.
fn tags(schema: &Value) -> impl Iterator<Item = (&String, &Value)> {
    let fields = schema.get("properties").and_then(Value::as_object);
    let fields = fields.into_iter().flatten();
    fields.filter_map(|(name, held)| Some((name, held.get("const")?)))
}

fn tagged(schema: &Value, value: &Value) -> bool {
    let mut tags = tags(schema).peekable();
    tags.peek().is_some() && tags.all(|(name, only)| value.get(name) == Some(only))
}

#[cfg(all(test, feature = "raster"))]
mod tests {
    use super::*;
    use crate::{CheckRequest, CommentOptions, CompareOptions, GrepOptions, ReadFrom, ReadOptions};
    use crate::{RenderAround, RenderChange, RenderLabeled};
    use crate::{docx, pptx, xlsx};

    type Reads = fn(Value) -> Option<String>;

    fn read<T: DeserializeOwned>(value: Value) -> Option<String> {
        serde_json::from_value::<T>(value)
            .err()
            .map(|error| error.to_string())
    }

    /// Every method with its file and the type that reads its requests.
    fn methods() -> Vec<(&'static str, &'static str, Reads)> {
        let (word, excel, slides) = (docx_schemas(), xlsx_schemas(), pptx_schemas());
        vec![
            (word, "propose", read::<docx::ProposeRequest>),
            (word, "dryRun", read::<DryRunRequest<docx_edit::EditStep>>),
            (word, "accept", read::<docx::AcceptOptions>),
            (word, "verify", read::<crate::VerifyOptions>),
            (word, "comments", read::<CommentOptions>),
            (word, "outline", read::<docx::OutlineOptions>),
            (word, "overview", read::<docx::OverviewOptions>),
            (word, "list", read::<docx::ListOptions>),
            (word, "grep", read::<GrepOptions>),
            (word, "read", read::<ReadOptions>),
            (word, "readFrom", read::<ReadFrom<docx::Anchor>>),
            (word, "check", read::<CheckRequest<docx::Anchor>>),
            (word, "renderAround", read::<RenderAround<docx::Anchor>>),
            (
                word,
                "renderLabeled",
                read::<RenderLabeled<docx::LabelLevel>>,
            ),
            (
                word,
                "renderChange",
                read::<RenderChange<RenderAround<docx::Anchor>>>,
            ),
            (excel, "proposeCells", read::<xlsx::ProposeCellsRequest>),
            (
                excel,
                "dryRun",
                read::<DryRunRequest<betteroffice_xlsx::EditStep>>,
            ),
            (excel, "comments", read::<CommentOptions>),
            (excel, "compare", read::<CompareOptions>),
            (excel, "outline", read::<xlsx::OutlineOptions>),
            (excel, "list", read::<xlsx::ListOptions>),
            (excel, "grep", read::<GrepOptions>),
            (excel, "read", read::<xlsx::ReadOptions>),
            (excel, "readFrom", read::<xlsx::ReadFrom>),
            (excel, "check", read::<CheckRequest<xlsx::Anchor>>),
            (excel, "renderAround", read::<xlsx::RenderAround>),
            (excel, "renderLabeled", read::<xlsx::RenderLabeled>),
            (
                excel,
                "renderChange",
                read::<RenderChange<xlsx::RenderAround>>,
            ),
            (slides, "propose", read::<pptx::ProposeRequest>),
            (
                slides,
                "dryRun",
                read::<DryRunRequest<betteroffice_pptx::EditStep>>,
            ),
            (slides, "comments", read::<CommentOptions>),
            (slides, "addComment", read::<pptx::NewComment>),
            (slides, "compare", read::<CompareOptions>),
            (slides, "outline", read::<pptx::OutlineOptions>),
            (slides, "list", read::<pptx::ListOptions>),
            (slides, "grep", read::<GrepOptions>),
            (slides, "read", read::<ReadOptions>),
            (slides, "readFrom", read::<ReadFrom<pptx::Anchor>>),
            (slides, "check", read::<CheckRequest<pptx::Anchor>>),
            (slides, "renderAround", read::<RenderAround<pptx::Anchor>>),
            (
                slides,
                "renderLabeled",
                read::<RenderLabeled<pptx::LabelLevel>>,
            ),
            (
                slides,
                "renderChange",
                read::<RenderChange<RenderAround<pptx::Anchor>>>,
            ),
        ]
    }

    /// `value` with one place changed, each time another one or in another way, and the place.
    fn changed(value: &Value, at: &str) -> Vec<(String, Value)> {
        // serde reads the fields of an object from a list too.
        let list = (!value.is_object() && !value[0].is_object()).then(|| json!([[]]));
        let mut all: Vec<_> = [json!(null), json!(true), json!(-1), json!(1.5), json!("zz")]
            .into_iter()
            .chain([
                json!(5_000_000_000_u64),
                json!(u64::MAX),
                json!({ "zz": 0 }),
            ])
            .chain(list)
            .filter(|other| other != value)
            .map(|other| (at.to_owned(), other))
            .collect();
        match value {
            Value::Object(fields) => {
                for (name, held) in fields {
                    let mut less = fields.clone();
                    less.remove(name);
                    all.push((at.to_owned(), Value::Object(less)));
                    for (place, held) in changed(held, &format!("{at}/{name}")) {
                        let mut fields = fields.clone();
                        fields.insert(name.clone(), held);
                        all.push((place, Value::Object(fields)));
                    }
                }
                let mut more = fields.clone();
                more.insert("zz".into(), json!(1));
                all.push((format!("{at}/zz"), Value::Object(more)));
            }
            Value::Array(items) => {
                for (index, held) in items.iter().enumerate() {
                    for (place, held) in changed(held, &format!("{at}/{index}")) {
                        let mut items = items.clone();
                        items[index] = held;
                        all.push((place, Value::Array(items)));
                    }
                }
            }
            _ => {}
        }
        all
    }

    /// Values of `schema`: together they have every kind, every name and every field, and the last
    /// has only the fields it must.
    fn samples(root: &Value, schema: &Value) -> Vec<Value> {
        let schema = held(root, schema).unwrap();
        if let Some(only) = schema.get("const") {
            return vec![only.clone()];
        }
        let list = |name| schema.get(name).and_then(Value::as_array);
        if let Some(names) = list("enum") {
            return names.clone();
        }
        let kind = |name: &str| match &schema["type"] {
            Value::Array(kinds) => kinds.contains(&json!(name)),
            kind => kind == name,
        };
        let kinds = list("anyOf").or(list("oneOf")).filter(|_| !kind("object"));
        if let Some(kinds) = kinds {
            return kinds.iter().flat_map(|one| samples(root, one)).collect();
        }
        if let Some(first) = list("prefixItems") {
            let first = first.iter().map(|one| samples(root, one).swap_remove(0));
            return vec![first.collect()];
        }
        if kind("array") {
            let items = samples(root, &schema["items"]).into_iter();
            return items.map(|item| json!([item])).collect();
        }
        if !kind("object") {
            let plain = [
                ("string", json!("aaaa")),
                ("null", json!(null)),
                ("integer", json!(1)),
                ("boolean", json!(true)),
            ];
            let plain = plain.into_iter().find(|(name, _)| kind(name));
            return vec![plain.map_or(json!(1.5), |(_, value)| value)];
        }
        let Some(fields) = schema.get("properties").and_then(Value::as_object) else {
            let held = samples(root, &schema["additionalProperties"]).into_iter();
            return held.map(|held| json!({ "aaaa": held })).collect();
        };
        // Where one of two fields has to stand, the one or the other.
        let either: Vec<&str> = (list("oneOf").into_iter().flatten())
            .filter_map(|one| one["required"][0].as_str())
            .collect();
        let mut all = Vec::new();
        for without in [None].into_iter().chain(either.iter().map(Some)) {
            if without.is_none() != either.is_empty() {
                continue;
            }
            let fields = fields
                .iter()
                .filter(|(name, _)| without.is_none_or(|not| not != name));
            let fields: Vec<_> = fields
                .map(|(name, one)| (name, samples(root, one)))
                .collect();
            let first = |values: &[Value]| values.first().cloned().unwrap();
            let whole: serde_json::Map<_, _> = (fields.iter())
                .map(|(name, values)| ((*name).clone(), first(values)))
                .collect();
            all.push(Value::Object(whole.clone()));
            for (name, values) in &fields {
                for value in &values[1..] {
                    let mut other = whole.clone();
                    other.insert((*name).clone(), value.clone());
                    all.push(Value::Object(other));
                }
            }
            let mut least = whole;
            least.retain(|name, _| {
                list("required").unwrap().contains(&json!(name)) || either.contains(&name.as_str())
            });
            all.push(Value::Object(least));
        }
        all
    }

    /// `value` with each field that a reader takes by its name, where its first step has it not.
    fn with_named(value: &Value) -> Vec<(String, Value)> {
        let copied = json!({ "sheetId": "aaaa", "row": 0, "col": 0, "a1": "A1" });
        let named = [
            ("expect", json!(null)),
            ("suggest", json!(null)),
            ("copyFrom", copied),
            ("match", json!("m1")),
        ];
        let Some(step) = value["edits"][0].as_object() else {
            return Vec::new();
        };
        // Beside another short edit, which has no kind, the fields of that one are refused.
        let kind = step.contains_key("op") || step.contains_key("type");
        let new = named
            .into_iter()
            .filter(|(name, _)| !step.contains_key(*name) && (kind || *name != "match"));
        let with = new.map(|(name, held)| {
            let mut value = value.clone();
            value["edits"][0][name] = held;
            (format!("/edits/0/{name}"), value)
        });
        with.collect()
    }

    #[test]
    fn a_build_without_pictures_offers_none() {
        for schemas in [docx_schemas(), xlsx_schemas(), pptx_schemas()] {
            let all: Value = serde_json::from_str(schemas).unwrap();
            let less: Value = serde_json::from_str(&without_raster(schemas)).unwrap();
            assert_ne!(all["version"], less["version"]);
            let names = |file: &Value| -> Vec<String> {
                file["requests"]
                    .as_object()
                    .unwrap()
                    .keys()
                    .cloned()
                    .collect()
            };
            let mut kept = names(&all);
            assert!(
                OF_RASTER
                    .iter()
                    .all(|name| kept.contains(&(*name).to_owned()))
            );
            kept.retain(|name| !OF_RASTER.contains(&name.as_str()));
            assert_eq!(names(&less), kept);
        }
    }

    #[test]
    fn a_schema_takes_what_its_type_reads_and_nothing_else() {
        let (mut taken, mut refused, mut wrongs) = (0, 0, Vec::new());
        let mut loose = std::collections::BTreeSet::new();
        for schemas in [docx_schemas(), xlsx_schemas(), pptx_schemas()] {
            let file: Value = serde_json::from_str(schemas).unwrap();
            let known = methods().into_iter().filter(|one| one.0 == schemas).count();
            assert_eq!(file["requests"].as_object().unwrap().len(), known);
        }
        for (schemas, method, reads) in methods() {
            let file: Value = serde_json::from_str(schemas).unwrap();
            let request = &file["requests"][method];
            let schema = &request["schema"];
            let examples = request["examples"].as_array().unwrap();
            assert_eq!(examples.len(), 2, "{method}");
            let samples = samples(schema, schema);
            for (index, value) in examples.iter().chain(&samples).enumerate() {
                // Every change of an example, and of each short sample some, others each time.
                let all = match index < 2 || value.to_string().len() < 400 {
                    true => changed(value, ""),
                    false => Vec::new(),
                };
                let step = if index < 2 { 1 } else { all.len() / 24 + 1 };
                let some = all.into_iter().skip(index % step).step_by(step);
                let some = some.map(|(place, value)| (Some(place), value));
                let named = with_named(value).into_iter();
                let some = some.chain(named.map(|(place, value)| (Some(place), value)));
                for (place, value) in [(None, value.clone())].into_iter().chain(some) {
                    let read = reads(value.clone());
                    let found = wrong(schema, schema, &value, "");
                    let place = place.as_deref();
                    match (&read, &found) {
                        (None, None) => taken += 1,
                        // A type that reads past fields it does not know: the schema has none.
                        (None, Some(found))
                            if place.is_some_and(|place| {
                                found.strip_prefix(place).is_some_and(|rest| rest == "/zz")
                                    || found == place && place.ends_with("/zz")
                            }) =>
                        {
                            loose.insert(found.rsplit('/').nth(1).unwrap().to_owned());
                        }
                        // The pointer names the change, or the object it is missing in.
                        (Some(_), Some(found))
                            if place.is_some_and(|place| {
                                place.starts_with(found) || found.starts_with(place)
                            }) =>
                        {
                            refused += 1;
                        }
                        _ => wrongs.push(format!(
                            "{method} {place:?}: {read:?}\n  schema {found:?}\n  {value}"
                        )),
                    }
                }
            }
        }
        assert!(loose.is_superset(&["rect".to_owned()].into()), "{loose:?}");
        let first = &wrongs[..wrongs.len().min(12)];
        assert!(wrongs.is_empty(), "{}\n{}", wrongs.len(), first.join("\n"));
        assert!(
            taken > 3000 && refused > 20_000,
            "{taken} {refused} {loose:?}"
        );
    }

    #[test]
    fn a_refusal_points_at_the_field() {
        let edit = |target: Value| json!({ "op": "replaceText", "target": target, "text": "a" });
        let good = json!({ "kind": "paragraph", "story": "body", "paraId": "1A000001" });
        let mut bad = good.clone();
        bad["paraId"] = json!(7);
        let request = json!({ "author": "Ann Lee", "edits": [edit(good.clone()), edit(bad)] });
        let error = read_request::<docx::ProposeRequest>(docx_schemas(), "propose", request);
        let error = error.unwrap_err();
        assert_eq!(error.code, "INVALID_ARGUMENT");
        assert_eq!(
            error.details,
            Some(json!({ "pointer": "/edits/1/target/paraId" }))
        );
        assert!(
            error.message.ends_with(" at /edits/1/target/paraId"),
            "{}",
            error.message
        );
        let cell = json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "B2" } });
        let from = json!({ "sheetId": "sheet:0", "row": u64::MAX, "col": 0, "a1": "A1" });
        let step =
            json!({ "op": "setFormulas", "target": cell, "formulas": [["A1"]], "copyFrom": from });
        let request = json!({ "edits": [step] });
        let error = read_request::<DryRunRequest<betteroffice_xlsx::EditStep>>(
            xlsx_schemas(),
            "dryRun",
            request,
        );
        let details = error.unwrap_err().details;
        assert_eq!(details, Some(json!({ "pointer": "/edits/0/copyFrom/row" })));
        let request = json!({ "author": "Ann Lee", "edits": [{ "op": "rename", "target": good }] });
        let error = read_request::<docx::ProposeRequest>(docx_schemas(), "propose", request);
        assert_eq!(
            error.unwrap_err().details,
            Some(json!({ "pointer": "/edits/0/op" }))
        );
    }
}
