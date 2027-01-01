#![cfg(feature = "raster")]

#[path = "schemas/ask.rs"]
mod ask;
#[path = "schemas/source.rs"]
mod source;

use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

use ask::{Asked, names_in, names_of, refusal};
use betteroffice_agents::{
    CheckRequest, CommentOptions, CompareOptions, DryRunRequest, GrepOptions, ReadFrom,
    ReadOptions, RenderAround, RenderChange, RenderLabeled, VerifyOptions, docx, docx_schemas,
    pptx, pptx_schemas, xlsx, xlsx_schemas,
};
use serde::Serialize;
use serde_json::{Map, Value, json};
use source::{methods, sources};

type Requests = Vec<(&'static str, Value)>;

type Beside = &'static [(
    &'static str,
    &'static [&'static str],
    &'static [&'static str],
)];

const STEP: Beside = &[("op", &[], &["expect", "suggest"])];
const CELL_STEP: Beside = &[
    ("op", &[], &["expect"]),
    ("op", &["setCellInputs", "setFormulas"], &["copyFrom"]),
];

macro_rules! ask {
    ($kind:ty) => {
        Asked::new(&refusal::<$kind>)
    };
}

/// The steps that a proposal takes, and beside them the edits that name their text.
fn with_short_edits<const N: usize>(mut schema: Value, edits: [Asked<'_>; N]) -> Value {
    let steps = &mut schema["properties"]["edits"]["items"]["oneOf"];
    let steps = steps.as_array_mut().unwrap();
    steps.extend(edits.map(|edit| edit.schema()));
    schema
}

fn docx_requests() -> Requests {
    let text = [(
        "takes exactly one of \"text\"",
        ["text", "runs"],
        json!("a"),
    )];
    fn steps<'a>(mut asked: Asked<'a>, text: &'a [(&'a str, [&'a str; 2], Value)]) -> Value {
        asked.beside = STEP;
        asked.either = text;
        asked.schema()
    }
    vec![
        (
            "propose",
            with_short_edits(
                steps(ask!(docx::ProposeRequest), &text),
                [
                    ask!(docx::MatchEdit),
                    ask!(docx::ExactTextEdit),
                    ask!(docx::ParagraphTextEdit),
                ],
            ),
        ),
        (
            "dryRun",
            steps(ask!(DryRunRequest<docx_edit::EditStep>), &text),
        ),
        ("accept", ask!(docx::AcceptOptions).schema()),
        ("verify", ask!(VerifyOptions).schema()),
        ("comments", ask!(CommentOptions).schema()),
        ("outline", ask!(docx::OutlineOptions).schema()),
        ("overview", ask!(docx::OverviewOptions).schema()),
        ("list", ask!(docx::ListOptions).schema()),
        ("grep", ask!(GrepOptions).schema()),
        ("read", ask!(ReadOptions).schema()),
        ("readFrom", ask!(ReadFrom<docx::Anchor>).schema()),
        ("check", ask!(CheckRequest<docx::Anchor>).schema()),
        ("renderAround", ask!(RenderAround<docx::Anchor>).schema()),
        (
            "renderLabeled",
            ask!(RenderLabeled<docx::LabelLevel>).schema(),
        ),
        (
            "renderChange",
            ask!(RenderChange<RenderAround<docx::Anchor>>).schema(),
        ),
    ]
}

fn xlsx_requests() -> Requests {
    let mut steps = ask!(DryRunRequest<betteroffice_xlsx::EditStep>);
    steps.beside = CELL_STEP;
    // `value` of a cell value and `pattern` of a number format stand in kinds of their own.
    let mut loose = names_of::<xlsx_model::DifferentialFormat>();
    loose.extend(["value", "pattern"].map(str::to_owned));
    steps.loose = &loose;
    vec![
        ("proposeCells", ask!(xlsx::ProposeCellsRequest).schema()),
        ("dryRun", steps.schema()),
        ("comments", ask!(CommentOptions).schema()),
        ("compare", ask!(CompareOptions).schema()),
        ("outline", ask!(xlsx::OutlineOptions).schema()),
        ("list", ask!(xlsx::ListOptions).schema()),
        ("grep", ask!(GrepOptions).schema()),
        ("read", ask!(xlsx::ReadOptions).schema()),
        ("readFrom", ask!(xlsx::ReadFrom).schema()),
        ("check", ask!(CheckRequest<xlsx::Anchor>).schema()),
        ("renderAround", ask!(xlsx::RenderAround).schema()),
        ("renderLabeled", ask!(xlsx::RenderLabeled).schema()),
        (
            "renderChange",
            ask!(RenderChange<xlsx::RenderAround>).schema(),
        ),
    ]
}

fn pptx_requests() -> Requests {
    let loose = [
        names_of::<pptx_edit::ShapeRect>(),
        names_of::<pptx_edit::ShapeDraft>(),
        names_of::<pptx_edit::PresetShapeDraft>(),
        names_of::<pptx_edit::PictureDraft>(),
        names_of::<pptx_edit::TextStyle>(),
        names_of::<pptx_edit::TextStylePatch>(),
        names_of::<pptx_edit::ShapeStroke>(),
        names_of::<ooxml_drawingml::ShapeOutline>(),
        names_of::<ooxml_drawingml::ShapeFill>(),
        names_of::<ooxml_drawingml::GradientFill>(),
        names_of::<ooxml_drawingml::GradientStop>(),
        names_of::<ooxml_drawingml::PatternFill>(),
        names_of::<ooxml_drawingml::ColorValue>(),
        names_of::<ooxml_drawingml::LineEnd>(),
        names_in(pptx_parse::Bullet::AutoNumber {
            scheme: String::new(),
            start_at: 2,
            restart: true,
        }),
        // Of a change of a colour and of a sign before a paragraph.
        vec!["value".to_owned()],
    ]
    .concat();
    let (mut proposals, mut steps) = (
        ask!(pptx::ProposeRequest),
        ask!(DryRunRequest<betteroffice_pptx::EditStep>),
    );
    (proposals.loose, steps.loose) = (&loose, &loose);
    vec![
        (
            "propose",
            with_short_edits(proposals.schema(), [ask!(pptx::MatchEdit)]),
        ),
        ("dryRun", steps.schema()),
        ("comments", ask!(CommentOptions).schema()),
        ("addComment", ask!(pptx::NewComment).schema()),
        ("compare", ask!(CompareOptions).schema()),
        ("outline", ask!(pptx::OutlineOptions).schema()),
        ("list", ask!(pptx::ListOptions).schema()),
        ("grep", ask!(GrepOptions).schema()),
        ("read", ask!(ReadOptions).schema()),
        ("readFrom", ask!(ReadFrom<pptx::Anchor>).schema()),
        ("check", ask!(CheckRequest<pptx::Anchor>).schema()),
        ("renderAround", ask!(RenderAround<pptx::Anchor>).schema()),
        (
            "renderLabeled",
            ask!(RenderLabeled<pptx::LabelLevel>).schema(),
        ),
        (
            "renderChange",
            ask!(RenderChange<RenderAround<pptx::Anchor>>).schema(),
        ),
    ]
}

/// The fields of `schema` that take anything.
fn open(schema: &Value, found: &mut BTreeSet<String>) {
    for (name, held) in schema
        .get("properties")
        .and_then(Value::as_object)
        .into_iter()
        .flatten()
    {
        if *held == json!({}) || held.get("additionalProperties") == Some(&json!({})) {
            found.insert(name.clone());
        }
        open(held, found);
    }
    for keyword in ["items", "additionalProperties"] {
        schema
            .get(keyword)
            .into_iter()
            .for_each(|held| open(held, found));
    }
    for keyword in ["oneOf", "anyOf", "prefixItems"] {
        let held = schema.get(keyword).and_then(Value::as_array);
        held.into_iter()
            .flatten()
            .for_each(|held| open(held, found));
    }
}

/// Writes the parts of `schema` that stand in it more than once as `$defs`, named after the field
/// that holds them first.
fn shared(schema: Value) -> Value {
    fn count(name: &str, schema: &Value, seen: &mut BTreeMap<String, (usize, String)>) {
        // A field can be called `type` too.
        let kind = schema.get("type").is_some_and(|kind| !kind.is_object());
        let large = kind || schema.get("oneOf").is_some_and(Value::is_array);
        let text = schema.to_string();
        if large && text.len() > 160 {
            let entry = seen.entry(text).or_insert((0, name.to_owned()));
            entry.0 += 1;
            if entry.0 > 1 {
                return;
            }
        }
        match schema {
            Value::Object(fields) => {
                for (field, held) in fields {
                    let field = match field.as_str() {
                        "items" | "oneOf" | "anyOf" | "properties" => name,
                        field => field,
                    };
                    count(field, held, seen);
                }
            }
            Value::Array(items) => items.iter().for_each(|held| count(name, held, seen)),
            _ => {}
        }
    }
    fn put(schema: &Value, names: &BTreeMap<String, String>, whole: bool) -> Value {
        if !whole && let Some(name) = names.get(&schema.to_string()) {
            return json!({ "$ref": format!("#/$defs/{name}") });
        }
        match schema {
            Value::Object(fields) => {
                let fields = fields.iter();
                Value::Object(
                    fields
                        .map(|(name, held)| (name.clone(), put(held, names, false)))
                        .collect(),
                )
            }
            Value::Array(items) => items.iter().map(|held| put(held, names, false)).collect(),
            other => other.clone(),
        }
    }
    let mut seen = BTreeMap::new();
    count("request", &schema, &mut seen);
    let mut used: BTreeMap<String, usize> = BTreeMap::new();
    let mut names = BTreeMap::new();
    for (text, (times, name)) in seen {
        if times > 1 {
            let number = used.entry(name.clone()).or_default();
            *number += 1;
            let name = if *number == 1 {
                name
            } else {
                format!("{name}{number}")
            };
            names.insert(text, name);
        }
    }
    let mut result = put(&schema, &names, true);
    let defs: Map<_, _> = (names.iter())
        .map(|(text, name)| {
            let schema = serde_json::from_str(text).unwrap();
            (name.clone(), put(&schema, &names, true))
        })
        .collect();
    if !defs.is_empty() {
        result["$defs"] = Value::Object(defs);
    }
    result
}

fn examples() -> Value {
    serde_json::from_str(include_str!("../schemas/examples.json")).unwrap()
}

/// The file of `format` as it has to be.
fn file(format: &str, requests: Requests) -> String {
    let mut examples = examples();
    let held = requests.into_iter().map(|(method, schema)| {
        let examples = examples[format][method].take();
        let entry = json!({ "schema": shared(schema), "examples": examples });
        (method.to_owned(), entry)
    });
    let requests = Value::Object(held.collect());
    // FNV-1a: equal requests have an equal version, on every machine
    let version = requests
        .to_string()
        .bytes()
        .fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
            (hash ^ u64::from(byte)).wrapping_mul(0x100_0000_01b3)
        });
    let file = json!({ "version": format!("{version:016x}"), "requests": requests });
    let mut text = Vec::new();
    let one = serde_json::ser::PrettyFormatter::with_indent(b" ");
    let mut writer = serde_json::Serializer::with_formatter(&mut text, one);
    file.serialize(&mut writer).unwrap();
    String::from_utf8(text).unwrap() + "\n"
}

/// A field that a reader takes by its name stands in no list of serde's.
#[test]
fn no_reader_takes_another_field_by_its_name() {
    let crates = Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap();
    let mut taken = BTreeSet::new();
    for entry in std::fs::read_dir(crates).unwrap() {
        let folder = entry.unwrap().path().join("src");
        for text in folder
            .is_dir()
            .then(|| sources(&folder, true))
            .into_iter()
            .flatten()
        {
            for reader in text.split("fn deserialize<").skip(1) {
                let reader = reader.split("\n    }\n").next().unwrap();
                for call in [".remove(\"", ".get(\"", ".contains_key(\""] {
                    let names = reader.split(call).skip(1);
                    taken.extend(names.map(|rest| rest.split('"').next().unwrap().to_owned()));
                }
            }
        }
    }
    // A new one goes into the constants above and into `with_named` in src/schema.rs.
    assert!(
        taken
            .iter()
            .eq(["copyFrom", "expect", "match", "op", "suggest", "type"]),
        "{taken:?}"
    );
}

#[test]
fn the_schemas_say_what_the_requests_read() {
    let update = std::env::var_os("UPDATE_SCHEMAS").is_some();
    // What stands in these is up to the document: Word marks and section properties.
    let of_word: &[&str] = &["clear", "marks", "properties", "set"];
    for (format, requests, shipped, free) in [
        ("docx", docx_requests(), docx_schemas(), of_word),
        ("xlsx", xlsx_requests(), xlsx_schemas(), &[]),
        ("pptx", pptx_requests(), pptx_schemas(), &[]),
    ] {
        let listed: BTreeSet<String> = requests
            .iter()
            .map(|(name, _)| (*name).to_owned())
            .collect();
        assert_eq!(listed, methods(format, true));
        let mut found = BTreeSet::new();
        requests
            .iter()
            .for_each(|(_, schema)| open(schema, &mut found));
        assert!(
            found.iter().eq(free),
            "{format} takes anything in {found:?}"
        );
        let file = file(format, requests);
        if update {
            let path = format!("{}/schemas/{format}.json", env!("CARGO_MANIFEST_DIR"));
            std::fs::write(path, file).unwrap();
        } else {
            let how = "UPDATE_SCHEMAS=1 cargo test -p betteroffice-agents --test schemas";
            assert!(
                file == shipped.replace("\r\n", "\n"),
                "schemas/{format}.json is not up to date: {how}"
            );
        }
    }
}
