use std::collections::BTreeSet;
use std::fmt::Debug;

use serde::de::DeserializeOwned;
use serde_json::{Value, json};

use super::super::s10::S10SerializeRequest;
use super::super::s11::S11SerializeRequest;
use super::super::s12::S12SerializeRequest;
use super::{FamilyRequest, read_request};

const DETERMINISM: &str = r#"{"seed":"00","now":"2000-01-01T00:00:00.000Z"}"#;

fn run() -> Value {
    json!({"type": "run", "formatting": {"bold": true, "fontSize": 11.5}, "content": [
        {"type": "text", "text": "a \"quoted\" word \\ 5e5"}, {"type": "tab"},
        {"type": "drawing", "image": image()}, {"type": "shape", "shape": shape()},
    ]})
}

fn image() -> Value {
    json!({"type": "image", "rId": "rId1", "size": {"width": 1, "height": 2.5}, "wrap": {"type": "inline"}})
}

fn shape() -> Value {
    json!({"type": "shape", "shapeType": "rect", "size": {"width": 914400, "height": 914400},
        "textBody": {"content": [paragraph()]}})
}

fn paragraph() -> Value {
    json!({"type": "paragraph", "paraId": "5E5568A8", "formatting": {"alignment": "center"},
        "content": [{"type": "run", "content": [{"type": "text", "text": "word"}]}]})
}

fn table() -> Value {
    json!({"type": "table", "columnWidths": [100, 200.5], "rows": [{"type": "tableRow", "cells": [
        {"type": "tableCell", "content": [paragraph()]}, {"type": "tableCell", "content": [paragraph()]},
    ]}]})
}

fn story() -> Value {
    json!({"type": "header", "hdrFtrType": "default", "content": [paragraph(), table()]})
}

fn note() -> Value {
    json!({"type": "footnote", "id": 2, "noteType": "normal", "content": [paragraph()]})
}

fn comment() -> Value {
    json!({"id": 0, "author": "A", "content": [paragraph()], "status": "active"})
}

/// A request of every family: its step, its family and its fields but the determinism.
fn requests() -> Vec<(u8, &'static str, Vec<(&'static str, Value)>)> {
    let sdt = |kind: &str, content: Value| json!({"type": kind, "properties": {"sdtType": "richText"}, "content": [content]});
    let section = json!({"pageWidth": 12240, "marginTop": 1440, "columnSpace": 720});
    let border = json!({"style": "single", "color": {"rgb": "9BBB59"}, "size": 4});
    let comments = || vec![("comments", json!([comment()]))];
    vec![
        (
            10,
            "border",
            vec![("border", border), ("side", json!("top"))],
        ),
        (
            10,
            "conditionalFormat",
            vec![("style", json!({"firstRow": true, "oddHBand": false}))],
        ),
        (10, "tableGrid", vec![("table", table())]),
        (10, "section", vec![("properties", section.clone())]),
        (
            10,
            "numbering",
            vec![("numbering", json!({"abstractNums": [], "nums": []}))],
        ),
        (
            10,
            "watermark",
            vec![(
                "watermark",
                json!({"kind": "text", "text": "DRAFT", "font": "Arial", "color": "C0C0C0", "semitransparent": true, "layout": "diagonal"}),
            )],
        ),
        (11, "run", vec![("run", run())]),
        (11, "drawing", vec![("image", image())]),
        (11, "shape", vec![("shape", shape())]),
        (11, "paragraph", vec![("paragraph", paragraph())]),
        (11, "table", vec![("table", table())]),
        (11, "inlineSdt", vec![("sdt", sdt("inlineSdt", run()))]),
        (11, "blockSdt", vec![("sdt", sdt("blockSdt", table()))]),
        (
            12,
            "document",
            vec![(
                "body",
                json!({"content": [paragraph()], "finalSectionProperties": section}),
            )],
        ),
        (12, "headerFooter", vec![("story", story())]),
        (12, "footnotes", vec![("notes", json!([note()]))]),
        (12, "endnotes", vec![("notes", json!([note()]))]),
        (12, "comments", comments()),
        (12, "commentsExtended", comments()),
        (12, "commentsIds", comments()),
        (12, "commentsExtensible", comments()),
    ]
}

fn outcome<T: Debug>(read: Result<T, String>) -> Result<String, String> {
    read.map(|request| format!("{request:?}"))
}

/// What `json` gives by its step, and what it gives by the derived `tag`.
fn both(step: u8, json: &str) -> [Result<String, String>; 2] {
    fn pair<T: FamilyRequest + DeserializeOwned + Debug>(
        json: &str,
    ) -> [Result<String, String>; 2] {
        let derived = serde_json::from_str::<T>(json).map_err(|error| error.to_string());
        [outcome(read_request::<T>(json)), outcome(derived)]
    }
    match step {
        10 => pair::<S10SerializeRequest>(json),
        11 => pair::<S11SerializeRequest>(json),
        _ => pair::<S12SerializeRequest>(json),
    }
}

/// `json` with its family behind the other fields, if it is a whole object that begins with it.
fn family_last(json: &str) -> Option<String> {
    let fields = json.strip_prefix('{')?.strip_suffix('}')?;
    let (family, fields) = fields.split_once(',')?;
    family
        .starts_with("\"family\"")
        .then(|| format!(" \n{{ {fields} , {family} }}\t "))
}

/// Holds every request, changed by `change`, against serde's own reader, with the family in front and
/// behind. Gives back what was refused.
fn same(change: impl Fn(&str, &[(&str, String)]) -> String) -> BTreeSet<String> {
    let mut refused = BTreeSet::new();
    for (step, family, fields) in requests() {
        let fields = fields
            .into_iter()
            .map(|(name, value)| (name, value.to_string()));
        let fields: Vec<_> = fields
            .chain([("determinism", DETERMINISM.to_owned())])
            .collect();
        let json = change(family, &fields);
        for json in family_last(&json).into_iter().chain([json]) {
            refused.extend(held(step, &json).err());
        }
    }
    refused
}

/// What `json` gives, by both readers alike.
fn held(step: u8, json: &str) -> Result<String, String> {
    let [read, derived] = both(step, json);
    assert_eq!(read, derived, "{json}");
    read
}

fn object(family: &str, fields: &[(&str, String)]) -> String {
    let fields: String = fields
        .iter()
        .map(|(name, value)| format!(",\"{name}\":{value}"))
        .collect();
    format!("{{\"family\":\"{family}\"{fields}}}")
}

/// Every request with `fault` as its first content, which `text` finds in the refusal.
fn refused(fault: impl Fn(&str, &[(&str, String)]) -> String, text: &str) {
    let refused = same(fault);
    assert!(!refused.is_empty(), "nothing was refused");
    let other: Vec<_> = refused
        .iter()
        .filter(|error| !error.contains(text))
        .collect();
    assert!(other.is_empty(), "refused for something else: {other:?}");
}

/// `json` with `field` in front of the fields of the content of the request.
fn inside(json: &str, field: &str) -> String {
    let (head, tail) = json
        .split_once(":{")
        .or_else(|| json.split_once(":[{"))
        .unwrap();
    let open = &json[head.len()..json.len() - tail.len()];
    format!("{head}{open}{field},{tail}")
}

#[test]
fn every_family_is_read_as_the_derived_tag_reads_it() {
    assert_eq!(same(object), BTreeSet::new());
}

#[test]
fn a_field_that_may_be_left_out_is_read_as_none() {
    for (json, left_out) in [
        (
            r#"{"family":"border","side":"top","determinism":D}"#,
            "border: None",
        ),
        (
            r#"{"family":"conditionalFormat","determinism":D}"#,
            "style: None",
        ),
        (
            r#"{"family":"section","determinism":D}"#,
            "properties: None",
        ),
    ] {
        let json = json.replace('D', DETERMINISM);
        for json in family_last(&json).into_iter().chain([json]) {
            assert!(held(10, &json).unwrap().contains(left_out));
        }
    }
}

#[test]
fn a_family_is_named_once_and_may_be_escaped() {
    let twice = |family: &str, fields: &[(&str, String)]| {
        object(
            family,
            &[fields, &[("family", format!("\"{family}\""))]].concat(),
        )
    };
    refused(twice, "duplicate field `family` at line ");
    let twice_behind = |family: &str, fields: &[(&str, String)]| {
        let named = ("family", format!("\"{family}\""));
        let json = object(family, &[fields, &[named.clone(), named]].concat());
        format!("{{{}", json.split_once(',').unwrap().1)
    };
    refused(twice_behind, "duplicate field `family` at line ");
    let escaped = |family: &str, fields: &[(&str, String)]| {
        object(family, fields).replacen("family", "\\u0066amily", 1)
    };
    assert_eq!(same(escaped), BTreeSet::new());
    let escaped_last = |family: &str, fields: &[(&str, String)]| {
        let json = family_last(&object(family, fields)).unwrap();
        json.replace("\"family\"", "\"\\u0066amily\"")
    };
    assert_eq!(same(escaped_last), BTreeSet::new());
}

#[test]
fn a_space_that_json_does_not_know_is_refused() {
    let json = |family: &str, fields: &[(&str, String)]| {
        format!("\u{a0}{}", family_last(&object(family, fields)).unwrap())
    };
    refused(json, "expected value at line 1 column 1");
}

#[test]
fn a_request_may_be_a_list_of_its_fields_in_order() {
    let list = |family: &str, fields: &[(&str, String)]| {
        let mut values: Vec<_> = fields.iter().map(|(_, value)| value.as_str()).collect();
        values.rotate_right(1);
        format!("[\"{family}\",{}]", values.join(","))
    };
    assert_eq!(same(list), BTreeSet::new());
}

#[test]
fn a_missing_field_is_named() {
    let at_the_top =
        |family: &str, fields: &[(&str, String)]| object(family, &fields[..fields.len() - 1]);
    refused(at_the_top, "missing field `determinism`");
    for (step, json, name) in [
        (
            11,
            r#"{"family":"run","run":{"type":"run"},"determinism":D}"#,
            "content",
        ),
        (
            11,
            r#"{"family":"run","run":{"type":"run","content":[{"type":"text"}]},"determinism":D}"#,
            "text",
        ),
        (
            11,
            r#"{"family":"table","table":{"type":"table"},"determinism":D}"#,
            "rows",
        ),
        (
            10,
            r#"{"family":"border","border":{"size":4},"side":"top","determinism":D}"#,
            "style",
        ),
        (
            12,
            r#"{"family":"document","body":{},"determinism":D}"#,
            "content",
        ),
    ] {
        let json = json.replace('D', DETERMINISM);
        for json in family_last(&json).into_iter().chain([json]) {
            assert_eq!(held(step, &json), Err(format!("missing field `{name}`")));
        }
    }
}

#[test]
fn a_field_named_twice_is_refused() {
    let at_the_top = |family: &str, fields: &[(&str, String)]| {
        let last = fields.last().unwrap().clone();
        object(family, &[fields, &[last]].concat())
    };
    refused(at_the_top, "duplicate field `determinism`");
    for (step, json, name) in [
        (
            11,
            r#"{"family":"run","run":{"type":"run","type":"run","content":[]},"determinism":D}"#,
            "type",
        ),
        (
            11,
            r#"{"family":"run","run":{"type":"run","content":[{"type":"text","text":"a","text":"b"}]},"determinism":D}"#,
            "text",
        ),
        (
            11,
            r#"{"family":"paragraph","paragraph":{"type":"paragraph","formatting":{"keepNext":true,"keepNext":false},"content":[]},"determinism":D}"#,
            "keepNext",
        ),
        (
            10,
            r#"{"family":"section","properties":{"marginTop":1,"marginTop":2},"determinism":D}"#,
            "marginTop",
        ),
        (
            12,
            r#"{"family":"document","body":{"content":[],"content":[]},"determinism":D}"#,
            "content",
        ),
    ] {
        let json = json.replace('D', DETERMINISM);
        for json in family_last(&json).into_iter().chain([json]) {
            assert_eq!(held(step, &json), Err(format!("duplicate field `{name}`")));
        }
    }
}

#[test]
fn the_last_of_two_fields_counts_where_a_save_reads_it_so() {
    for (step, json) in [
        (
            11,
            r#"{"family":"paragraph","paragraph":{"type":"paragraph","content":[{"type":"run","content":[],"content":[{"type":"text","text":"a"}]}]},"determinism":D}"#,
        ),
        (
            11,
            r#"{"family":"table","table":{"type":"table","rows":[{"type":"tableRow","cells":[{"type":"tableCell","content":[{"type":"paragraph","paraId":"1","paraId":"2","content":[]}]}]}]},"determinism":D}"#,
        ),
        (
            12,
            r#"{"family":"document","body":{"content":[{"type":"paragraph","paraId":"1","paraId":"2","content":[]}]},"determinism":D}"#,
        ),
    ] {
        let json = json.replace('D', DETERMINISM);
        for json in family_last(&json).into_iter().chain([json]) {
            assert!(held(step, &json).is_ok());
        }
    }
}

#[test]
fn an_unknown_field_is_refused_at_the_top_and_skipped_inside() {
    let at_the_top = |family: &str, fields: &[(&str, String)]| {
        object(family, &[fields, &[("zzz", "1".to_owned())]].concat())
    };
    refused(at_the_top, "unknown field `zzz`, expected ");
    for value in ["[1]", "1e2", r#""\u00e9""#] {
        let within = |family: &str, fields: &[(&str, String)]| {
            inside(&object(family, fields), &format!("\"zzz\":{value}"))
        };
        assert_eq!(same(within), BTreeSet::new());
    }
}

#[test]
fn a_fault_in_an_unknown_field_is_refused() {
    let half = r#""\ud800""#.to_owned();
    let deep = format!("{}{}", "[".repeat(130), "]".repeat(130));
    for (value, error) in [
        ("1e999".to_owned(), "number out of range at line "),
        ("9".repeat(400), "number out of range at line "),
        (half, "hex escape at line "),
        (deep, "recursion limit exceeded at line "),
    ] {
        let within = |family: &str, fields: &[(&str, String)]| {
            inside(&object(family, fields), &format!("\"zzz\":{value}"))
        };
        refused(within, error);
    }
}

#[test]
fn a_value_of_the_wrong_kind_is_refused() {
    let number = |family: &str, fields: &[(&str, String)]| {
        let mut fields = fields.to_vec();
        fields[0].1 = "5".to_owned();
        object(family, &fields)
    };
    refused(number, "invalid type: integer `5`, expected ");
}

#[test]
fn a_request_without_a_known_family_is_refused_where_it_names_it() {
    refused(
        |_, fields| object("nope", fields),
        "unknown variant `nope`, expected one of ",
    );
    refused(
        |_, fields| object("", fields).replacen("\"family\":\"\",", "", 1),
        "missing field `family` at line 1 column ",
    );
    refused(
        |_, fields| object("", fields).replacen("\"\"", "null", 1),
        "expected variant identifier at line ",
    );
    refused(|_, _| "7".to_owned(), "expected internally tagged enum S1");
}

#[test]
fn a_request_that_is_no_json_is_refused_where_it_breaks_off() {
    let cut = |family: &str, fields: &[(&str, String)]| {
        let json = object(family, fields);
        json[..json.len() - 9].to_owned()
    };
    refused(cut, "EOF while parsing ");
    let cut_behind = |left: usize| {
        move |family: &str, fields: &[(&str, String)]| {
            let json = family_last(&object(family, fields)).unwrap();
            json[..json.len() - left].to_owned()
        }
    };
    refused(cut_behind(9), "EOF while parsing ");
    refused(cut_behind(70), "EOF while parsing ");
    let behind = |family: &str, fields: &[(&str, String)]| object(family, fields) + "x";
    refused(behind, "trailing characters at line 1 column ");
    let behind_the_family = |family: &str, fields: &[(&str, String)]| {
        family_last(&object(family, fields)).unwrap() + "x"
    };
    refused(behind_the_family, "trailing characters at line 2 column ");
}

#[test]
fn a_fault_comes_before_what_stands_behind_the_request() {
    let json =
        r#"{"family":"run","run":{"type":"run"},"determinism":D}}"#.replace('D', DETERMINISM);
    assert_eq!(held(11, &json), Err("missing field `content`".to_owned()));
}

#[test]
fn a_request_nested_too_deep_is_refused() {
    let nested = |depth: usize| {
        let open =
            r#"{"type":"blockSdt","properties":{"sdtType":"richText"},"content":["#.repeat(depth);
        let json = format!(
            r#"{{"family":"document","body":{{"content":[{open}{}]}},"determinism":{DETERMINISM}}}"#,
            "]}".repeat(depth)
        );
        held(12, &json)
    };
    assert!(nested(60).is_ok());
    assert!(
        nested(65)
            .unwrap_err()
            .starts_with("recursion limit exceeded at line 1 column ")
    );
}

/// The derived `tag` takes a number for the name of a type, and passes over a doubled field that no
/// type knows. Both are refused here.
#[test]
fn a_number_for_a_type_and_a_doubled_unknown_field_are_refused() {
    for (json, error) in [
        (
            r#"{"family":"run","run":{"type":"run","content":[{"type":1}]},"determinism":D}"#,
            "invalid type: integer `1`, expected variant identifier",
        ),
        (
            r#"{"family":"run","run":{"type":"run","zzz":1,"zzz":2,"content":[]},"determinism":D}"#,
            "duplicate field `zzz`",
        ),
    ] {
        let [read, derived] = both(11, &json.replace('D', DETERMINISM));
        assert!(derived.is_ok(), "{derived:?}");
        assert_eq!(read, Err(error.to_owned()));
    }
}
