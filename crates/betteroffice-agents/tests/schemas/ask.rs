//! Asks a type what JSON it reads: serde names the fields, the variants and what it expected.

use std::collections::BTreeSet;

use serde::de::value::Error;
use serde::de::{DeserializeOwned, Error as _, Visitor};
use serde::{Deserializer, Serialize, forward_to_deserialize_any};
use serde_json::{Map, Value, json};

const MARK: &str = "\u{1}";
const DEEPEST: usize = 14;

pub struct Asked<'a> {
    read: &'a dyn Fn(Value) -> Option<String>,
    /// Fields a hand-written reader takes off before serde sees the rest: the field that marks
    /// such an object, its values where not all have them, and their names.
    pub beside: &'a [(&'a str, &'a [&'a str], &'a [&'a str])],
    /// The words of a hand-written reader that takes exactly one of two fields, those fields, and
    /// a value for the first.
    pub either: &'a [(&'a str, [&'a str; 2], Value)],
    /// The fields of all types that read past fields they do not know, so that serde does not
    /// name theirs. A type that is missing here fails the test.
    pub loose: &'a [String],
}

struct Names;

impl<'de> Deserializer<'de> for Names {
    type Error = Error;

    fn deserialize_any<V: Visitor<'de>>(self, _: V) -> Result<V::Value, Error> {
        Err(Error::custom(""))
    }

    fn deserialize_struct<V: Visitor<'de>>(
        self,
        _: &str,
        fields: &[&str],
        _: V,
    ) -> Result<V::Value, Error> {
        Err(Error::custom(fields.join(" ")))
    }

    forward_to_deserialize_any! {
        bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf option
        unit unit_struct newtype_struct seq tuple tuple_struct map enum identifier ignored_any
    }
}

/// The fields of `T`.
pub fn names_of<T: DeserializeOwned>() -> Vec<String> {
    let names = T::deserialize(Names).err().unwrap().to_string();
    assert!(!names.is_empty());
    names.split(' ').map(str::to_owned).collect()
}

/// The fields `whole` is written with. For a kind of an enum: a value names all its fields, so a
/// new one does not compile where it is built.
pub fn names_in(whole: impl Serialize) -> Vec<String> {
    let whole = serde_json::to_value(whole).unwrap();
    whole.as_object().unwrap().keys().cloned().collect()
}

pub fn refusal<T: DeserializeOwned>(value: Value) -> Option<String> {
    serde_json::from_value::<T>(value)
        .err()
        .map(|e| e.to_string())
}

type Put<'p> = &'p dyn Fn(Value) -> Value;

fn quoted(text: &str) -> Vec<String> {
    let expected = text.split_once("expected ").map_or("", |(_, rest)| rest);
    let names = expected.split('`').skip(1).step_by(2);
    names.map(str::to_owned).collect()
}

/// The fields of an object that refuses an unknown one.
fn named(text: &str) -> Option<Vec<String>> {
    if text.starts_with("unknown field") {
        return Some(quoted(text));
    }
    // So serde refuses it beside a kind and its content.
    let (_, both) = text
        .strip_prefix("invalid value: string ")?
        .split_once("expected \"")?;
    let names = both.strip_suffix('"')?.split("\" or \"");
    Some(names.map(str::to_owned).collect())
}

fn missing(message: &Option<String>) -> Option<&str> {
    let rest = message.as_deref()?.strip_prefix("missing field `")?;
    rest.strip_suffix('`')
}

fn with(object: &Map<String, Value>, name: &str, value: Value) -> Value {
    let mut object = object.clone();
    object.insert(name.to_owned(), value);
    Value::Object(object)
}

impl<'a> Asked<'a> {
    pub fn new(read: &'a dyn Fn(Value) -> Option<String>) -> Self {
        Self {
            read,
            beside: &[],
            either: &[],
            loose: &[],
        }
    }

    pub fn schema(&self) -> Value {
        self.node(&|value| value, 0)
    }

    fn ask(&self, put: Put, value: Value) -> Option<String> {
        (self.read)(put(value))
    }

    /// Whether the type of `value` is refused here. A missing field elsewhere is no refusal, nor
    /// is a pair that is still too short.
    fn refused(&self, put: Put, value: Value) -> bool {
        let message = self.ask(put, value);
        message.is_some_and(|message| {
            message.starts_with("invalid type: ")
                || message.starts_with("invalid value: ")
                || message.starts_with("invalid length 0,")
                || message.contains("must be an object")
                || self.either_of(&Some(message)).is_some()
        })
    }

    fn node(&self, put: Put, depth: usize) -> Value {
        if depth > DEEPEST {
            return json!({});
        }
        let kinds = [
            Value::Null,
            json!(true),
            json!(MARK),
            json!(1),
            json!([]),
            json!({}),
        ];
        let [null, boolean, string, number, array, object] =
            kinds.map(|kind| !self.refused(put, kind));
        if null && boolean && string && number && array && object {
            return json!({});
        }
        let either =
            |(_, [one, _], held): &(_, [&str; 2], Value)| !self.refused(put, json!({ *one: held }));
        let object =
            object || !self.refused(put, json!({ MARK: 0 })) || self.either.iter().any(either);
        let object = object.then(|| self.object(put, depth)).flatten();
        let mut any = Vec::new();
        if boolean {
            any.push(json!({ "type": "boolean" }));
        }
        if string {
            any.push(self.string(put));
        }
        if number {
            any.push(self.number(put));
        }
        // serde reads the fields of an object from a list too, which is no form to offer
        if object.is_none() && (array || self.is_tuple(put)) {
            any.push(self.array(put, depth));
        }
        any.extend(object);
        assert!(null || !any.is_empty(), "{}", put(json!(MARK)));
        match (any.len(), null) {
            (1, false) => any.remove(0),
            (1, true) => nullable(any.remove(0)),
            (_, null) => {
                if null {
                    any.push(json!({ "type": "null" }));
                }
                json!({ "anyOf": any })
            }
        }
    }

    fn string(&self, put: Put) -> Value {
        match self.ask(put, json!(MARK)) {
            Some(message) if message.starts_with("unknown variant") => {
                // A kind that needs more than its name is no name to offer.
                let mut names = quoted(&message);
                let answers: Vec<_> = names
                    .iter()
                    .map(|name| self.ask(put, json!(name)))
                    .collect();
                let often = |one: &_| answers.iter().filter(|other| *other == one).count();
                let usual = answers
                    .iter()
                    .max_by_key(|one| often(one))
                    .cloned()
                    .unwrap();
                names.retain(|name| self.ask(put, json!(name)) == usual);
                json!({ "type": "string", "enum": names })
            }
            // Reads any text of four letters, but not of two: the bytes of a picture.
            _ if self.ask(put, json!("aaaa")) != self.ask(put, json!("zz")) => {
                json!({ "type": "string", "contentEncoding": "base64" })
            }
            _ => json!({ "type": "string" }),
        }
    }

    fn number(&self, put: Put) -> Value {
        if !self.refused(put, json!(1.5)) {
            return json!({ "type": "number" });
        }
        let mut schema = json!({ "type": "integer" });
        if self.refused(put, json!(-1)) {
            schema["minimum"] = json!(i64::from(self.refused(put, json!(0))));
        }
        for most in [u64::from(u8::MAX), u64::from(u16::MAX), u64::from(u32::MAX)] {
            if self.refused(put, json!(most + 1)) {
                schema["maximum"] = json!(most);
                break;
            }
        }
        schema
    }

    fn is_tuple(&self, put: Put) -> bool {
        let message = self.ask(put, json!([]));
        message.is_some_and(|message| {
            message.starts_with("invalid length 0,") && !message.contains("struct")
        })
    }

    fn array(&self, put: Put, depth: usize) -> Value {
        if !self.is_tuple(put) {
            let items = self.node(&|value| put(json!([value])), depth + 1);
            return json!({ "type": "array", "items": items });
        }
        let (mut items, mut samples) = (Vec::new(), Vec::new());
        loop {
            let held: Vec<Value> = samples.clone();
            let next = |value: Value| put(Value::Array([&held[..], &[value]].concat()));
            items.push(self.node(&next, depth + 1));
            samples.push(sample(&items[items.len() - 1]));
            let message = self.ask(put, Value::Array(samples.clone()));
            let short = format!("invalid length {},", samples.len());
            if !message.is_some_and(|message| message.starts_with(&short)) {
                break;
            }
        }
        let count = items.len();
        json!({ "type": "array", "prefixItems": items, "minItems": count, "maxItems": count })
    }

    /// `None` for a plain name, which serde reads as the only field of an object too.
    fn object(&self, put: Put, depth: usize) -> Option<Value> {
        let message = self.ask(put, json!({ MARK: 0 }));
        if self.either_of(&message).is_some() {
            return Some(self.fields(put, Map::new(), depth));
        }
        if let Some(text) = &message
            && text.starts_with("unknown variant")
        {
            let one = quoted(text).into_iter().filter_map(|name| {
                let named = |value: Value| put(json!({ name.as_str(): value }));
                let any = [json!(true), json!(1), json!(MARK), json!([MARK]), json!({ MARK: 0 })];
                if any.into_iter().all(|value| self.refused(&named, value)) {
                    return None;
                }
                let held = self.node(&named, depth + 1);
                Some(json!({ "type": "object", "properties": { name.as_str(): held }, "required": [name], "additionalProperties": false }))
            });
            let one: Vec<Value> = one.collect();
            return (!one.is_empty()).then(|| json!({ "oneOf": one }));
        }
        if let Some(tag) = missing(&message) {
            let tagged = self.ask(put, json!({ tag: MARK }));
            if let Some(text) = tagged.filter(|text| text.starts_with("unknown variant")) {
                let one = quoted(&text).into_iter().map(|name| {
                    let mut base = Map::new();
                    base.insert(tag.to_owned(), json!(name));
                    self.fields(put, base, depth)
                });
                let mut one: Vec<Value> = one.collect();
                return Some(match one.len() {
                    1 => one.remove(0),
                    _ => json!({ "oneOf": one }),
                });
            }
        }
        let strict = message.as_deref().is_some_and(|text| named(text).is_some());
        let loose = || {
            missing(&message).is_some_and(|name| self.ask(put, json!({ name: 0 })) != message)
                || !self.known(put, &Map::new()).is_empty()
        };
        Some(match strict || loose() {
            true => self.fields(put, Map::new(), depth),
            false => {
                let held = self.node(&|value| put(json!({ "a": value })), depth + 1);
                json!({ "type": "object", "additionalProperties": held })
            }
        })
    }

    /// The object that has at least `tagged`, and the fields serde names beside it.
    fn fields(&self, put: Put, tagged: Map<String, Value>, depth: usize) -> Value {
        let mut base = tagged.clone();
        let mut message = self.ask(put, with(&base, MARK, json!(0)));
        let either = self.either_of(&message);
        if let Some(([one, _], value)) = &either {
            base.insert((*one).to_owned(), value.clone());
            message = self.ask(put, with(&base, MARK, json!(0)));
        }
        // Whole from here on, so that what is missing below is missing in the field asked about.
        let needed = self.fill(put, &mut base);
        let mut names = match message.as_deref().and_then(named) {
            Some(names) => names,
            // Serde names the fields a loose type misses, and the others are in `loose`.
            None => {
                let new = needed.iter().find(|name| !self.loose.contains(name));
                assert!(new.is_none(), "a type of its own reads {new:?}: {base:?}");
                [needed.clone(), self.known(put, &base)].concat()
            }
        };
        for (marks, kinds, beside) in self.beside {
            let kind = tagged.get(*marks).and_then(Value::as_str);
            if kind.is_some_and(|kind| kinds.is_empty() || kinds.contains(&kind)) {
                names.extend(beside.iter().map(|name| (*name).to_owned()));
            }
        }
        let mut properties = Map::new();
        for (name, value) in &tagged {
            properties.insert(name.clone(), json!({ "const": value }));
        }
        for name in names.iter().filter(|name| !tagged.contains_key(*name)) {
            let mut base = base.clone();
            if let Some(([one, other], _)) = &either
                && name == other
            {
                base.remove(*one);
            }
            let held = self.node(&|value| put(with(&base, name, value)), depth + 1);
            properties.insert(name.clone(), held);
        }
        let required: Vec<&String> = tagged.keys().chain(&needed).collect();
        let mut schema = json!({ "type": "object", "properties": properties, "required": required, "additionalProperties": false });
        if let Some((names, _)) = either {
            schema["oneOf"] = names.map(|name| json!({ "required": [name] })).into();
        }
        schema
    }

    /// Gives `held` the fields it misses, and names them.
    fn fill(&self, put: Put, held: &mut Map<String, Value>) -> Vec<String> {
        let mut names = Vec::new();
        loop {
            let message = self.ask(put, Value::Object(held.clone()));
            let Some(name) = missing(&message).filter(|name| !held.contains_key(*name)) else {
                return names;
            };
            let answer = self.ask(put, with(held, name, json!(0)));
            let unknown = format!("unknown field `{name}`");
            if answer == message || answer.is_some_and(|text| text.starts_with(&unknown)) {
                // An object around this one misses it.
                return names;
            }
            let value = self.smallest(&|value| put(with(held, name, value)));
            held.insert(name.to_owned(), value);
            names.push(name.to_owned());
        }
    }

    fn smallest(&self, put: Put) -> Value {
        // The text is base64 too, as the bytes of a picture have to be.
        let plain = [json!(1), json!("aaaa"), json!(true)];
        for value in plain {
            match self.ask(put, value.clone()) {
                Some(text) if text.starts_with("unknown variant") => {
                    return json!(quoted(&text)[0]);
                }
                _ if !self.refused(put, value.clone()) => return value,
                _ => {}
            }
        }
        if self.refused(put, json!({})) && !self.refused(put, json!([])) {
            return json!([]);
        }
        let mut held = Map::new();
        self.fill(put, &mut held);
        Value::Object(held)
    }

    /// The `loose` fields that refuse here what an unknown one does not. Every type refuses one of
    /// the two.
    fn known(&self, put: Put, held: &Map<String, Value>) -> Vec<String> {
        let refuses = |name: &str, kind: &Value| self.refused(put, with(held, name, kind.clone()));
        let mut kinds = vec![json!(true), json!([])];
        kinds.retain(|kind| !refuses(MARK, kind));
        let names: BTreeSet<&String> = self.loose.iter().collect();
        let names = names.into_iter().filter(|name| {
            !held.contains_key(*name) && kinds.iter().any(|kind| refuses(name, kind))
        });
        names.cloned().collect()
    }

    fn either_of(&self, message: &Option<String>) -> Option<([&'a str; 2], Value)> {
        let message = message.as_ref()?;
        let mut either = self.either.iter();
        let found = either.find(|(words, ..)| message.contains(words))?;
        Some((found.1, found.2.clone()))
    }
}

fn nullable(mut schema: Value) -> Value {
    match schema
        .get("type")
        .and_then(Value::as_str)
        .map(str::to_owned)
    {
        Some(kind) if schema.get("enum").is_none() => {
            schema["type"] = json!([kind, "null"]);
            schema
        }
        _ => json!({ "anyOf": [schema, { "type": "null" }] }),
    }
}

/// The smallest value of `schema`.
pub fn sample(schema: &Value) -> Value {
    if let Some(value) = schema.get("const") {
        return value.clone();
    }
    if let Some(values) = schema.get("enum") {
        return values[0].clone();
    }
    if let Some(one) = schema.get("anyOf").or(schema.get("oneOf"))
        && schema.get("type").is_none()
    {
        return sample(&one[0]);
    }
    let kind = match &schema["type"] {
        Value::Array(kinds) => &kinds[0],
        kind => kind,
    };
    match kind.as_str() {
        Some("boolean") => json!(true),
        Some("string") => json!("a"),
        Some("integer" | "number") => schema.get("minimum").cloned().unwrap_or(json!(1)),
        Some("array") => match schema.get("prefixItems").and_then(Value::as_array) {
            Some(items) => items.iter().map(sample).collect(),
            None => json!([]),
        },
        Some("object") => {
            let required = schema.get("required").and_then(Value::as_array);
            let either = schema
                .pointer("/oneOf/0/required")
                .and_then(Value::as_array);
            let names = required.into_iter().chain(either).flatten();
            let names = names.filter_map(Value::as_str);
            let held = names.map(|name| (name.to_owned(), sample(&schema["properties"][name])));
            Value::Object(held.collect())
        }
        _ => Value::Null,
    }
}
