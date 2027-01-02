use base64::Engine as _;
use hyperfly_core::typed::{Typed, TypedCodec};
use hyperfly_core::{Codec, CompileOptions, Limits, Plan, Value};
use serde::de::DeserializeOwned;
use serde::ser::{Serialize, SerializeMap, SerializeSeq, Serializer};

/// What a peer without the Rust type reads, written as `serde_json` writes the type.
struct Read<'a>(&'a Value);

impl Serialize for Read<'_> {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self.0 {
            Value::Null => serializer.serialize_unit(),
            Value::Bool(value) => serializer.serialize_bool(*value),
            Value::Int(value) => serializer.serialize_i64(*value),
            Value::Float(value) => serializer.serialize_f64(*value),
            Value::Str(value) => serializer.serialize_str(value),
            Value::Bytes(value) => {
                serializer.serialize_str(&base64::engine::general_purpose::STANDARD.encode(value))
            }
            Value::Array(values) => {
                let mut list = serializer.serialize_seq(Some(values.len()))?;
                for value in values {
                    list.serialize_element(&Read(value))?;
                }
                list.end()
            }
            Value::Object(entries) => {
                let mut map = serializer.serialize_map(Some(entries.len()))?;
                for (name, value) in entries {
                    map.serialize_entry(name, &Read(value))?;
                }
                map.end()
            }
        }
    }
}

fn limits() -> Limits {
    let mut limits = Limits::default();
    limits.max_depth = 512;
    limits
}

fn peer<T: Typed>() -> Codec {
    let options = CompileOptions::new()
        .with_plan(Plan::Pooled)
        .with_limits(limits());
    Codec::compile(TypedCodec::<T>::schema(), options).unwrap()
}

/// Writes a whole number in one form. A message has no negative zero.
struct Plain;

impl serde_json::ser::Formatter for Plain {
    fn write_f64<W: ?Sized + std::io::Write>(
        &mut self,
        writer: &mut W,
        value: f64,
    ) -> std::io::Result<()> {
        write!(writer, "{}", value + 0.0)
    }
}

fn text(value: &impl Serialize) -> String {
    let mut text = Vec::new();
    let mut serializer = serde_json::Serializer::with_formatter(&mut text, Plain);
    value.serialize(&mut serializer).unwrap();
    String::from_utf8(text).unwrap()
}

/// Fails with the place where two texts part.
fn assert_same(who: &str, found: &str, json: &str) {
    let mut pairs = found.chars().zip(json.chars());
    let same = pairs
        .by_ref()
        .take_while(|(one, other)| one == other)
        .count();
    let around = |text: &str| -> String {
        text.chars()
            .skip(same.saturating_sub(80))
            .take(160)
            .collect()
    };
    assert!(
        found == json,
        "{who} has\n{}\nfor\n{}",
        around(found),
        around(json)
    );
}

/// A message holds what the JSON of `value` holds, in the same order, for both who read it.
pub fn assert_described<T: Typed + Serialize>(value: &T) {
    let json = text(value);
    let codec = TypedCodec::<T>::new(limits()).unwrap();
    let message = codec.encode(value).unwrap();
    assert_same(
        "a peer",
        &text(&Read(&peer::<T>().decode(&message).unwrap())),
        &json,
    );
    assert_same("the type", &text(&codec.decode(&message).unwrap()), &json);
}

/// What a peer without the Rust type reads of `value`, as JSON text.
#[allow(dead_code)]
pub fn read_by_peer<T: Typed>(value: &T) -> String {
    let message = TypedCodec::<T>::new(limits()).unwrap().encode(value);
    text(&Read(&peer::<T>().decode(&message.unwrap()).unwrap()))
}

fn value(json: serde_json::Value) -> Value {
    use serde_json::Value as Json;
    match json {
        Json::Null => Value::Null,
        Json::Bool(value) => Value::Bool(value),
        Json::Number(value) => value
            .as_i64()
            .map_or_else(|| Value::Float(value.as_f64().unwrap()), Value::Int),
        Json::String(value) => Value::Str(value),
        Json::Array(values) => Value::Array(values.into_iter().map(self::value).collect()),
        Json::Object(entries) => Value::Object(
            entries
                .into_iter()
                .map(|(name, json)| (name, self::value(json)))
                .collect(),
        ),
    }
}

/// What arrives when a peer sends `json`; `None` when its schema refuses that.
#[allow(dead_code)]
pub fn sent<T: Typed>(json: serde_json::Value) -> Option<T> {
    let message = peer::<T>().encode(&value(json)).ok()?;
    TypedCodec::<T>::new(limits())
        .unwrap()
        .decode(&message)
        .ok()
}

/// Each of `all` is JSON that serde reads and writes unchanged, and so does a message.
#[allow(dead_code)]
pub fn each<T: Typed + Serialize + DeserializeOwned>(all: Vec<serde_json::Value>) {
    for json in all {
        let value: T = serde_json::from_value(json.clone()).unwrap();
        assert_eq!(serde_json::to_value(&value).unwrap(), json);
        assert_described(&value);
        let arrived = sent::<T>(json.clone());
        assert_eq!(serde_json::to_value(arrived).unwrap(), json);
    }
}

/// Calls `visit` with `json` again and again, each time with one of its places empty or wrong.
fn spoiled(json: &serde_json::Value, visit: &mut dyn FnMut(serde_json::Value)) {
    use serde_json::{Value as Json, json as other};
    let wrong = [
        Json::Null,
        other!(true),
        other!(1.5),
        other!(-1),
        other!("x"),
        other!({}),
    ];
    match json {
        Json::Object(entries) => {
            for (name, place) in entries {
                let mut without = entries.clone();
                without.remove(name);
                visit(Json::Object(without));
                let mut with = |place: Json| {
                    let mut entries = entries.clone();
                    entries.insert(name.clone(), place);
                    visit(Json::Object(entries));
                };
                wrong.iter().cloned().for_each(&mut with);
                spoiled(place, &mut with);
            }
        }
        Json::Array(values) => {
            for (at, place) in values.iter().enumerate() {
                let mut with = |place: Json| {
                    let mut values = values.clone();
                    values[at] = place;
                    visit(Json::Array(values));
                };
                wrong.iter().cloned().for_each(&mut with);
                spoiled(place, &mut with);
            }
        }
        _ => {}
    }
}

/// A peer may send and may not send what JSON may and may not hold, and it means the same.
#[allow(dead_code)]
pub fn asked_alike<T: Typed + Serialize + DeserializeOwned>(rows: &[serde_json::Value]) {
    let (peer, codec) = (peer::<T>(), TypedCodec::<T>::new(limits()).unwrap());
    for row in rows {
        spoiled(row, &mut |json| {
            let message = peer.encode(&value(json.clone())).ok();
            let arrived = message.and_then(|message| codec.decode(&message).ok());
            let read = serde_json::from_value::<T>(json.clone()).ok();
            let text = |value: Option<T>| value.as_ref().map(self::text);
            assert_eq!(text(arrived), text(read), "{json}");
        });
    }
}
