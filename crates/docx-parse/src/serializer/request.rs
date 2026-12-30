//! Reads the S10, S11 and S12 requests, whose JSON names its `family` beside the fields.
//!
//! serde's own `tag`, which the types keep for callers in Rust, buffers the whole request and reads
//! every type in it from that buffer: called here, it would compile a second reader of the document
//! model into the engine. Here the readers a save has read the contents.

use std::borrow::Cow;
use std::fmt;
use std::marker::PhantomData;

use serde::de::value::{EnumAccessDeserializer, MapAccessDeserializer, SeqAccessDeserializer};
use serde::de::{
    self, Deserialize, DeserializeOwned, DeserializeSeed, Deserializer, EnumAccess, IgnoredAny,
    IntoDeserializer, MapAccess, SeqAccess, VariantAccess, Visitor,
};
use serde_json::Value;
use serde_json::map::Entry;

use crate::inline::{Run, RunContent};

/// A request whose variant its `family` names.
pub(crate) trait FamilyRequest: Sized {
    /// Whether a field no type knows is skipped unread somewhere in the request.
    const SKIPS_FIELDS: bool;

    /// Fails as the derived `tag` failed before it read a field: no family, or an unknown one.
    fn check_family(json: &str) -> serde_json::Result<()>;

    /// Reads the variant that `named` names.
    fn read<'de, D: Deserializer<'de>>(named: D) -> Result<Self, D::Error>;
}

pub(crate) fn read_request<T: FamilyRequest>(json: &str) -> Result<T, String> {
    if T::SKIPS_FIELDS && may_skip_a_fault(json) {
        T::check_family(json).map_err(|error| error.to_string())?;
    }
    let ordered = family_first(json);
    let mut reader = serde_json::Deserializer::from_str(&ordered);
    let request = reader.deserialize_any(RequestVisitor(PhantomData));
    let request = request.map_err(|error| match T::check_family(json) {
        Err(unnamed) => unnamed.to_string(),
        Ok(()) => without_place(&error),
    })?;
    reader.end().map_err(|error| error.to_string())?;
    Ok(request)
}

/// Whether `json` holds what is refused where it is read, and may pass where an unknown field is
/// skipped: an escape of half a character, a number out of range, or one level too many.
fn may_skip_a_fault(json: &str) -> bool {
    let (mut depth, mut digits) = (0_i32, 0_u32);
    let mut suspicious = |plain: &[u8]| {
        plain.iter().any(|byte| {
            match byte {
                b'{' | b'[' => depth += 1,
                b'}' | b']' => depth -= 1,
                _ => {}
            }
            let has_exponent = digits > 0 && matches!(byte, b'e' | b'E');
            digits = if byte.is_ascii_digit() { digits + 1 } else { 0 };
            has_exponent || digits > 300 || depth > 100
        })
    };
    let mut rest = json.as_bytes();
    while let Some(open) = memchr::memchr(b'"', rest) {
        if suspicious(&rest[..open]) {
            return true;
        }
        rest = &rest[open + 1..];
        while let Some(at) = memchr::memchr2(b'"', b'\\', rest) {
            if rest[at] == b'"' {
                rest = &rest[at + 1..];
                break;
            }
            if rest.get(at + 1) == Some(&b'u') {
                return true;
            }
            rest = rest.get(at + 2..).unwrap_or_default();
        }
    }
    suspicious(rest)
}

/// `json` with its family in front, where every caller writes it. Nothing else of the text changes: a
/// field named twice is still named twice.
fn family_first(json: &str) -> Cow<'_, str> {
    fn after(text: &str, mark: char) -> Option<&str> {
        text.trim_start_matches([' ', '\n', '\t', '\r'])
            .strip_prefix(mark)
    }
    fn next<T: DeserializeOwned>(text: &str) -> Option<(T, &str)> {
        let mut values = serde_json::Deserializer::from_str(text).into_iter();
        let value = values.next()?.ok()?;
        Some((value, &text[values.byte_offset()..]))
    }
    let moved = || {
        let fields = after(json, '{')?;
        let open = &json[..json.len() - fields.len()];
        let mut rest = fields;
        loop {
            let (name, value) = next::<String>(rest)?;
            let (IgnoredAny, behind) = next(after(value, ':')?)?;
            if name == "family" {
                let family = &rest[..rest.len() - behind.len()];
                let before = fields[..fields.len() - rest.len()].strip_suffix(',')?;
                return Some(format!("{open}{family},{before}{behind}"));
            }
            rest = after(behind, ',')?;
        }
    };
    moved().map_or(Cow::Borrowed(json), Cow::Owned)
}

/// Reads a field as the blocks of a part are read.
pub(super) fn as_block<'de, T, D>(deserializer: D) -> Result<T, D::Error>
where
    T: DeserializeOwned,
    D: Deserializer<'de>,
{
    let field = Once::Block.deserialize(deserializer)?;
    serde_json::from_value(field).map_err(de::Error::custom)
}

/// Reads a field as the inline content of a paragraph is read.
pub(super) fn as_inline<'de, T, D>(deserializer: D) -> Result<T, D::Error>
where
    T: DeserializeOwned,
    D: Deserializer<'de>,
{
    let field = Once::Block.deserialize(deserializer)?;
    T::deserialize(&field).map_err(de::Error::custom)
}

/// Reads a run, whose own content is part of it.
pub(super) fn as_run<'de, D: Deserializer<'de>>(deserializer: D) -> Result<Run, D::Error> {
    let field = Once::Run.deserialize(deserializer)?;
    Run::deserialize(&field).map_err(de::Error::custom)
}

/// Reads the field `name` of the run content of `kind` that holds it.
pub(super) fn in_run<'de, D: Deserializer<'de>>(
    deserializer: D,
    kind: &str,
    name: &str,
) -> Result<RunContent, D::Error> {
    let field = Once::Block.deserialize(deserializer)?;
    let held = [("type", Value::from(kind)), (name, field)];
    let held: Value = held.into_iter().collect();
    RunContent::deserialize(&held).map_err(de::Error::custom)
}

/// Reads a [`Value`] that names no field twice. The blocks and inline nodes under a `content` are
/// read as a save reads them, where the last of two fields counts.
#[derive(Clone, Copy)]
enum Once {
    Run,
    Block,
}

impl<'de> DeserializeSeed<'de> for Once {
    type Value = Value;

    fn deserialize<D: Deserializer<'de>>(self, deserializer: D) -> Result<Value, D::Error> {
        deserializer.deserialize_any(self)
    }
}

impl<'de> Visitor<'de> for Once {
    type Value = Value;

    fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("any valid JSON value")
    }

    fn visit_bool<E>(self, value: bool) -> Result<Value, E> {
        Ok(value.into())
    }

    fn visit_i64<E>(self, value: i64) -> Result<Value, E> {
        Ok(value.into())
    }

    fn visit_u64<E>(self, value: u64) -> Result<Value, E> {
        Ok(value.into())
    }

    fn visit_f64<E>(self, value: f64) -> Result<Value, E> {
        Ok(value.into())
    }

    fn visit_str<E>(self, value: &str) -> Result<Value, E> {
        Ok(value.into())
    }

    fn visit_string<E>(self, value: String) -> Result<Value, E> {
        Ok(value.into())
    }

    fn visit_unit<E>(self) -> Result<Value, E> {
        Ok(Value::Null)
    }

    fn visit_seq<A: SeqAccess<'de>>(self, mut items: A) -> Result<Value, A::Error> {
        let mut list = Vec::new();
        while let Some(item) = items.next_element_seed(self)? {
            list.push(item);
        }
        Ok(Value::Array(list))
    }

    fn visit_map<A: MapAccess<'de>>(self, mut fields: A) -> Result<Value, A::Error> {
        let mut object = serde_json::Map::new();
        while let Some(name) = fields.next_key::<String>()? {
            let slot = match object.entry(name) {
                Entry::Vacant(slot) => slot,
                Entry::Occupied(twice) => {
                    let twice = format!("duplicate field `{}`", twice.key());
                    return Err(de::Error::custom(twice));
                }
            };
            let field = match self {
                Self::Block if slot.key() == "content" => fields.next_value()?,
                _ => fields.next_value_seed(Self::Block)?,
            };
            slot.insert(field);
        }
        Ok(Value::Object(object))
    }
}

/// The text of an error of a field, which never named its place in the request.
fn without_place(error: &serde_json::Error) -> String {
    let text = error.to_string();
    let place = format!(" at line {} column {}", error.line(), error.column());
    text.strip_suffix(&place).map(str::to_owned).unwrap_or(text)
}

struct RequestVisitor<T>(PhantomData<T>);

impl<'de, T: FamilyRequest> Visitor<'de> for RequestVisitor<T> {
    type Value = T;

    fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a request")
    }

    fn visit_map<A: MapAccess<'de>>(self, mut fields: A) -> Result<T, A::Error> {
        if fields.next_key::<String>()?.as_deref() != Some("family") {
            return Err(de::Error::missing_field("family"));
        }
        let family = fields.next_value()?;
        let fields = MapAccessDeserializer::new(fields);
        T::read(EnumAccessDeserializer::new(Named(family, fields)))
    }

    /// The derived `tag` takes the family and its fields in a list as well.
    fn visit_seq<A: SeqAccess<'de>>(self, mut fields: A) -> Result<T, A::Error> {
        let family = fields.next_element()?;
        let family = family.ok_or_else(|| de::Error::missing_field("family"))?;
        let fields = SeqAccessDeserializer::new(fields);
        T::read(EnumAccessDeserializer::new(Named(family, fields)))
    }
}

/// The variant a family names, and the reader of its fields.
struct Named<D>(String, D);

impl<'de, D: Deserializer<'de>> EnumAccess<'de> for Named<D> {
    type Error = D::Error;
    type Variant = Fields<D>;

    fn variant_seed<S>(self, seed: S) -> Result<(S::Value, Fields<D>), D::Error>
    where
        S: DeserializeSeed<'de>,
    {
        let variant = seed.deserialize(self.0.into_deserializer())?;
        Ok((variant, Fields(self.1)))
    }
}

struct Fields<D>(D);

impl<'de, D: Deserializer<'de>> VariantAccess<'de> for Fields<D> {
    type Error = D::Error;

    fn struct_variant<V: Visitor<'de>>(
        self,
        _names: &'static [&'static str],
        visitor: V,
    ) -> Result<V::Value, D::Error> {
        self.0.deserialize_any(visitor)
    }

    fn unit_variant(self) -> Result<(), D::Error> {
        Err(de::Error::custom("a family has fields"))
    }

    fn newtype_variant_seed<S>(self, _seed: S) -> Result<S::Value, D::Error>
    where
        S: DeserializeSeed<'de>,
    {
        Err(de::Error::custom("a family has fields"))
    }

    fn tuple_variant<V: Visitor<'de>>(
        self,
        _len: usize,
        _visitor: V,
    ) -> Result<V::Value, D::Error> {
        Err(de::Error::custom("a family has fields"))
    }
}

#[cfg(test)]
#[path = "request_tests.rs"]
mod tests;
