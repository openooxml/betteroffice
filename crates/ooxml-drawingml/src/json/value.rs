use std::borrow::Cow;
use std::fmt;
use std::ops::{Index, IndexMut};

use super::{BTreeMap, OldText, ReadOldText, TextReader, to_text};

pub type Map<K = String, V = Value> = BTreeMap<K, V>;

/// A JSON value. Whole numbers from 0 are [`Unsigned`](Self::Unsigned), those below 0
/// [`Negative`](Self::Negative), all others [`Float`](Self::Float), which is finite: `From` keeps to
/// it. `to_string` gives the text.
#[derive(Clone, Debug, Default, PartialEq)]
pub enum Value {
    #[default]
    Null,
    Bool(bool),
    Unsigned(u64),
    Negative(i64),
    Float(f64),
    String(String),
    Array(Vec<Value>),
    Object(BTreeMap<String, Value>),
}

impl ReadOldText for Value {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        match r.peek() {
            Some(b'n') if r.null() => Ok(Self::Null),
            Some(b't' | b'f') => bool::read(r).map(Self::Bool),
            Some(b'"') => r.str().map(Self::String),
            Some(b'[') => Vec::read(r).map(Self::Array),
            Some(b'{') => BTreeMap::read(r).map(Self::Object),
            _ => {
                let text = r.number()?;
                if let Ok(n) = text.parse::<u64>() {
                    return Ok(Self::Unsigned(n));
                }
                if let Ok(n) = text.parse::<i64>()
                    && n < 0
                {
                    return Ok(Self::Negative(n));
                }
                text.parse::<f64>()
                    .ok()
                    .filter(|n| n.is_finite())
                    .map(Self::Float)
                    .ok_or_else(|| r.wrong("number out of range"))
            }
        }
    }
}

impl OldText for Value {
    fn write_text(&self, out: &mut String) {
        match self {
            Self::Null => out.push_str("null"),
            Self::Bool(value) => value.write_text(out),
            Self::Unsigned(value) => value.write_text(out),
            Self::Negative(value) => value.write_text(out),
            Self::Float(value) => value.write_text(out),
            Self::String(value) => value.write_text(out),
            Self::Array(value) => value.write_text(out),
            Self::Object(value) => value.write_text(out),
        }
    }
}

/// The text of the value, as in a file.
impl fmt::Display for Value {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&to_text(self))
    }
}

impl From<bool> for Value {
    fn from(value: bool) -> Self {
        Self::Bool(value)
    }
}

impl From<i64> for Value {
    fn from(value: i64) -> Self {
        u64::try_from(value).map_or(Self::Negative(value), Self::Unsigned)
    }
}

impl From<u64> for Value {
    fn from(value: u64) -> Self {
        Self::Unsigned(value)
    }
}

impl From<usize> for Value {
    fn from(value: usize) -> Self {
        Self::Unsigned(value as u64)
    }
}

macro_rules! from_smaller {
    ($($small:ty => $wide:ty),*) => {$(
        impl From<$small> for Value {
            fn from(value: $small) -> Self {
                Self::from(<$wide>::from(value))
            }
        }
    )*};
}
from_smaller!(u8 => u64, u16 => u64, u32 => u64, i8 => i64, i16 => i64, i32 => i64);

impl From<&str> for Value {
    fn from(text: &str) -> Self {
        Self::String(text.to_owned())
    }
}

impl From<String> for Value {
    fn from(text: String) -> Self {
        Self::String(text)
    }
}

impl From<&String> for Value {
    fn from(text: &String) -> Self {
        Self::String(text.clone())
    }
}

impl From<Cow<'_, str>> for Value {
    fn from(text: Cow<'_, str>) -> Self {
        Self::String(text.into_owned())
    }
}

impl From<&Value> for Value {
    fn from(value: &Value) -> Self {
        value.clone()
    }
}

impl From<Map> for Value {
    fn from(fields: Map) -> Self {
        Self::Object(fields)
    }
}

impl<T: Into<Value>> From<Vec<T>> for Value {
    fn from(items: Vec<T>) -> Self {
        items.into_iter().collect()
    }
}

impl<T: Into<Value>> From<Option<T>> for Value {
    fn from(value: Option<T>) -> Self {
        value.map_or(Self::Null, Into::into)
    }
}

impl<T: Into<Value>> FromIterator<T> for Value {
    fn from_iter<I: IntoIterator<Item = T>>(items: I) -> Self {
        Self::Array(items.into_iter().map(Into::into).collect())
    }
}

macro_rules! equals_text {
    ($($kind:ty),*) => {$(
        impl PartialEq<$kind> for Value {
            fn eq(&self, other: &$kind) -> bool {
                self.as_str() == Some(&other[..])
            }
        }
    )*};
}
equals_text!(str, &str, String);

macro_rules! equals {
    ($($kind:ty => $read:ident, $wide:ty);*) => {$(
        impl PartialEq<$kind> for Value {
            fn eq(&self, other: &$kind) -> bool {
                self.$read() == Some(<$wide>::from(*other))
            }
        }
    )*};
}
equals!(
    bool => as_bool, bool; i32 => as_i64, i64; i64 => as_i64, i64; u32 => as_u64, u64;
    u64 => as_u64, u64; f64 => as_f64, f64
);

/// Names a field of a record or the place of an entry in a list.
pub trait Place {
    fn within<'a>(&self, value: &'a Value) -> Option<&'a Value>;
    fn within_mut<'a>(&self, value: &'a mut Value) -> Option<&'a mut Value>;
    /// The place to write at: a name that is not there is added, and null becomes a record.
    fn open<'a>(&self, value: &'a mut Value) -> &'a mut Value;
}

impl Place for str {
    fn within<'a>(&self, value: &'a Value) -> Option<&'a Value> {
        value.as_object()?.get(self)
    }

    fn within_mut<'a>(&self, value: &'a mut Value) -> Option<&'a mut Value> {
        value.as_object_mut()?.get_mut(self)
    }

    fn open<'a>(&self, value: &'a mut Value) -> &'a mut Value {
        if value.is_null() {
            *value = Value::Object(Map::new());
        }
        match value {
            Value::Object(fields) => fields.entry(self.to_owned()).or_default(),
            _ => panic!("only a record has a field `{self}`"),
        }
    }
}

impl Place for usize {
    fn within<'a>(&self, value: &'a Value) -> Option<&'a Value> {
        value.as_array()?.get(*self)
    }

    fn within_mut<'a>(&self, value: &'a mut Value) -> Option<&'a mut Value> {
        value.as_array_mut()?.get_mut(*self)
    }

    fn open<'a>(&self, value: &'a mut Value) -> &'a mut Value {
        match value {
            Value::Array(items) => &mut items[*self],
            _ => panic!("only a list has an entry {self}"),
        }
    }
}

macro_rules! place_behind {
    ($([$($life:tt)*] $kind:ty),*) => {$(
        impl<$($life)*> Place for $kind {
            fn within<'a>(&self, value: &'a Value) -> Option<&'a Value> {
                (**self).within(value)
            }

            fn within_mut<'a>(&self, value: &'a mut Value) -> Option<&'a mut Value> {
                (**self).within_mut(value)
            }

            fn open<'a>(&self, value: &'a mut Value) -> &'a mut Value {
                (**self).open(value)
            }
        }
    )*};
}
place_behind!([] String, [T: Place + ?Sized] &T);

/// What is not there reads as null.
impl<P: Place> Index<P> for Value {
    type Output = Value;

    fn index(&self, place: P) -> &Value {
        static NULL: Value = Value::Null;
        place.within(self).unwrap_or(&NULL)
    }
}

impl<P: Place> IndexMut<P> for Value {
    fn index_mut(&mut self, place: P) -> &mut Value {
        place.open(self)
    }
}

impl From<f32> for Value {
    fn from(value: f32) -> Self {
        Self::from(f64::from(value))
    }
}

impl From<f64> for Value {
    fn from(value: f64) -> Self {
        if value.is_finite() {
            Self::Float(value)
        } else {
            Self::Null
        }
    }
}

impl Value {
    pub fn is_null(&self) -> bool {
        matches!(self, Self::Null)
    }

    pub fn is_boolean(&self) -> bool {
        matches!(self, Self::Bool(_))
    }

    pub fn is_number(&self) -> bool {
        matches!(self, Self::Unsigned(_) | Self::Negative(_) | Self::Float(_))
    }

    pub fn is_string(&self) -> bool {
        matches!(self, Self::String(_))
    }

    pub fn is_array(&self) -> bool {
        matches!(self, Self::Array(_))
    }

    pub fn is_object(&self) -> bool {
        matches!(self, Self::Object(_))
    }

    pub fn as_bool(&self) -> Option<bool> {
        match self {
            Self::Bool(value) => Some(*value),
            _ => None,
        }
    }

    pub fn as_u64(&self) -> Option<u64> {
        match self {
            Self::Unsigned(n) => Some(*n),
            _ => None,
        }
    }

    pub fn as_i64(&self) -> Option<i64> {
        match self {
            Self::Unsigned(n) => i64::try_from(*n).ok(),
            Self::Negative(n) => Some(*n),
            _ => None,
        }
    }

    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Self::Unsigned(n) => Some(*n as f64),
            Self::Negative(n) => Some(*n as f64),
            Self::Float(n) => Some(*n),
            _ => None,
        }
    }

    pub fn as_str(&self) -> Option<&str> {
        match self {
            Self::String(text) => Some(text),
            _ => None,
        }
    }

    pub fn as_object(&self) -> Option<&BTreeMap<String, Value>> {
        match self {
            Self::Object(fields) => Some(fields),
            _ => None,
        }
    }

    pub fn as_object_mut(&mut self) -> Option<&mut Map> {
        match self {
            Self::Object(fields) => Some(fields),
            _ => None,
        }
    }

    pub fn as_array(&self) -> Option<&[Value]> {
        match self {
            Self::Array(items) => Some(items),
            _ => None,
        }
    }

    pub fn as_array_mut(&mut self) -> Option<&mut Vec<Value>> {
        match self {
            Self::Array(items) => Some(items),
            _ => None,
        }
    }

    pub fn get(&self, place: impl Place) -> Option<&Value> {
        place.within(self)
    }

    pub fn get_mut(&mut self, place: impl Place) -> Option<&mut Value> {
        place.within_mut(self)
    }

    /// Leaves null behind.
    pub fn take(&mut self) -> Value {
        std::mem::take(self)
    }

    pub fn pointer(&self, path: &str) -> Option<&Value> {
        steps(path)?.try_fold(self, |value, step| match value {
            Self::Object(fields) => fields.get(&named(step)),
            Self::Array(items) => items.get(numbered(step)?),
            _ => None,
        })
    }

    pub fn pointer_mut(&mut self, path: &str) -> Option<&mut Value> {
        steps(path)?.try_fold(self, |value, step| match value {
            Self::Object(fields) => fields.get_mut(&named(step)),
            Self::Array(items) => items.get_mut(numbered(step)?),
            _ => None,
        })
    }
}

/// The steps of a path; an empty path has none and means the value itself.
fn steps(path: &str) -> Option<impl Iterator<Item = &str>> {
    let steps = match path {
        "" => None,
        path => Some(path.strip_prefix('/')?.split('/')),
    };
    Some(steps.into_iter().flatten())
}

fn named(step: &str) -> String {
    step.replace("~1", "/").replace("~0", "~")
}

fn numbered(step: &str) -> Option<usize> {
    let plain = !step.starts_with('+') && (!step.starts_with('0') || step == "0");
    plain.then(|| step.parse().ok()).flatten()
}

pub fn pointer_child(path: &str, name: &str) -> String {
    format!("{path}/{}", name.replace('~', "~0").replace('/', "~1"))
}
