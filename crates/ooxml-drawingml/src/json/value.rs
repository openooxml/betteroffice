use super::{BTreeMap, OldText, ReadOldText, TextReader};

#[derive(Clone, Debug, PartialEq)]
pub enum Value {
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

    pub fn as_array(&self) -> Option<&[Value]> {
        match self {
            Self::Array(items) => Some(items),
            _ => None,
        }
    }

    pub fn get(&self, name: &str) -> Option<&Value> {
        self.as_object()?.get(name)
    }

    pub fn pointer(&self, path: &str) -> Option<&Value> {
        if path.is_empty() {
            return Some(self);
        }
        let mut current = self;
        for part in path.strip_prefix('/')?.split('/') {
            current = match current {
                Self::Object(fields) => fields.get(&part.replace("~1", "/").replace("~0", "~"))?,
                Self::Array(items)
                    if !part.starts_with('+') && (!part.starts_with('0') || part == "0") =>
                {
                    items.get(part.parse::<usize>().ok()?)?
                }
                _ => return None,
            };
        }
        Some(current)
    }
}

pub fn pointer_child(path: &str, name: &str) -> String {
    format!("{path}/{}", name.replace('~', "~0").replace('/', "~1"))
}
