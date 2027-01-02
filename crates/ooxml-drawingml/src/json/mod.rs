//! JSON read and written as every release does it, to the byte. Shared workbooks store this text, and
//! the keys of cell formats and the fingerprint of a workbook are hashes of it, so the spelling of a
//! value never changes. A hidden door between our own crates, not an API, but for [`Value`], which
//! docx-edit exports.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::fmt::Write as _;

mod macros;
mod value;
pub use crate::__json as json;
pub use value::{Map, Place, Value, pointer_child};

#[cfg(test)]
mod tests;

/// Lists and records that lie this deep in each other are refused.
const MAX_DEPTH: usize = 128;

/// How much text [`OldText::feed`] gathers before it hands it on.
const PART_BYTES: usize = 4096;

/// A value with a place in the stored text.
pub trait OldText {
    fn write_text(&self, out: &mut String);

    /// Hands the text to `take` until it wants no more. A long list goes in parts, so it never lies
    /// in memory as a whole.
    fn feed(&self, take: &mut dyn FnMut(&str) -> bool) {
        take(&to_text(self));
    }
}

/// A value that is read back from the stored text.
pub trait ReadOldText: Sized {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String>;

    /// What a field reads as when the text does not have it.
    fn absent() -> Option<Self> {
        None
    }
}

pub fn to_text<T: OldText + ?Sized>(value: &T) -> String {
    let mut out = String::new();
    value.write_text(&mut out);
    out
}

pub fn utf16_len<T: OldText + ?Sized>(value: &T) -> usize {
    let mut len = 0;
    value.feed(&mut |part| {
        len += part.encode_utf16().count();
        true
    });
    len
}

/// The text of a value somebody just made, refused when it reads back as another one.
pub fn to_checked_text<T: OldText + ReadOldText + PartialEq>(value: &T) -> Result<String, String> {
    let text = to_text(value);
    if from_text::<T>(&text)? != *value {
        return Err("the stored text reads back otherwise".to_owned());
    }
    Ok(text)
}

pub fn from_text<T: ReadOldText>(text: &str) -> Result<T, String> {
    read_whole(text, T::read)
}

/// What `read` makes of `text`, which holds nothing behind it.
pub fn read_whole<T>(
    text: &str,
    read: impl FnOnce(&mut TextReader<'_>) -> Result<T, String>,
) -> Result<T, String> {
    let mut r = TextReader::new(text);
    let value = read(&mut r)?;
    r.end()?;
    Ok(value)
}

/// Writes the fields of one record.
pub struct Record<'a> {
    out: &'a mut String,
    empty: bool,
}

impl<'a> Record<'a> {
    pub fn new(out: &'a mut String) -> Self {
        out.push('{');
        Self { out, empty: true }
    }

    pub fn field<T: OldText + ?Sized>(&mut self, name: &str, value: &T) {
        value.write_text(self.named(name));
    }

    pub fn field_unless<T: OldText + ?Sized>(
        &mut self,
        name: &str,
        value: &T,
        omit: impl FnOnce(&T) -> bool,
    ) {
        if !omit(value) {
            self.field(name, value);
        }
    }

    pub fn field_unless_default<T: OldText + Default + PartialEq>(
        &mut self,
        name: &str,
        value: &T,
    ) {
        if *value != T::default() {
            self.field(name, value);
        }
    }

    /// The text, just after `name`.
    pub fn named(&mut self, name: &str) -> &mut String {
        if !std::mem::take(&mut self.empty) {
            self.out.push(',');
        }
        write_str(name, self.out);
        self.out.push(':');
        self.out
    }

    pub fn end(self) {
        self.out.push('}');
    }
}

fn write_entries<E>(
    [open, close]: [char; 2],
    entries: impl IntoIterator<Item = E>,
    write: impl Fn(E, &mut String),
    out: &mut String,
) {
    out.push(open);
    for (index, entry) in entries.into_iter().enumerate() {
        if index > 0 {
            out.push(',');
        }
        write(entry, out);
    }
    out.push(close);
}

fn feed_entries<E>(
    [open, close]: [char; 2],
    entries: impl IntoIterator<Item = E>,
    write: impl Fn(E, &mut String),
    take: &mut dyn FnMut(&str) -> bool,
) {
    let mut part = String::from(open);
    for (index, entry) in entries.into_iter().enumerate() {
        if index > 0 {
            part.push(',');
        }
        write(entry, &mut part);
        if part.len() >= PART_BYTES {
            if !take(&part) {
                return;
            }
            part.clear();
        }
    }
    part.push(close);
    take(&part);
}

pub fn write_list<T: OldText>(values: impl IntoIterator<Item = T>, out: &mut String) {
    write_entries(['[', ']'], values, |value, out| value.write_text(out), out);
}

fn write_str(text: &str, out: &mut String) {
    out.push('"');
    let mut plain = 0;
    for (at, byte) in text.bytes().enumerate() {
        if byte >= b' ' && byte != b'"' && byte != b'\\' {
            continue;
        }
        out.push_str(&text[plain..at]);
        plain = at + 1;
        match byte {
            b'"' => out.push_str("\\\""),
            b'\\' => out.push_str("\\\\"),
            0x8 => out.push_str("\\b"),
            0xc => out.push_str("\\f"),
            b'\n' => out.push_str("\\n"),
            b'\r' => out.push_str("\\r"),
            b'\t' => out.push_str("\\t"),
            _ => write!(out, "\\u{byte:04x}").expect("text"),
        }
    }
    out.push_str(&text[plain..]);
    out.push('"');
}

/// Reads the stored text, in any order of the fields and with space between its parts.
#[derive(Clone)]
pub struct TextReader<'a> {
    text: &'a str,
    at: usize,
    depth: usize,
}

impl<'a> TextReader<'a> {
    pub fn new(text: &'a str) -> Self {
        Self {
            text,
            at: 0,
            depth: 0,
        }
    }

    /// Refuses whatever follows the value.
    pub fn end(&mut self) -> Result<(), String> {
        match self.peek() {
            None => Ok(()),
            Some(_) => Err(self.wrong("trailing characters")),
        }
    }

    fn wrong(&self, what: &str) -> String {
        format!("{what} at byte {}", self.at)
    }

    fn peek(&mut self) -> Option<u8> {
        let rest = &self.text.as_bytes()[self.at..];
        let space = rest
            .iter()
            .take_while(|byte| matches!(byte, b' ' | b'\n' | b'\r' | b'\t'))
            .count();
        self.at += space;
        rest.get(space).copied()
    }

    fn take(&mut self, byte: u8) -> bool {
        let found = self.peek() == Some(byte);
        self.at += usize::from(found);
        found
    }

    fn expect(&mut self, byte: u8) -> Result<(), String> {
        if self.take(byte) {
            return Ok(());
        }
        Err(self.wrong(&format!("expected `{}`", byte as char)))
    }

    /// Takes `word` when it stands here as a whole.
    fn word(&mut self, word: &str) -> bool {
        self.peek();
        let found = self.text[self.at..].starts_with(word);
        if found {
            self.at += word.len();
        }
        found
    }

    fn open(&mut self, byte: u8) -> Result<(), String> {
        self.expect(byte)?;
        self.depth += 1;
        if self.depth >= MAX_DEPTH {
            return Err(self.wrong("recursion limit exceeded"));
        }
        Ok(())
    }

    pub fn is_text(&mut self) -> bool {
        self.peek() == Some(b'"')
    }

    /// Takes the word that stands for nothing.
    pub fn null(&mut self) -> bool {
        self.word("null")
    }

    /// Hands every entry of a list to `read`.
    pub fn list(
        &mut self,
        mut read: impl FnMut(&mut Self) -> Result<(), String>,
    ) -> Result<(), String> {
        self.open(b'[')?;
        if !self.take(b']') {
            loop {
                read(self)?;
                if !self.take(b',') {
                    self.expect(b']')?;
                    break;
                }
            }
        }
        self.depth -= 1;
        Ok(())
    }

    /// Hands every field of a record to `read`, which takes its value.
    pub fn record(
        &mut self,
        mut read: impl FnMut(&mut Self, &str) -> Result<(), String>,
    ) -> Result<(), String> {
        self.open(b'{')?;
        if !self.take(b'}') {
            loop {
                let name = self.text()?;
                self.expect(b':')?;
                read(self, &name)?;
                if !self.take(b',') {
                    self.expect(b'}')?;
                    break;
                }
            }
        }
        self.depth -= 1;
        Ok(())
    }

    /// Positional input must reach the last field without a default.
    pub fn fields(
        &mut self,
        names: &[&str],
        required_len: usize,
        mut read: impl FnMut(&mut Self, &str) -> Result<(), String>,
    ) -> Result<(), String> {
        if self.peek() != Some(b'[') {
            return self.record(read);
        }
        let mut index = 0;
        self.list(|r| {
            let name = names.get(index).ok_or_else(|| r.wrong("too many fields"))?;
            index += 1;
            read(r, name)
        })?;
        if index < required_len {
            return Err(self.wrong("too few fields"));
        }
        Ok(())
    }

    pub fn field<T: ReadOldText>(
        &mut self,
        name: &str,
        slot: &mut Option<T>,
    ) -> Result<(), String> {
        if slot.is_some() {
            return Err(format!("duplicate field `{name}`"));
        }
        *slot = Some(T::read(self)?);
        Ok(())
    }

    /// Leaves the reader in place on failure.
    pub fn try_read<T: ReadOldText>(&mut self) -> Result<T, String> {
        let mut candidate = self.clone();
        let value = T::read(&mut candidate)?;
        *self = candidate;
        Ok(value)
    }

    pub fn kind(&self) -> Result<String, String> {
        self.tag("kind")
    }

    pub fn tag(&self, key: &str) -> Result<String, String> {
        let mut tag = None;
        self.clone().record(|r, name| {
            if name != key {
                return r.skip();
            }
            if tag.replace(r.str()?).is_some() {
                return Err(format!("duplicate field `{key}`"));
            }
            Ok(())
        })?;
        tag.ok_or_else(|| format!("missing field `{key}`"))
    }

    pub fn skip(&mut self) -> Result<(), String> {
        match self.peek() {
            Some(b'{') => self.record(|r, _| r.skip()),
            Some(b'[') => self.list(Self::skip),
            Some(b'"') => self.text().map(drop),
            Some(b't' | b'f') => bool::read(self).map(drop),
            Some(b'n') => Option::<bool>::read(self).map(drop),
            _ => self.number().map(drop),
        }
    }

    /// For records that may hold more than we know.
    pub fn skip_field(&mut self, _: &str) -> Result<(), String> {
        let mut ends = Vec::new();
        loop {
            match self.peek() {
                Some(open @ (b'{' | b'[')) => {
                    self.at += 1;
                    let end = if open == b'{' { b'}' } else { b']' };
                    if !self.take(end) {
                        ends.push(end);
                        if end == b'}' {
                            self.skip_string()?;
                            self.expect(b':')?;
                        }
                        continue;
                    }
                }
                Some(b'"') => self.skip_string()?,
                Some(b't' | b'f') => {
                    bool::read(self)?;
                }
                Some(b'n') if self.null() => {}
                _ => {
                    self.number()?;
                }
            }
            loop {
                let Some(&end) = ends.last() else {
                    return Ok(());
                };
                if self.take(end) {
                    ends.pop();
                } else {
                    self.expect(b',')?;
                    if end == b'}' {
                        self.skip_string()?;
                        self.expect(b':')?;
                    }
                    break;
                }
            }
        }
    }

    fn skip_string(&mut self) -> Result<(), String> {
        self.expect(b'"')?;
        loop {
            match self.text.as_bytes().get(self.at).copied() {
                Some(b'"') => {
                    self.at += 1;
                    return Ok(());
                }
                Some(b'\\') => {
                    self.at += 1;
                    if self.text.as_bytes().get(self.at) == Some(&b'u') {
                        self.at += 1;
                        self.hex()?;
                    } else {
                        self.escaped()?;
                    }
                }
                None | Some(0..=0x1f) => return Err(self.wrong("expected a string")),
                _ => self.at += 1,
            }
        }
    }

    /// For records that may not.
    pub fn refuse_field(&mut self, name: &str) -> Result<(), String> {
        Err(unknown("field", name))
    }

    pub fn str(&mut self) -> Result<String, String> {
        self.text().map(Cow::into_owned)
    }

    fn text(&mut self) -> Result<Cow<'a, str>, String> {
        self.expect(b'"')?;
        let text: &'a str = self.text;
        let mut out = Cow::Borrowed("");
        loop {
            let rest = &text[self.at..];
            let plain = rest
                .bytes()
                .take_while(|byte| !matches!(byte, b'"' | b'\\' | 0..=0x1f))
                .count();
            if out.is_empty() {
                out = Cow::Borrowed(&rest[..plain]);
            } else {
                out.to_mut().push_str(&rest[..plain]);
            }
            self.at += plain + 1;
            match rest.as_bytes().get(plain) {
                Some(b'"') => return Ok(out),
                Some(b'\\') => {
                    let character = self.escaped()?;
                    out.to_mut().push(character);
                }
                _ => return Err(self.wrong("unfinished text or control character in it")),
            }
        }
    }

    fn escaped(&mut self) -> Result<char, String> {
        let byte = self.text.as_bytes().get(self.at).copied();
        self.at += 1;
        Ok(match byte {
            Some(byte @ (b'"' | b'\\' | b'/')) => byte as char,
            Some(b'b') => '\u{8}',
            Some(b'f') => '\u{c}',
            Some(b'n') => '\n',
            Some(b'r') => '\r',
            Some(b't') => '\t',
            Some(b'u') => {
                let first = self.hex()?;
                let both = if (0xd800..0xdc00).contains(&first) {
                    if !self.text[self.at..].starts_with("\\u") {
                        return Err(self.wrong("half a character"));
                    }
                    self.at += 2;
                    let second = self.hex()?;
                    if !(0xdc00..0xe000).contains(&second) {
                        return Err(self.wrong("half a character"));
                    }
                    0x10000 + ((first - 0xd800) << 10) + (second - 0xdc00)
                } else {
                    first
                };
                char::from_u32(both).ok_or_else(|| self.wrong("half a character"))?
            }
            _ => return Err(self.wrong("invalid escape")),
        })
    }

    fn hex(&mut self) -> Result<u32, String> {
        let digits = self.text.as_bytes().get(self.at..self.at + 4);
        let value = digits.and_then(|digits| {
            digits.iter().try_fold(0, |value, digit| {
                (*digit as char)
                    .to_digit(16)
                    .map(|digit| value * 16 + digit)
            })
        });
        self.at += 4;
        value.ok_or_else(|| self.wrong("invalid escape"))
    }

    /// The number that stands here, in the spelling JSON allows.
    fn number(&mut self) -> Result<&'a str, String> {
        self.peek();
        let text: &'a str = self.text;
        let rest = &text[self.at..];
        let bytes = rest.as_bytes();
        let digits = |from: usize| {
            bytes[from..]
                .iter()
                .take_while(|b| b.is_ascii_digit())
                .count()
        };
        let sign = usize::from(bytes.first() == Some(&b'-'));
        let whole = digits(sign);
        let mut end = sign + whole;
        let leading_zero = whole > 1 && bytes[sign] == b'0';
        let mut wrong = whole == 0 || leading_zero;
        if bytes.get(end) == Some(&b'.') {
            let part = digits(end + 1);
            wrong |= part == 0;
            end += 1 + part;
        }
        if matches!(bytes.get(end), Some(b'e' | b'E')) {
            let signed = usize::from(matches!(bytes.get(end + 1), Some(b'+' | b'-')));
            let part = digits(end + 1 + signed);
            wrong |= part == 0;
            end += 1 + signed + part;
        }
        if wrong {
            return Err(self.wrong("expected a number"));
        }
        self.at += end;
        Ok(&rest[..end])
    }
}

impl<T: OldText + ?Sized> OldText for &T {
    fn write_text(&self, out: &mut String) {
        (**self).write_text(out);
    }
}

impl<T: OldText + ?Sized> OldText for Box<T> {
    fn write_text(&self, out: &mut String) {
        (**self).write_text(out);
    }
}

impl<T: ReadOldText> ReadOldText for Box<T> {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        T::read(r).map(Box::new)
    }
}

impl<T: OldText + Clone> OldText for Cow<'_, T> {
    fn write_text(&self, out: &mut String) {
        (**self).write_text(out);
    }
}

impl OldText for str {
    fn write_text(&self, out: &mut String) {
        write_str(self, out);
    }
}

impl OldText for String {
    fn write_text(&self, out: &mut String) {
        write_str(self, out);
    }
}

impl ReadOldText for String {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        r.str()
    }
}

impl OldText for bool {
    fn write_text(&self, out: &mut String) {
        out.push_str(if *self { "true" } else { "false" });
    }
}

impl ReadOldText for bool {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        if r.word("true") {
            return Ok(true);
        }
        if r.word("false") {
            return Ok(false);
        }
        Err(r.wrong("expected true or false"))
    }
}

/// Names what somebody else's text says, cut short where it is long.
pub fn unknown(what: &str, name: &str) -> String {
    match name.char_indices().nth(60) {
        Some((end, _)) => format!("unknown {what} `{}…`", &name[..end]),
        None => unknown_full(what, name),
    }
}

pub fn unknown_full(what: &str, name: &str) -> String {
    format!("unknown {what} `{name}`")
}

macro_rules! whole_numbers {
    ($($ty:ty),+) => {$(
        impl OldText for $ty {
            fn write_text(&self, out: &mut String) {
                write!(out, "{self}").expect("text");
            }
        }

        impl ReadOldText for $ty {
            fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
                let number = r.number()?;
                // "-0" is a number with a fraction to every release
                number
                    .parse()
                    .ok()
                    .filter(|_| number != "-0")
                    .ok_or_else(|| r.wrong(concat!("expected ", stringify!($ty))))
            }
        }
    )+};
}

whole_numbers!(u8, u16, u32, u64, usize, i8, i16, i32, i64, isize);

impl OldText for f64 {
    fn write_text(&self, out: &mut String) {
        if !self.is_finite() {
            return out.push_str("null");
        }
        // the one range where the releases write digits and `Debug` an exponent
        let shortest = if (1e-5..1e-4).contains(&self.abs()) {
            format!("{self}")
        } else {
            format!("{self:?}")
        };
        write_float(*self, shortest, out);
    }
}

impl OldText for f32 {
    fn write_text(&self, out: &mut String) {
        if !self.is_finite() {
            return out.push_str("null");
        }
        let shortest = if (1e-6..1e-4).contains(&self.abs()) {
            format!("{self}")
        } else if self.abs() >= 1e13 {
            format!("{self:e}")
        } else {
            format!("{self:?}")
        };
        if shortest.ends_with(".0") {
            return out.push_str(&shortest);
        }
        write_float(*self, shortest, out);
    }
}

fn write_float<T>(value: T, shortest: String, out: &mut String)
where
    T: std::fmt::Display + std::fmt::LowerExp + std::str::FromStr + PartialEq,
{
    let places = |digits: &str| digits.split_once('.').map_or(0, |(_, places)| places.len());
    // Between two equally short and equally near numbers the releases take the even digit.
    let even = match shortest.split_once('e') {
        Some((digits, _)) => format!("{value:.*e}", places(digits)),
        None => format!("{value:.*}", places(&shortest)),
    };
    let number = if even.parse().ok() == Some(value) {
        even
    } else {
        shortest
    };
    match number.split_once('e') {
        Some((digits, power)) if !power.starts_with('-') => {
            write!(out, "{digits}e+{power}").expect("text");
        }
        _ => out.push_str(&number),
    }
}

impl ReadOldText for f64 {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        r.number()?
            .parse::<f64>()
            .ok()
            .filter(|number| number.is_finite())
            .ok_or_else(|| r.wrong("number out of range"))
    }
}

impl ReadOldText for f32 {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        r.number()?
            .parse::<f32>()
            .ok()
            .filter(|number| number.is_finite())
            .ok_or_else(|| r.wrong("number out of range"))
    }
}

impl<T: OldText> OldText for Option<T> {
    fn write_text(&self, out: &mut String) {
        match self {
            Some(value) => value.write_text(out),
            None => out.push_str("null"),
        }
    }
}

impl<T: ReadOldText> ReadOldText for Option<T> {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        if r.null() {
            return Ok(None);
        }
        T::read(r).map(Some)
    }

    fn absent() -> Option<Self> {
        Some(None)
    }
}

impl<T: OldText> OldText for [T] {
    fn write_text(&self, out: &mut String) {
        write_list(self, out);
    }

    fn feed(&self, take: &mut dyn FnMut(&str) -> bool) {
        feed_entries(['[', ']'], self, |value, out| value.write_text(out), take);
    }
}

impl<T: OldText> OldText for Vec<T> {
    fn write_text(&self, out: &mut String) {
        self.as_slice().write_text(out);
    }

    fn feed(&self, take: &mut dyn FnMut(&str) -> bool) {
        self.as_slice().feed(take);
    }
}

impl<T: ReadOldText> ReadOldText for Vec<T> {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let mut values = Vec::new();
        r.list(|r| {
            values.push(T::read(r)?);
            Ok(())
        })?;
        Ok(values)
    }
}

impl<T: OldText, const N: usize> OldText for [T; N] {
    fn write_text(&self, out: &mut String) {
        self.as_slice().write_text(out);
    }
}

impl<T: ReadOldText, const N: usize> ReadOldText for [T; N] {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let values = Vec::read(r)?;
        values
            .try_into()
            .map_err(|_| r.wrong(&format!("expected {N} entries")))
    }
}

impl<A: OldText, B: OldText> OldText for (A, B) {
    fn write_text(&self, out: &mut String) {
        out.push('[');
        self.0.write_text(out);
        out.push(',');
        self.1.write_text(out);
        out.push(']');
    }
}

impl<A: ReadOldText, B: ReadOldText> ReadOldText for (A, B) {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        r.open(b'[')?;
        let first = A::read(r)?;
        r.expect(b',')?;
        let second = B::read(r)?;
        r.expect(b']')?;
        r.depth -= 1;
        Ok((first, second))
    }
}

fn write_named<V: OldText>((name, value): (&u32, &V), out: &mut String) {
    write!(out, "\"{name}\":").expect("text");
    value.write_text(out);
}

/// Numbers stand as text where they name an entry.
impl<V: OldText> OldText for BTreeMap<u32, V> {
    fn write_text(&self, out: &mut String) {
        write_entries(['{', '}'], self, write_named, out);
    }

    fn feed(&self, take: &mut dyn FnMut(&str) -> bool) {
        feed_entries(['{', '}'], self, write_named, take);
    }
}

impl<V: ReadOldText> ReadOldText for BTreeMap<u32, V> {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let mut map = BTreeMap::new();
        r.record(|r, name| {
            if !name.bytes().all(|byte| byte.is_ascii_digit()) {
                return Err(format!("expected a number in quotes, not `{name}`"));
            }
            let key = from_text::<u32>(name)?;
            map.insert(key, V::read(r)?);
            Ok(())
        })?;
        Ok(map)
    }
}

impl<V: OldText> OldText for BTreeMap<String, V> {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        for (name, value) in self {
            record.field(name, value);
        }
        record.end();
    }
}

impl<V: ReadOldText> ReadOldText for BTreeMap<String, V> {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let mut map = BTreeMap::new();
        r.record(|r, name| {
            map.insert(name.to_owned(), V::read(r)?);
            Ok(())
        })?;
        Ok(map)
    }
}
