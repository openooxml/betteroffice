//! The text that shared workbooks store: JSON, equal to the byte in every release. A hidden door
//! between our own crates, not an API.
//!
//! Keys of cell formats and the fingerprint of a workbook are hashes of this text. The order of the
//! fields, their names and what is left out therefore never change.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::fmt::Write as _;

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

    /// The word in the field `kind` of the record that begins here, which is not taken.
    pub fn kind(&self) -> Result<String, String> {
        let mut kind = None;
        self.clone().record(|r, name| {
            if name != "kind" {
                return r.skip();
            }
            if kind.replace(r.str()?).is_some() {
                return Err("duplicate field `kind`".to_owned());
            }
            Ok(())
        })?;
        kind.ok_or_else(|| "missing field `kind`".to_owned())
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
        self.skip()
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
        None => format!("unknown {what} `{name}`"),
    }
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

whole_numbers!(u8, u16, u32, u64, usize, i32, i64);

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
        let places = |digits: &str| digits.split_once('.').map_or(0, |(_, places)| places.len());
        // between two equally short and equally near numbers the releases take the even digit
        let even = match shortest.split_once('e') {
            Some((digits, _)) => format!("{self:.*e}", places(digits)),
            None => format!("{self:.*}", places(&shortest)),
        };
        let number = if even.parse() == Ok(*self) {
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
}

impl ReadOldText for f64 {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let number = r.number()?;
        number
            .parse()
            .ok()
            .filter(|number: &f64| number.is_finite())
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

/// One table for a record: its fields in the order of the stored text. `omit` leaves a field out
/// while it has its default value; `default` and `omit` read a missing one as that value, `own` as
/// the record's. Fields that are not stored stand behind `without`, so a new one does not compile
/// until the table says what becomes of it. `write` in front makes the writer alone; `closed`
/// refuses fields the table does not have.
#[doc(hidden)]
#[macro_export]
macro_rules! old_text_record {
    (write $ty:ident {
        $($field:ident $name:literal $($rule:ident)?),+ $(,)?
    } $(without { $($left:ident),+ $(,)? })?) => {
        impl $crate::old_text::OldText for $ty {
            fn write_text(&self, out: &mut String) {
                let Self { $($field,)+ $($($left: _,)+)? } = self;
                let mut record = $crate::old_text::Record::new(out);
                $($crate::old_text_record!(@write record $field $name $($rule)?);)+
                record.end();
            }
        }
    };
    (closed $ty:ident { $($field:ident $name:literal $($rule:ident)?),+ $(,)? }) => {
        $crate::old_text_record!(write $ty { $($field $name $($rule)?,)+ });

        impl $crate::old_text::ReadOldText for $ty {
            fn read(r: &mut $crate::old_text::TextReader<'_>) -> Result<Self, String> {
                Ok($crate::old_text_fields!(closed r => $ty { $($field $name $($rule)?,)+ }))
            }
        }
    };
    (@write $record:ident $field:ident $name:literal omit) => {
        $record.field_unless_default($name, $field)
    };
    (@write $record:ident $field:ident $name:literal $($rule:ident)?) => {
        $record.field($name, $field)
    };
    ($ty:ident {
        $($field:ident $name:literal $($rule:ident)?),+ $(,)?
    } $(without { $($left:ident),+ $(,)? })?) => {
        $crate::old_text_record!(write $ty {
            $($field $name $($rule)?,)+
        } $(without { $($left),+ })?);

        impl $crate::old_text::ReadOldText for $ty {
            fn read(r: &mut $crate::old_text::TextReader<'_>) -> Result<Self, String> {
                Ok($crate::old_text_fields!(r => $ty {
                    $($field $name $($rule)?,)+
                } $(without { $($left),+ })?))
            }
        }
    };
}

/// The value that the record standing in the reader makes; an error leaves the function. `= read`
/// behind a name takes the value with that function, and then the field has to be there unless
/// `default` follows.
#[doc(hidden)]
#[macro_export]
macro_rules! old_text_fields {
    (closed $r:ident => $($table:tt)+) => {
        $crate::old_text_fields!(@read refuse_field $r => $($table)+)
    };
    (@read $other:ident $r:ident => $($ty:ident)::+ {
        $($field:ident $name:literal $(= $how:ident)? $($rule:ident)?),+ $(,)?
    } $(without { $($left:ident),+ $(,)? })?) => {{
        $(let mut $field = None;)+
        $r.record(|r, name| match name {
            $($name if $field.is_some() => {
                Err(concat!("duplicate field `", $name, "`").to_owned())
            }
            $name => {
                $field = Some($crate::old_text_fields!(@value r $($how)?)?);
                Ok(())
            })+
            _ => r.$other(name),
        })?;
        $($ty)::+ {
            $($field: $crate::old_text_fields!(@field $field $name [$($how)?] $($rule)?),)+
            $($($left: Default::default(),)+)?
        }
    }};
    (@value $r:ident) => {
        $crate::old_text::ReadOldText::read($r)
    };
    (@value $r:ident $how:ident) => {
        $how($r)
    };
    (@field $field:ident $name:literal []) => {
        $field
            .or_else($crate::old_text::ReadOldText::absent)
            .ok_or_else(|| concat!("missing field `", $name, "`").to_owned())?
    };
    (@field $field:ident $name:literal [$how:ident]) => {
        $field.ok_or_else(|| concat!("missing field `", $name, "`").to_owned())?
    };
    (@field $field:ident $name:literal [$($how:ident)?] own) => {
        $field.unwrap_or_else(|| Self::default().$field)
    };
    (@field $field:ident $name:literal [$($how:ident)?] $rule:ident) => {
        $field.unwrap_or_default()
    };
    ($r:ident => $($table:tt)+) => {
        $crate::old_text_fields!(@read skip_field $r => $($table)+)
    };
}

/// The words of a choice without values.
#[doc(hidden)]
#[macro_export]
macro_rules! old_text_words {
    ($ty:ident { $($variant:ident $name:literal),+ $(,)? }) => {
        impl $crate::old_text::OldText for $ty {
            fn write_text(&self, out: &mut String) {
                out.push_str(match self {
                    $(Self::$variant => concat!("\"", $name, "\"")),+
                });
            }
        }

        impl $crate::old_text::ReadOldText for $ty {
            fn read(r: &mut $crate::old_text::TextReader<'_>) -> Result<Self, String> {
                let word = r.str()?;
                match word.as_str() {
                    $($name => Ok(Self::$variant),)+
                    _ => Err($crate::old_text::unknown("variant", &word)),
                }
            }
        }
    };
}
