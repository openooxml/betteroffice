use super::*;
use serde::{Deserialize, Serialize, de::DeserializeOwned};

fn beside<T: ReadOldText + OldText + DeserializeOwned + Serialize>(text: &str) {
    let old = serde_json::from_str::<T>(text).map(|value| serde_json::to_string(&value).unwrap());
    let new = from_text::<T>(text).map(|value| to_text(&value));
    assert_eq!(new.ok(), old.ok(), "{text}");
}

fn value_beside(text: &str) {
    let old = serde_json::from_str::<serde_json::Value>(text);
    let new = from_text::<Value>(text);
    assert_eq!(new.is_ok(), old.is_ok(), "{text}");
    if let (Ok(old), Ok(new)) = (old, new) {
        assert_eq!(to_text(&new), old.to_string(), "{text}");
        assert_eq!(new.as_u64(), old.as_u64(), "{text}");
        assert_eq!(new.as_i64(), old.as_i64(), "{text}");
        assert_eq!(
            new.as_f64().map(f64::to_bits),
            old.as_f64().map(f64::to_bits),
            "{text}"
        );
    }
}

#[test]
fn numbers_keep_their_kind_and_sign() {
    for text in [
        "0",
        "-0",
        "0.0",
        "-0.0",
        "-0e5",
        "1.0",
        "1",
        "-1",
        "255",
        "256",
        "4294967296",
        "-9223372036854775808",
        "-9223372036854775809",
        "9223372036854775807",
        "9223372036854775808",
        "18446744073709551615",
        "18446744073709551616",
        "0.1",
        "1e21",
        "1.0000000596046448",
        "3.4028235e38",
        "1e39",
        "5e-324",
        "-1e-500",
        "1.7976931348623157e308",
        "1e309",
        "-1e999999999999",
        "1e-999999999999",
        "00",
        "-01",
        "+1",
        ".3",
        "0.",
        "1e",
        "1e+",
        "--2",
        "NaN",
        "Infinity",
        "",
        "2 3",
    ] {
        value_beside(text);
        beside::<u8>(text);
        beside::<u32>(text);
        beside::<i64>(text);
        beside::<u64>(text);
        beside::<f32>(text);
        beside::<f64>(text);
    }
}

fn float_beside<T: OldText + Serialize + ReadOldText + Copy + std::fmt::Debug>(number: T) {
    let text = serde_json::to_string(&number).unwrap();
    assert_eq!(to_text(&number), text, "{number:?}");
    if text != "null" {
        assert_eq!(to_text(&from_text::<T>(&text).unwrap()), text);
    }
}

#[test]
fn float_digits_match_at_boundaries_subnormals_and_ties() {
    for number in [
        0.0_f32,
        -0.0,
        0.1,
        f32::MIN_POSITIVE,
        f32::from_bits(1),
        f32::MAX,
        f32::NAN,
        f32::INFINITY,
        f32::NEG_INFINITY,
    ] {
        float_beside(number);
        assert_eq!(
            to_text(&Value::from(number)),
            serde_json::to_value(number).unwrap().to_string()
        );
    }
    for number in [
        0.0_f64,
        -0.0,
        0.1,
        f64::MIN_POSITIVE,
        f64::from_bits(1),
        f64::MAX,
        f64::NAN,
        f64::INFINITY,
        f64::NEG_INFINITY,
    ] {
        float_beside(number);
    }
    for power in -45..=38 {
        let n = format!("1e{power}").parse::<f32>().unwrap();
        for v in [n.next_down(), n, n.next_up()] {
            float_beside(v);
            float_beside(-v);
        }
    }
    for power in 1..32 {
        for part in (1_u16..1024).step_by(2) {
            float_beside(f32::from(part) / 2f32.powi(power));
        }
    }
    let mut bits = 1_u64;
    for _ in 0..20_000 {
        bits ^= bits << 13;
        bits ^= bits >> 7;
        bits ^= bits << 17;
        float_beside(f32::from_bits(bits as u32));
        float_beside(f64::from_bits(bits));
    }
}

#[test]
fn values_sort_keys_and_keep_the_last_entry() {
    for text in [
        r#" { "b": [], "a": 3, "\u0062": [{"x": -0, "x": true}, null]} "#,
        r#""\u0000\b\f\r\t\n\\\"\/\u007f""#,
        r#""\ud83d\ude00""#,
        r#""\ud83d""#,
        r#""\ud83d\ud83d""#,
        r#""\udc00""#,
        r#""\ude00\ud83d""#,
        r#""\ud800\u0061""#,
        r#""\u123""#,
        r#""\uZZZZ""#,
        r#""\é""#,
        r#""\"#,
        "\"\n\"",
        "\"abc",
        "[] []",
        r#"{"x":0,}"#,
        r#"{"x" 2}"#,
        r#"{"x":1e309,"x":2}"#,
        "[,]",
        "[1,]",
        "false!",
        r#"{"a":[true,"أهلاً",0.125,null],"🌱":{}}"#,
    ] {
        value_beside(text);
    }
    let text = r#"{"z":[0,255],"a":[1],"z":[2],"\"\\":[]}"#;
    beside::<BTreeMap<String, Box<Vec<u8>>>>(text);
    beside::<BTreeMap<String, Box<Vec<u8>>>>(r#"{"a":[256]}"#);
}

#[test]
fn a_value_is_built_as_serde_builds_it() {
    const NAME: &str = "named";
    let (text, none, list) = ("שלום \"1\"".to_owned(), None::<u32>, vec![0.5_f32, 0.1]);
    macro_rules! both {
        ($($json:tt)+) => {
            assert_eq!(json!($($json)+).to_string(), serde_json::json!($($json)+).to_string())
        };
    }
    both!(null);
    both!([]);
    both!({});
    both!(text.as_str());
    both!([
        1,
        -1,
        1.0,
        -0.0,
        f64::NAN,
        u64::MAX,
        i64::MIN,
        true,
        null,
        [],
        {},
        [[null],],
    ]);
    both!({
        "z": null,
        "a": { "list": list.clone(), "none": none, "some": Some(3_u8) },
        "a": [1, { "b": text.len() + 1 }, list.len()],
        (NAME): if text.is_empty() { "" } else { text.as_str() },
        NAME: text.chars().rev().collect::<String>(),
    });
}

#[test]
fn a_value_changes_in_place_as_serde_changes_it() {
    macro_rules! changed {
        ($($json:tt)+) => {{
            let mut value = $($json)+!({ "a": [1, { "b": "c" }], "n": null, "~/": { "0": 1 } });
            value["a"][1]["b"] = $($json)+!([true]);
            value["n"]["new"]["deep"] = $($json)+!(2);
            value["a"][0] = $($json)+!("first");
            *value.pointer_mut("/~0~1/0").unwrap() = $($json)+!(3);
            assert!(value.pointer_mut("/a/00").is_none() && value.pointer_mut("a").is_none());
            assert!(value.get_mut("a").unwrap().get_mut(2).is_none());
            let taken = value["a"][1].take();
            value.as_object_mut().unwrap().insert("taken".to_owned(), taken);
            value["a"].as_array_mut().unwrap().push($($json)+!(-4));
            let text = value.to_string();
            assert!(value["missing"]["deeper"][7].is_null());
            assert_eq!(value.to_string(), text);
            text
        }};
    }
    assert_eq!(changed!(json), changed!(serde_json::json));
}

#[test]
fn a_value_equals_what_serde_says_it_equals() {
    let texts = [
        "1",
        "1.0",
        "-1",
        "-1.0",
        "0",
        "0.0",
        "-0.0",
        "0.5",
        "9223372036854775807",
        "9223372036854775808",
        "9223372036854775808.0",
        "18446744073709551615",
        "1.8446744073709552e19",
        "-9223372036854775808",
        "-9223372036854775808.0",
        r#""1""#,
        "true",
        "null",
        "[1]",
        "[1.0]",
        r#"{"a":1}"#,
        r#"{"a":1.0}"#,
        r#"{"a":2,"a":1}"#,
        "{}",
    ];
    for left in texts {
        let (ours, serdes) = (from_text::<Value>(left).unwrap(), serde_value(left));
        for right in texts {
            let same = ours == from_text::<Value>(right).unwrap();
            assert_eq!(same, serdes == serde_value(right), "{left} {right}");
        }
        macro_rules! same {
            ($($other:expr),*) => {$(assert_eq!(ours == $other, serdes == $other, "{left}");)*};
        }
        same!(
            "1",
            *"1",
            "1".to_owned(),
            true,
            1,
            -1_i64,
            i64::MIN,
            1_u32,
            i64::MAX as u64 + 1,
            u64::MAX
        );
        for number in [0.5, 1.0, 0.0, -0.0, i64::MAX as f64, f64::NAN] {
            same!(number);
        }
    }
}

fn serde_value(text: &str) -> serde_json::Value {
    serde_json::from_str(text).unwrap()
}

#[test]
fn only_a_record_or_null_takes_a_name_and_only_a_list_a_place() {
    for text in [
        "null",
        "{}",
        r#"{"a":1}"#,
        "[]",
        "[1]",
        "true",
        "0",
        r#""a""#,
    ] {
        macro_rules! written {
            (mut $value:expr, $place:expr) => {{
                let mut value = $value;
                let write = std::panic::AssertUnwindSafe(|| {
                    let place = &mut value[$place];
                    std::mem::take(place).to_string()
                });
                let was = std::panic::catch_unwind(write).ok();
                (was, value.to_string())
            }};
            ($value:expr, $place:expr) => {{
                let value = $value;
                let write = std::panic::AssertUnwindSafe(|| {
                    assert!(value["missing"].is_null());
                    value[$place].is_null()
                });
                let was_null = std::panic::catch_unwind(write).ok();
                (was_null, value.to_string())
            }};
        }
        let (ours, serdes) = (from_text::<Value>(text).unwrap(), serde_value(text));
        assert_eq!(
            written!(ours.clone(), "b"),
            written!(serdes.clone(), "b"),
            "{text}"
        );
        assert_eq!(
            written!(ours.clone(), 0),
            written!(serdes.clone(), 0),
            "{text}"
        );
        assert_eq!(
            written!(mut ours.clone(), "b"),
            written!(mut serdes.clone(), "b"),
            "{text}"
        );
        assert_eq!(
            written!(mut ours.clone(), "a"),
            written!(mut serdes.clone(), "a"),
            "{text}"
        );
        assert_eq!(
            written!(mut ours.clone(), 0),
            written!(mut serdes.clone(), 0),
            "{text}"
        );
    }
}

#[test]
fn a_record_keeps_its_names_sorted_and_the_last_of_two() {
    macro_rules! built {
        ($map:ty, $($json:tt)+) => {{
            let mut record = <$map>::new();
            for (name, value) in [("b", 1), ("a", 2), ("ä", 3), ("B", 4), ("b", 5), ("", 6)] {
                record.insert(name.to_owned(), $($json)+!(value));
            }
            record.extend([("a".to_owned(), $($json)+!(7))]);
            let names: Vec<_> = record.keys().cloned().collect();
            (names, $($json)+!(record).to_string(), $($json)+!({ "z": 1, "y": 2, "z": 3 }).to_string())
        }};
    }
    let (names, text, twice) = built!(Map, json);
    assert_eq!(names, ["", "B", "a", "b", "ä"]);
    assert_eq!(
        (names, text, twice),
        built!(serde_json::Map<String, serde_json::Value>, serde_json::json)
    );
}

#[test]
fn depth_limit_counts_objects_and_arrays_together() {
    for depth in [1, 126, 127, 128, 129] {
        let mut text = String::from("0");
        for i in 0..depth {
            text = if i % 2 == 0 {
                format!("[{text}]")
            } else {
                format!(r#"{{"x":{text}}}"#)
            };
        }
        value_beside(&text);
        assert_eq!(read_whole(&text, |r| r.skip()).is_ok(), depth < 128);
    }
}

#[test]
fn pointers_and_paging_use_the_escaped_text() {
    let key = format!("~/~1🦀{}", "ح".repeat(75));
    let old = serde_json::json!({ &key: [{ "": "🍋" }, null] });
    let text = old.to_string();
    let value = from_text::<Value>(&text).unwrap();
    let child = pointer_child("", &key);
    for tail in ["", "/0", "/0/", "/1", "/2", "/+1", "/00", "/0/no"] {
        let path = format!("{child}{tail}");
        assert_eq!(
            value.pointer(&path).map(to_text),
            old.pointer(&path).map(ToString::to_string)
        );
    }
    assert_eq!(value.pointer(""), Some(&value));
    assert_eq!(value.pointer("missing slash"), None);
    assert_eq!(value.get(&key).unwrap().as_array().unwrap().len(), 2);
    assert_eq!(
        value.pointer(&format!("{child}/0/")).unwrap().as_str(),
        Some("🍋")
    );
    assert_eq!(
        unknown_full("field", &key),
        format!("unknown field `{key}`")
    );
    let items = vec!["a\n\"😀\u{1}مرحبا"; 1000];
    assert_eq!(
        utf16_len(&items),
        serde_json::to_string(&items)
            .unwrap()
            .encode_utf16()
            .count()
    );
}

#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct Request {
    id: u32,
    text: Option<String>,
    #[serde(default)]
    flag: bool,
}

impl OldText for Request {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        record.field("id", &self.id);
        record.field("text", &self.text);
        record.field("flag", &self.flag);
        record.end();
    }
}

impl ReadOldText for Request {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let (mut id, mut text, mut flag) = (None, None, None);
        r.fields(&["id", "text", "flag"], 2, |r, name| match name {
            "id" => r.field(name, &mut id),
            "text" => r.field(name, &mut text),
            "flag" => r.field(name, &mut flag),
            _ => Err(unknown_full("field", name)),
        })?;
        Ok(Self {
            id: id.ok_or("missing id")?,
            text: text.flatten(),
            flag: flag.unwrap_or_default(),
        })
    }
}

#[test]
fn direct_fields_detect_duplicates_even_after_null() {
    for text in [
        r#"{"id":1}"#,
        r#"{"text":null,"id":2}"#,
        r#"{"id":1,"\u0069d":2}"#,
        r#"{"id":1,"text":null,"text":"x"}"#,
        r#"{"extra":true,"id":0}"#,
        r#"{"flag":null,"id":1}"#,
        r#"{"text":"x"}"#,
        r#"[7,"א",true]"#,
        "[7,null]",
        "[7]",
        "[]",
        "[7,null,true,0]",
    ] {
        beside::<Request>(text);
    }
    let raw = r#"{"id":1,"id":2}"#;
    let value = from_text::<Value>(raw).unwrap();
    assert_eq!(from_text::<Request>(&to_text(&value)).unwrap().id, 2);
    assert!(from_text::<Request>(raw).is_err());
}

#[derive(Serialize, Deserialize)]
struct Known {
    id: u32,
}

impl OldText for Known {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        record.field("id", &self.id);
        record.end();
    }
}

impl ReadOldText for Known {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let mut id = None;
        r.fields(&["id"], 1, |r, name| match name {
            "id" => r.field(name, &mut id),
            _ => r.skip_field(name),
        })?;
        Ok(Self {
            id: id.ok_or("missing id")?,
        })
    }
}

#[test]
fn a_field_nobody_knows_is_skipped_however_deep_it_is() {
    let deep = format!("{}null{}", "[".repeat(100_000), "]".repeat(100_000));
    for field in [
        "null",
        "-1.5e400",
        r#""\ud800 \u05d0 \n""#,
        r#"{"\udfff":[42,true,{}],"k":[]}"#,
        r#"[ [ ] , { } , false ]"#,
        &deep,
        "nul",
        "01",
        "[0,]",
        "[1,2}",
        r#"{"x":0,}"#,
        r#"{"x" 0}"#,
        r#"{1:0}"#,
        r#""\ud80x""#,
        r#""\q""#,
        "\"a\nb\"",
        &deep[1..],
        "",
    ] {
        beside::<Known>(&format!(r#"{{"id":1,"later":{field}}}"#));
        beside::<Known>(&format!(r#"{{ "later" : {field} , "id":1}}"#));
    }
}

#[derive(Serialize, Deserialize)]
#[serde(untagged)]
enum Media {
    Bytes(Vec<u8>),
    Names(Vec<String>),
}

impl OldText for Media {
    fn write_text(&self, out: &mut String) {
        match self {
            Self::Bytes(values) => values.write_text(out),
            Self::Names(values) => values.write_text(out),
        }
    }
}

impl ReadOldText for Media {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        r.try_read()
            .map(Self::Bytes)
            .or_else(|_| Vec::read(r).map(Self::Names))
    }
}

#[derive(Serialize, Deserialize)]
struct Base {
    id: u32,
    #[serde(skip)]
    cached: bool,
}

impl Base {
    fn write_fields(&self, record: &mut Record<'_>) {
        record.field("id", &self.id);
    }
}

#[derive(Serialize, Deserialize)]
#[serde(tag = "type")]
enum Node {
    Shape {
        #[serde(flatten)]
        base: Base,
        data: Box<Media>,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        paths: Vec<f32>,
    },
    Empty,
}

impl OldText for Node {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        match self {
            Self::Shape { base, data, paths } => {
                record.field("type", "Shape");
                base.write_fields(&mut record);
                record.field("data", data);
                record.field_unless("paths", paths, Vec::is_empty);
            }
            Self::Empty => record.field("type", "Empty"),
        }
        record.end();
    }
}

impl ReadOldText for Node {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        match r.tag("type")?.as_str() {
            "Empty" => {
                r.skip()?;
                Ok(Self::Empty)
            }
            "Shape" => {
                let (mut id, mut data, mut paths) = (None, None, None);
                r.record(|r, name| match name {
                    "id" => r.field(name, &mut id),
                    "data" => r.field(name, &mut data),
                    "paths" => r.field(name, &mut paths),
                    _ => r.skip(),
                })?;
                Ok(Self::Shape {
                    base: Base {
                        id: id.ok_or("missing id")?,
                        cached: false,
                    },
                    data: data.ok_or("missing data")?,
                    paths: paths.unwrap_or_default(),
                })
            }
            other => Err(unknown_full("variant", other)),
        }
    }
}

#[test]
fn tagged_flattened_and_untagged_fields_preserve_wire_order() {
    for text in [
        r#"{"type":"Empty"}"#,
        r#"{"type":"Shape","id":9,"data":[0,255],"cached":true,"paths":[]}"#,
        r#"{"data":["text"],"paths":[0.1,-0],"id":1,"type":"Shape"}"#,
        r#"{"type":"Shape","id":0,"data":[],"type":"Empty"}"#,
        r#"{"type":"Shape","id":1,"data":[256]}"#,
        r#"{"type":"Shape","id":1,"data":[1,"two"]}"#,
        r#"{"type":"Unknown"}"#,
        r#"{"id":1}"#,
    ] {
        beside::<Node>(text);
    }
    let text = r#"{"type":"Shape","id":1,"data":[1]}"#;
    let Node::Shape { base, .. } = from_text::<Node>(text).unwrap() else {
        panic!()
    };
    assert!(!base.cached);
    assert_eq!(to_text(&from_text::<Node>(text).unwrap()), text);
    assert_eq!(
        to_text(&from_text::<Value>(text).unwrap()),
        r#"{"data":[1],"id":1,"type":"Shape"}"#
    );
}
