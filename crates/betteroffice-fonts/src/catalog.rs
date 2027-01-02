use std::collections::BTreeMap;
use std::sync::OnceLock;

use crate::FontPack;
use crate::json::Reader;

#[derive(Clone, Debug, Eq, PartialEq)]
#[cfg_attr(test, derive(serde::Deserialize))]
#[cfg_attr(test, serde(rename_all = "camelCase"))]
pub struct BundledFontFace {
    pub pack: FontPack,
    pub file: String,
    pub family: String,
    pub weight: u16,
    pub style: String,
    pub metric_compat_with: Option<String>,
    pub script: Option<String>,
    pub byte_length: usize,
    pub version: String,
    pub codec: String,
    pub dict: Option<String>,
    pub encoded_length: usize,
}

#[derive(Debug)]
#[cfg_attr(test, derive(serde::Deserialize))]
#[cfg_attr(test, serde(rename_all = "camelCase"))]
pub struct WidthMatchedSubstitute {
    pub family: String,
    pub digit_advances: BTreeMap<String, f64>,
}

#[derive(Clone, Debug, Eq, PartialEq)]
#[cfg_attr(test, derive(serde::Deserialize))]
pub struct WordFamilySubstitute {
    pub remote: Option<String>,
    pub generic: String,
}

#[derive(Debug)]
#[cfg_attr(test, derive(serde::Deserialize))]
pub struct LastResortFamilies {
    pub sans: String,
    pub serif: String,
    pub mono: String,
}

#[derive(Debug)]
#[cfg_attr(test, derive(serde::Deserialize))]
#[cfg_attr(test, serde(rename_all = "camelCase"))]
pub struct Catalog {
    pub faces: Vec<BundledFontFace>,
    pub word_family_aliases: BTreeMap<String, String>,
    pub word_family_substitutes: BTreeMap<String, WordFamilySubstitute>,
    pub unvendored_noto_serif: BTreeMap<String, String>,
    pub lighter_than_regular: Vec<String>,
    pub heavier_than_regular: Vec<String>,
    pub serif_markers: Vec<String>,
    pub serif_exclusion_pattern: String,
    pub mono_markers: Vec<String>,
    pub mono_pattern: String,
    pub width_matched_substitutes: BTreeMap<String, WidthMatchedSubstitute>,
    pub emulated_symbol_families: Vec<String>,
    pub script_fallback_order: BTreeMap<String, Vec<String>>,
    pub requested_family_script_fallback: BTreeMap<String, BTreeMap<String, String>>,
    pub last_resort_families: BTreeMap<String, LastResortFamilies>,
    pub glyph_fallback_families: Vec<String>,
}

pub fn catalog() -> &'static Catalog {
    static CATALOG: OnceLock<Catalog> = OnceLock::new();
    CATALOG.get_or_init(|| {
        let data = Value::parse(include_bytes!("../data/catalog.json"))
            .expect("valid bundled font catalog");
        let fields = data.object();
        Catalog {
            faces: fields["faces"].list(|value| {
                let face = value.object();
                BundledFontFace {
                    pack: match face["pack"].text().unwrap() {
                        "latin" => FontPack::Latin,
                        "intl" => FontPack::Intl,
                        "cjk" => FontPack::Cjk,
                        _ => panic!("unknown font pack"),
                    },
                    file: face["file"].string(),
                    family: face["family"].string(),
                    weight: face["weight"].number(),
                    style: face["style"].string(),
                    metric_compat_with: optional(face, "metricCompatWith"),
                    script: optional(face, "script"),
                    byte_length: face["byteLength"].number(),
                    version: face["version"].string(),
                    codec: face["codec"].string(),
                    dict: optional(face, "dict"),
                    encoded_length: face["encodedLength"].number(),
                }
            }),
            word_family_aliases: fields["wordFamilyAliases"].map(Value::string),
            word_family_substitutes: fields["wordFamilySubstitutes"].map(|value| {
                let entry = value.object();
                WordFamilySubstitute {
                    remote: optional(entry, "remote"),
                    generic: entry["generic"].string(),
                }
            }),
            unvendored_noto_serif: fields["unvendoredNotoSerif"].map(Value::string),
            lighter_than_regular: fields["lighterThanRegular"].list(Value::string),
            heavier_than_regular: fields["heavierThanRegular"].list(Value::string),
            serif_markers: fields["serifMarkers"].list(Value::string),
            serif_exclusion_pattern: fields["serifExclusionPattern"].string(),
            mono_markers: fields["monoMarkers"].list(Value::string),
            mono_pattern: fields["monoPattern"].string(),
            width_matched_substitutes: fields["widthMatchedSubstitutes"].map(|value| {
                let entry = value.object();
                WidthMatchedSubstitute {
                    family: entry["family"].string(),
                    digit_advances: entry["digitAdvances"].map(Value::number),
                }
            }),
            emulated_symbol_families: fields["emulatedSymbolFamilies"].list(Value::string),
            script_fallback_order: fields["scriptFallbackOrder"].map(|v| v.list(Value::string)),
            requested_family_script_fallback: fields["requestedFamilyScriptFallback"]
                .map(|v| v.map(Value::string)),
            last_resort_families: fields["lastResortFamilies"].map(|value| {
                let entry = value.object();
                LastResortFamilies {
                    sans: entry["sans"].string(),
                    serif: entry["serif"].string(),
                    mono: entry["mono"].string(),
                }
            }),
            glyph_fallback_families: fields["glyphFallbackFamilies"].list(Value::string),
        }
    })
}

pub(crate) fn manifest_version(bytes: &[u8]) -> Result<Option<String>, String> {
    Ok(match Value::parse(bytes)? {
        Value::Object(fields) => optional(&fields, "version"),
        _ => None,
    })
}

fn optional(fields: &BTreeMap<String, Value>, key: &str) -> Option<String> {
    fields.get(key)?.text().map(str::to_owned)
}

enum Value {
    Object(BTreeMap<String, Self>),
    List(Vec<Self>),
    String(String),
    Number(String),
    Other,
}

impl Value {
    fn parse(bytes: &[u8]) -> Result<Self, String> {
        let mut reader = Reader::new(bytes);
        let value = Self::read(&mut reader)?;
        reader.finish()?;
        Ok(value)
    }

    fn read(reader: &mut Reader<'_>) -> Result<Self, String> {
        Ok(match reader.peek() {
            Some(b'{') => {
                let mut fields = BTreeMap::new();
                reader.entries(|reader, key| {
                    reader.colon()?;
                    fields.insert(key.unwrap(), Self::read(reader)?);
                    Ok(())
                })?;
                Self::Object(fields)
            }
            Some(b'[') => {
                let mut items = Vec::new();
                reader.entries(|reader, _| {
                    items.push(Self::read(reader)?);
                    Ok(())
                })?;
                Self::List(items)
            }
            Some(b'"') => Self::String(reader.string()?),
            _ => match reader.literal()? {
                "true" | "false" | "null" => Self::Other,
                number if number.parse::<f64>().is_ok_and(f64::is_finite) => {
                    Self::Number(number.to_owned())
                }
                _ => return Err(reader.error("number out of range")),
            },
        })
    }

    fn text(&self) -> Option<&str> {
        match self {
            Self::String(text) => Some(text),
            _ => None,
        }
    }

    fn string(&self) -> String {
        self.text().expect("catalog string").to_owned()
    }

    fn number<T: std::str::FromStr>(&self) -> T {
        match self {
            Self::Number(value) => value.parse().ok().expect("valid catalog number"),
            _ => panic!("expected catalog number"),
        }
    }

    fn object(&self) -> &BTreeMap<String, Self> {
        match self {
            Self::Object(fields) => fields,
            _ => panic!("expected catalog object"),
        }
    }

    fn list<T>(&self, read: fn(&Self) -> T) -> Vec<T> {
        match self {
            Self::List(items) => items.iter().map(read).collect(),
            _ => panic!("expected catalog list"),
        }
    }

    fn map<T>(&self, read: fn(&Self) -> T) -> BTreeMap<String, T> {
        self.object()
            .iter()
            .map(|(key, value)| (key.clone(), read(value)))
            .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_catalog_entry_matches_the_export() {
        let old: Catalog = serde_json::from_str(include_str!("../data/catalog.json")).unwrap();
        assert_eq!(format!("{old:?}"), format!("{:?}", catalog()));
    }

    #[test]
    fn installed_manifest_versions_and_errors_match() {
        for bytes in [
            br#"{"version":"old","version":"new"}"#.as_slice(),
            br#"{"nested":{"version":"other"},"ver\u0073ion":"a\ud83d\udc1d"}"#,
            br#"{"version":null}"#,
            br#"{"version":"\u12z4"}"#,
            br#"{"version":"\ud800"#,
            br#"{"version":"ok","#,
            br#"{"version":0.4}"#,
            br#"{"version":"ok","extra": [true, false, {}, null, -0.5e+2]}"#,
            br#"{"version":"ok","broken":}"#,
            br#"{"version":"ok",}"#,
            br#"{"version":"\ud800"}"#,
            br#"{"version":"\udfff"}"#,
            br#"{"version":"\z"}"#,
            br#"{"other": 1e500}"#,
            br#"{"other": 01}"#,
            br#"{"version": "x"}!"#,
            b"[]{",
            b"[]",
            b"null",
            b"not json",
            b"{\n",
            b"",
        ] {
            let old = serde_json::from_slice::<serde_json::Value>(bytes)
                .map(|v| v["version"].as_str().map(str::to_owned))
                .map_err(|error| error.to_string());
            assert_eq!(manifest_version(bytes), old, "{bytes:?}");
        }
    }
}
