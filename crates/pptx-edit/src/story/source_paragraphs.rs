use ooxml_drawingml::json::{OldText, ReadOldText, Record, TextReader, from_text};
use yrs::{MapRef, ReadTxn};

use crate::ParagraphSource;

impl OldText for ParagraphSource {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        record.field("id", &self.id);
        record.field("xml", &self.xml);
        record.end();
    }
}

impl ReadOldText for ParagraphSource {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let (mut id, mut xml) = (None, None);
        r.fields(&["id", "xml"], 2, |r, name| match name {
            "id" => r.field(name, &mut id),
            "xml" => r.field(name, &mut xml),
            _ => r.skip_field(name),
        })?;
        Ok(Self {
            id: id.ok_or("missing id")?,
            xml: xml.flatten(),
        })
    }
}

pub(super) fn read(map: &MapRef, txn: &impl ReadTxn) -> Vec<ParagraphSource> {
    super::map_string(map, txn, "sourceParagraphs")
        .and_then(|json| from_text(&json).ok())
        .unwrap_or_default()
}

#[cfg(test)]
mod tests {
    use ooxml_drawingml::json::to_text;
    use yrs::{Doc, Map, Transact};

    use super::*;

    #[test]
    fn stored_sources_match_serde() {
        for text in [
            "[]",
            r#"[{"id":"a"},{"id":"a","xml":"<p/>"},["b",null]]"#,
            r#"[{"xml":"<a:p a=\"\\\"/>\r\n\t\u0000","id":"אَ\uD83D\uDC69"}]"#,
            r#" [ { "extra": [{"k":1e500},false], "\u0069d": "", "xml": null } ] "#,
            r#"[{"id":"a","later":"\ud800"},{"id":"b","xml":"c"}]"#,
            r#"[["id","xml"]]"#,
            r#"[["id"]]"#,
            r#"[["id",null,0]]"#,
            r#"[{"id":"a","xml":null,"xml":"b"}]"#,
            r#"[{"id":"a","\u0069d":"b"}]"#,
            r#"[{"xml":"x"}]"#,
            r#"[{"id":null}]"#,
            r#"[{"id":"\ud800"}]"#,
            r#"[{"id":"a","xml":1}]"#,
            r#"[{"id":"a"},{}]"#,
            r#"[{"id":"a"}] null"#,
            "null",
        ] {
            let expected = serde_json::from_str::<Vec<ParagraphSource>>(text).ok();
            let actual = from_text::<Vec<ParagraphSource>>(text).ok();
            assert_eq!(actual, expected, "{text}");
            if let Some(sources) = actual {
                assert_eq!(to_text(&sources), serde_json::to_string(&sources).unwrap());
            }
        }
    }

    #[test]
    fn reading_a_marker_leaves_the_original_text_intact() {
        let doc = Doc::new();
        let marker = doc.get_or_insert_map("marker");
        let mut txn = doc.transact_mut();
        assert!(read(&marker, &txn).is_empty());
        marker.insert(&mut txn, "sourceParagraphs", true);
        assert!(read(&marker, &txn).is_empty());
        marker.insert(&mut txn, "sourceParagraphs", r#"[{"id":"a"},{}]"#);
        assert!(read(&marker, &txn).is_empty());

        let original = r#"[{"id":"p","extra":0}, ["q","<a:p/>"]]"#;
        marker.insert(&mut txn, "sourceParagraphs", original);
        assert_eq!(
            to_text(&read(&marker, &txn)),
            r#"[{"id":"p","xml":null},{"id":"q","xml":"<a:p/>"}]"#
        );
        assert_eq!(
            super::super::map_string(&marker, &txn, "sourceParagraphs").as_deref(),
            Some(original)
        );
    }
}
