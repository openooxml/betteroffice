use ooxml_drawingml::json::{OldText, ReadOldText, Record, TextReader, unknown};

use crate::{TextCaps, TextStyle};

struct Caps(TextCaps);

impl ReadOldText for Caps {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        let parse = |name: &str| {
            TextCaps::from_attribute(name)
                .map(Self)
                .ok_or_else(|| unknown("variant", name))
        };
        if r.is_text() {
            return parse(&r.str()?);
        }
        let mut caps = None;
        r.record(|r, name| {
            if caps.is_some() || !r.null() {
                return Err("expected one caps variant with a null value".into());
            }
            caps = Some(parse(name)?);
            Ok(())
        })?;
        caps.ok_or_else(|| "expected a caps variant".into())
    }
}

macro_rules! style_fields {
    (
        always { $($field:ident: $name:literal),+ $(,)? }
        optional { $($extra:ident: $key:literal),+ $(,)? }
        caps: $caps:literal
    ) => {
        impl OldText for TextStyle {
            fn write_text(&self, out: &mut String) {
                let mut record = Record::new(out);
                $(record.field($name, &self.$field);)+
                $(record.field_unless($key, &self.$extra, Option::is_none);)+
                if let Some(caps) = self.caps {
                    record.field($caps, caps.as_attribute());
                }
                record.end();
            }
        }

        impl ReadOldText for TextStyle {
            fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
                $(let mut $field = None;)+
                $(let mut $extra = None;)+
                let mut caps = None;
                let names = &[$($name,)+ $($key,)+ $caps];
                r.fields(names, [$($name),+].len(), |r, name| match name {
                    $($name => r.field(name, &mut $field),)+
                    $($key => r.field(name, &mut $extra),)+
                    $caps => r.field(name, &mut caps),
                    _ => r.skip_field(name),
                })?;
                Ok(Self {
                    $($field: $field.flatten(),)+
                    $($extra: $extra.flatten(),)+
                    caps: caps.flatten().map(|Caps(value)| value),
                })
            }
        }
    };
}

style_fields! {
    always {
        bold: "bold",
        italic: "italic",
        font_size_pt: "fontSizePt",
        color: "color",
        font_family: "fontFamily",
        underline: "underline",
    }
    optional {
        strike: "strike",
        spacing_pt: "spacingPt",
        baseline_pct: "baselinePct",
        kern_pt: "kernPt",
    }
    caps: "caps"
}

#[cfg(test)]
mod tests {
    use ooxml_drawingml::json::{from_text, to_text};
    use yrs::{Doc, Map, Transact};

    use super::TextStyle;
    use crate::story::{
        insert_styled_text, paragraph_markers, seed_plain_story, snapshot_story,
        story_east_asian_fonts,
    };
    use crate::{EditError, TextCaps};

    #[test]
    fn stored_styles_match_serde() {
        for text in [
            "{}",
            r#"{"bold":null,"strike":null,"caps":null}"#,
            r#"{"caps":"none","spacingPt":-0,"fontSizePt":5e-324,"kernPt":1e21}"#,
            r#"{"unknown":[1e500,"\ud800"],"fontFamily":"אَ\uD83D\uDC69\n\t\u0000"}"#,
            r#"{"caps":{"small":null},"color":"\"\\","unknown":1,"unknown":true}"#,
            r#"[true,false,11,"ABCDEF","Face","dbl"]"#,
            r#"[null,null,null,null,null,null,"sngStrike",-0.0,1e-6,0.1,"all"]"#,
            r#"[true,null,null,null,null]"#,
            r#"[null,null,null,null,null,null,null,null,null,null,null,null]"#,
            r#"{"bold":null,"\u0062old":true}"#,
            r#"{"caps":null,"caps":"all"}"#,
            r#"{"caps":"All"}"#,
            r#"{"caps":{"small":1}}"#,
            r#"{"caps":{"all":null,"none":null}}"#,
            r#"{"caps":{}}"#,
            r#"{"fontSizePt":1e500}"#,
            r#"{"fontFamily":"\ud800"}"#,
            r#"{"italic":0}"#,
            r#"{"strike":true}"#,
            "{} null",
            "null",
        ] {
            let expected = serde_json::from_str::<TextStyle>(text).ok();
            let actual = from_text::<TextStyle>(text).ok();
            assert_eq!(actual, expected, "{text}");
            if let Some(style) = expected {
                let stored = serde_json::to_string(&style).unwrap();
                assert_eq!(to_text(&style), stored);
                assert_eq!(to_text(&actual.unwrap()), stored);
            }
        }
    }

    #[test]
    fn a_style_with_every_field_is_stored_in_one_order() {
        let text = concat!(
            r#"{"bold":true,"italic":false,"fontSizePt":11.25,"color":"AB1234","#,
            r#""fontFamily":"Face","underline":"dbl","strike":"sngStrike","spacingPt":0.1,"#,
            r#""baselinePct":-25.0,"kernPt":1.5,"caps":"small"}"#
        );
        let style: TextStyle = from_text(text).unwrap();
        assert_eq!(style.underline.as_deref(), Some("dbl"));
        assert_eq!(style.baseline_pct, Some(-25.0));
        assert_eq!(style.caps, Some(TextCaps::Small));
        assert_eq!(to_text(&style), text);
    }

    #[test]
    fn empty_style_numbers_keep_their_spelling() {
        let style = TextStyle {
            font_size_pt: Some(129.0 / 2097152.0),
            spacing_pt: Some(f64::NAN),
            baseline_pct: Some(f64::INFINITY),
            kern_pt: Some(-0.0),
            ..TextStyle::default()
        };
        assert_eq!(
            to_text(&style),
            concat!(
                r#"{"bold":null,"italic":null,"fontSizePt":0.00006151199340820312,"#,
                r#""color":null,"fontFamily":null,"underline":null,"#,
                r#""spacingPt":null,"baselinePct":null,"kernPt":-0.0}"#
            )
        );
    }

    #[test]
    fn only_empty_paragraphs_read_the_style_string() {
        let doc = Doc::new();
        let stories = doc.get_or_insert_map("stories");
        let mut txn = doc.transact_mut();
        let style = TextStyle::default();
        let story = seed_plain_story(&stories, &mut txn, "s", "p", "", &style);
        let (_, marker) = paragraph_markers(&story, &txn).pop().unwrap();
        marker.insert(&mut txn, "emptyStyleJson", true);
        let snapshot = snapshot_story(&story, &txn, "s").unwrap();
        assert!(snapshot.paragraphs[0].runs.is_empty());
        assert!(story_east_asian_fonts(&story, &txn)[0].is_empty());

        marker.insert(&mut txn, "emptyStyleJson", r#"{"bold":true}"#);
        let snapshot = snapshot_story(&story, &txn, "s").unwrap();
        let run = &snapshot.paragraphs[0].runs[0];
        assert!(run.text.is_empty());
        assert_eq!(run.style.bold, Some(true));

        marker.insert(&mut txn, "emptyStyleJson", "{");
        assert_eq!(story_east_asian_fonts(&story, &txn)[0], [None]);
        assert!(matches!(
            snapshot_story(&story, &txn, "s"),
            Err(EditError::InvalidState(_))
        ));
        insert_styled_text(&story, &mut txn, 0, "x", &style, false, None);
        let snapshot = snapshot_story(&story, &txn, "s").unwrap();
        assert_eq!(snapshot.paragraphs[0].runs[0].text, "x");
    }
}
