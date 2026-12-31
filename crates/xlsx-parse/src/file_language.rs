//! The language of the program that saved a workbook, by two names Excel
//! writes into a file in its own language: the heading of the sheet list in
//! the file's properties, and the style every other language calls `Normal`.

use std::borrow::Cow;

use memchr::memmem;
use xlsx_calc::FormulaLocale;

use crate::package::{SPREADSHEET, parse_relationships};
use crate::tree::Part;
use crate::write::app_titles;

/// The part Excel keeps the file's properties in.
#[doc(hidden)]
pub const PROPERTIES_PART: &str = "docProps/app.xml";

/// The name of the part with the file's properties, by the package's
/// relationships.
#[doc(hidden)]
pub fn properties_part_name(relationships: Option<&[u8]>) -> Option<String> {
    let relationships = relationships?;
    memmem::find(relationships, b"extended-properties")?;
    app_titles::part_path(&parse_relationships(relationships).ok()?)
}

/// The language of the program that saved the file, when formulas are read in
/// it. `styles` is asked for only when the properties have no headings.
#[doc(hidden)]
pub fn file_language<'a>(
    properties: Option<&[u8]>,
    styles: impl FnOnce() -> Option<Cow<'a, [u8]>>,
) -> Option<&'static str> {
    let holds = |bytes: &[u8], name: &str| memmem::find(bytes, name.as_bytes()).is_some();
    let mut locales = FormulaLocale::all().iter();
    let locale = match properties.filter(|bytes| holds(bytes, "HeadingPairs")) {
        Some(properties) => locales.find(|locale| {
            let heading = locale.sheets_heading();
            holds(properties, heading)
                && app_titles::headings(properties)
                    .is_some_and(|headings| headings.iter().any(|known| known == heading))
        }),
        None => {
            let styles = styles()?;
            locales.find(|locale| {
                let name = locale.normal_style();
                holds(&styles, name) && normal_style(&styles).as_deref() == Some(name)
            })
        }
    };
    locale.map(|locale| locale.language())
}

fn normal_style(styles: &[u8]) -> Option<String> {
    let styles = Part::decode(styles).ok()?.tree().ok()?;
    styles
        .children_in(SPREADSHEET, "cellStyles")
        .next()?
        .children_in(SPREADSHEET, "cellStyle")
        .find(|style| {
            style
                .attribute(None, "builtinId")
                .and_then(|id| id.trim().parse::<u32>().ok())
                == Some(0)
        })?
        .attribute(None, "name")
        .map(str::to_owned)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn properties(heading: &str, title: &str) -> Vec<u8> {
        format!(
            r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>{heading}</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>{title}</vt:lpstr></vt:vector></TitlesOfParts></Properties>"#
        )
        .into_bytes()
    }

    fn styles(normal: &str, other: &str) -> Vec<u8> {
        format!(
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellStyles count="2"><cellStyle name="{other}" xfId="1"/><cellStyle name="{normal}" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
        )
        .into_bytes()
    }

    #[test]
    fn the_heading_of_the_sheets_tells_the_language() {
        let read = |heading, title| {
            file_language(Some(&properties(heading, title)), || {
                Some(styles("Standaard", "x").into())
            })
        };
        assert_eq!(read("Werkbladen", "Blad1"), Some("nl"));
        assert_eq!(read("Worksheets", "Werkbladen"), None);
        assert_eq!(read("Arbeitsblätter", "Tabelle1"), None);
    }

    #[test]
    fn the_style_normal_tells_it_without_a_heading() {
        for bare in [None, Some(&b"<Properties/>"[..])] {
            let read = |normal, other| file_language(bare, || Some(styles(normal, other).into()));
            assert_eq!(read("Standaard", "Kop"), Some("nl"));
            assert_eq!(read("Normal", "Standaard"), None);
            assert_eq!(read("Standard", "Kop"), None);
            assert_eq!(file_language(bare, || None), None);
        }
    }
}
