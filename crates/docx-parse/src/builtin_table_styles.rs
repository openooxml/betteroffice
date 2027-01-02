//! Table styles Word offers in every document, defined only in the files that use them.

use std::sync::LazyLock;

use serde::Serialize;

use crate::ParseLimits;
use crate::styles::{Style, parse_style_definitions};
use crate::xml::ParseBudget;

const DEFINITIONS: &str = include_str!("builtin_table_styles.xml");

#[derive(Serialize)]
pub struct BuiltinTableStyle {
    pub style: Style,
    /// The `w:style` element a file that uses the style holds.
    pub xml: &'static str,
}

static STYLES: LazyLock<Vec<BuiltinTableStyle>> = LazyLock::new(|| {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let parsed = parse_style_definitions(
        DEFINITIONS.as_bytes(),
        None,
        "builtin_table_styles.xml",
        &mut budget,
    )
    .expect("the built-in table styles are valid XML");
    let elements = DEFINITIONS
        .split_inclusive("</w:style>")
        .filter_map(|part| Some(&part[part.find("<w:style ")?..]));
    parsed
        .styles
        .into_iter()
        .zip(elements)
        .map(|(style, xml)| BuiltinTableStyle { style, xml })
        .collect()
});

pub fn builtin_table_styles() -> &'static [BuiltinTableStyle] {
    &STYLES
}

/// [`builtin_table_styles`] as JSON: `[{ style, xml }]`, each style in the parsed model shape.
pub fn builtin_table_styles_json() -> String {
    serde_json::to_string(builtin_table_styles()).expect("parsed styles serialize")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_style_comes_with_its_own_definition() {
        assert_eq!(builtin_table_styles().len(), 13);
        for BuiltinTableStyle { style, xml } in builtin_table_styles() {
            assert_eq!(style.style_type, "table");
            assert!(xml.starts_with(&format!(
                r#"<w:style w:type="table" w:styleId="{}"><w:name w:val="{}"/>"#,
                style.style_id,
                style.name.as_deref().unwrap()
            )));
            assert!(xml.ends_with("</w:style>"));
        }
    }
}
