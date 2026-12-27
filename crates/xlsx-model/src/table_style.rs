//! Excel's built-in table styles, resolved against a workbook's theme.

use crate::styles::{Color, DifferentialFormat, Stylesheet};
use crate::table_style_presets::{PRESETS, Preset};
use crate::workbook::{TableStyleElement, TableStyleElementType};

/// The style Excel gives a new table.
pub const DEFAULT_TABLE_STYLE: &str = "TableStyleMedium2";

/// Every element of the built-in style `name`, lowest precedence first.
pub fn built_in_table_style(name: &str, styles: &Stylesheet) -> Option<Vec<TableStyleElement>> {
    let (_, presets) = PRESETS.iter().find(|(preset, _)| *preset == name)?;
    let color = |color: Option<(u8, f64)>| {
        color.and_then(|(idx, tint)| styles.resolve_color(&Color::Theme { idx, tint }))
    };
    Some(
        presets
            .iter()
            .map(|&Preset(kind, bold, font, fill)| TableStyleElement {
                kind,
                size: 1,
                format: DifferentialFormat {
                    font_color: color(font),
                    bold: bold.then_some(true),
                    italic: None,
                    fill: color(fill),
                },
            })
            .collect(),
    )
}

/// The elements a new table with row stripes draws, as reading its saved part resolves them.
pub fn created_table_style(name: &str, styles: &Stylesheet) -> Option<Vec<TableStyleElement>> {
    use TableStyleElementType::*;
    let mut elements = built_in_table_style(name, styles)?;
    elements.retain(|element| {
        element.format != DifferentialFormat::default()
            && matches!(
                element.kind,
                WholeTable | HeaderRow | TotalRow | FirstRowStripe | SecondRowStripe
            )
    });
    elements.sort_by_key(|element| element.kind);
    Some(elements)
}
