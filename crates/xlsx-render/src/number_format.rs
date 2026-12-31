use serde::{Deserialize, Serialize};
use xlsx_model::numfmt::{FormatPart, FormatPartKind};

use crate::Align;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NumberFormatLayout {
    pub left: f32,
    pub width: f32,
    pub parts: Vec<FormatPart>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub general: Option<f64>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub overflow: bool,
}

fn is_false(value: &bool) -> bool {
    !*value
}

pub fn paint_number_format(
    text: &str,
    layout: &NumberFormatLayout,
    align: Align,
    measure: impl FnMut(&str) -> f32,
    paint: impl FnMut(&str, f32),
) {
    paint_number_format_with_limit(text, layout, align, None, usize::MAX, measure, paint);
}

/// `cell` is the left edge and width of the whole cell: with it, a number that misses its text
/// area uses the cell's padding before it turns into `####`.
#[doc(hidden)]
pub fn paint_number_format_with_limit(
    text: &str,
    layout: &NumberFormatLayout,
    align: Align,
    cell: Option<(f32, f32)>,
    mut fill_limit: usize,
    mut measure: impl FnMut(&str) -> f32,
    mut paint: impl FnMut(&str, f32),
) -> bool {
    let mut cursor = 0;
    let mut fixed = 0.0;
    let mut has_fill = false;
    for part in &layout.parts {
        fixed += measure(&text[cursor..part.offset]);
        if part.kind == FormatPartKind::Padding {
            fixed += measure(part.character.encode_utf8(&mut [0; 4]));
            cursor = part.offset + 1;
        } else {
            has_fill = true;
            cursor = part.offset;
        }
    }
    fixed += measure(&text[cursor..]);
    if layout.overflow && fixed > layout.width {
        let fitted = layout
            .general
            .and_then(|value| xlsx_model::numfmt::fit_general(value, layout.width, &mut measure));
        if fitted.is_none()
            && let Some((cell_left, cell_width)) = cell
        {
            let needed = if fixed <= cell_width {
                Some(fixed)
            } else {
                layout
                    .general
                    .and_then(|value| {
                        xlsx_model::numfmt::fit_general(value, cell_width, &mut measure)
                    })
                    .map(|fitted| measure(&fitted))
            };
            if let Some(width) = needed {
                let grown = width - layout.width;
                let left = match align {
                    Align::Left => layout.left,
                    Align::Center => layout.left - grown / 2.0,
                    Align::Right => layout.left - grown,
                };
                let widened = NumberFormatLayout {
                    left: left.min(cell_left + cell_width - width).max(cell_left),
                    width,
                    ..layout.clone()
                };
                return paint_number_format_with_limit(
                    text, &widened, align, None, fill_limit, measure, paint,
                );
            }
        }
        let fitted = if let Some(fitted) = fitted {
            fitted
        } else {
            let advance = measure("#");
            let count = if advance > 0.0 && layout.width > 0.0 {
                (layout.width / advance).floor().max(1.0) as usize
            } else {
                0
            };
            if count > fill_limit {
                return false;
            }
            "#".repeat(count)
        };
        let width = measure(&fitted);
        let x = layout.left
            + match align {
                Align::Left => 0.0,
                Align::Center => (layout.width - width) / 2.0,
                Align::Right => layout.width - width,
            };
        paint(&fitted, x);
        return true;
    }
    let extra = if has_fill {
        (layout.width - fixed).max(0.0)
    } else {
        0.0
    };
    let width = fixed + extra;
    let mut x = layout.left
        + match align {
            Align::Left => 0.0,
            Align::Center => (layout.width - width) / 2.0,
            Align::Right => layout.width - width,
        };
    cursor = 0;
    for part in &layout.parts {
        let literal = &text[cursor..part.offset];
        if !literal.is_empty() {
            paint(literal, x);
            x += measure(literal);
        }
        let mut buffer = [0; 4];
        let character = part.character.encode_utf8(&mut buffer);
        if part.kind == FormatPartKind::Padding {
            x += measure(character);
            cursor = part.offset + 1;
        } else {
            let advance = measure(character);
            if advance > 0.0 && extra >= advance {
                let count = (extra / advance).floor() as usize;
                let Some(left) = fill_limit.checked_sub(count) else {
                    return false;
                };
                fill_limit = left;
                paint(&character.repeat(count), x);
            }
            x += extra;
            cursor = part.offset;
        }
    }
    if cursor < text.len() {
        paint(&text[cursor..], x);
    }
    true
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_model::{CellValue, DateSystem};

    #[test]
    fn accounting_fill_uses_measured_padding_at_two_widths() {
        let formatted = xlsx_model::numfmt::format_value(
            &CellValue::Number { value: 12.0 },
            "_(€* #,##0_)",
            DateSystem::V1900,
        );
        for width in [96.0, 156.0] {
            let layout = NumberFormatLayout {
                left: 2.0,
                width,
                parts: formatted.layout.clone(),
                general: None,
                overflow: true,
            };
            let mut runs = Vec::new();
            paint_number_format(
                &formatted.text,
                &layout,
                Align::Right,
                |text| {
                    text.chars()
                        .map(|c| match c {
                            '(' => 5.0,
                            ')' => 7.0,
                            ' ' => 3.0,
                            _ => 10.0,
                        })
                        .sum()
                },
                |text, x| runs.push((text.to_string(), x)),
            );
            assert_eq!(runs[0], ("€".into(), 7.0));
            assert_eq!(runs.last().unwrap(), &("12".into(), width - 25.0));
        }
    }

    #[test]
    fn a_number_uses_the_cell_padding_before_it_turns_into_hashes() {
        for (text, general, width, align, expected, x) in [
            ("100.000", None, 68.0, Align::Right, "100.000", 1.0),
            ("100.000", None, 68.0, Align::Center, "100.000", 2.0),
            ("100.000", None, 68.0, Align::Left, "100.000", 3.0),
            ("100.000", None, 65.0, Align::Right, "100.000", 0.0),
            ("100.000", None, 64.0, Align::Right, "######", 7.0),
            ("1234.6", Some(1234.6), 38.0, Align::Right, "1235", 1.0),
            ("1234.6", Some(1234.6), 48.0, Align::Right, "1235", 11.0),
            ("1234.6", Some(1234.6), 34.0, Align::Right, "###", 7.0),
        ] {
            let layout = NumberFormatLayout {
                left: 3.0,
                width,
                parts: Vec::new(),
                general,
                overflow: true,
            };
            let mut runs = Vec::new();
            assert!(paint_number_format_with_limit(
                text,
                &layout,
                align,
                Some((0.0, width + 5.0)),
                usize::MAX,
                |s| s.len() as f32 * 10.0,
                |text, x| runs.push((text.to_string(), x)),
            ));
            assert_eq!(runs, [(expected.to_string(), x)], "{text} in {width}");
        }
    }

    #[test]
    fn numbers_and_dates_fit_without_spilling() {
        for (text, general, width, expected) in [
            ("1/1/2020", None, 26.0, "##"),
            ("1234.56789", Some(1234.56789), 76.0, "1234.57"),
            ("123456789", Some(123456789.0), 66.0, "1E+08"),
            ("123456789", Some(123456789.0), 26.0, "##"),
            ("1234.50", None, 26.0, "##"),
        ] {
            let layout = NumberFormatLayout {
                left: 2.0,
                width,
                parts: Vec::new(),
                general,
                overflow: true,
            };
            let mut runs = Vec::new();
            paint_number_format(
                text,
                &layout,
                Align::Right,
                |s| s.len() as f32 * 10.0,
                |text, x| runs.push((text.to_string(), x)),
            );
            assert_eq!(
                runs,
                [(
                    expected.to_string(),
                    2.0 + width - expected.len() as f32 * 10.0
                )]
            );
        }
    }
}
