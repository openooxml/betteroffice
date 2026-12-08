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
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fit: Option<NumberFit>,
}

/// Excel's fit test on screen, for a regular cell in the normal font: the text fits in
/// `width` px when a General value's characters, each `digit` px, or another
/// format's ASCII digits at `digit` px and its other characters as measured,
/// take at most that, and the drawn text takes at most `room`, the cell less its
/// indents, where it is then laid out.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct NumberFit {
    pub digit: f32,
    pub width: f32,
    pub room: f32,
}

impl NumberFit {
    fn width_of(self, text: &str, general: bool, measure: &mut impl FnMut(&str) -> f32) -> f32 {
        if general {
            return text.chars().count() as f32 * self.digit;
        }
        let rest: String = text.chars().filter(|c| !c.is_ascii_digit()).collect();
        (text.len() - rest.len()) as f32 * self.digit + measure(&rest)
    }
}

/// Slack for float sums of digits that fill a fit's width exactly.
const FIT_SLACK_PX: f32 = 0.01;

/// where text `width` px wide is laid out: across the cell's room when a fit
/// approved it wider than the padded width, else in the padded width.
fn laid_out(layout: &NumberFormatLayout, width: f32) -> (f32, f32) {
    match layout.fit {
        Some(fit) if width > layout.width => {
            (layout.left - (fit.room - layout.width) / 2.0, fit.room)
        }
        _ => (layout.left, layout.width),
    }
}

fn is_false(value: &bool) -> bool {
    !*value
}

pub fn paint_number_format(
    text: &str,
    layout: &NumberFormatLayout,
    align: Align,
    mut measure: impl FnMut(&str) -> f32,
    mut paint: impl FnMut(&str, f32),
) {
    let budget = layout
        .fit
        .map_or(layout.width, |fit| fit.width + FIT_SLACK_PX);
    let general = layout.general.is_some();
    let mut cursor = 0;
    let mut fixed = 0.0;
    let mut counted = 0.0;
    let mut has_fill = false;
    let mut add = |segment: &str| {
        let width = measure(segment);
        fixed += width;
        counted += layout
            .fit
            .map_or(width, |fit| fit.width_of(segment, general, &mut measure));
    };
    for part in &layout.parts {
        add(&text[cursor..part.offset]);
        if part.kind == FormatPartKind::Padding {
            add(part.character.encode_utf8(&mut [0; 4]));
            cursor = part.offset + 1;
        } else {
            has_fill = true;
            cursor = part.offset;
        }
    }
    add(&text[cursor..]);
    let room = layout
        .fit
        .map_or(f32::INFINITY, |fit| fit.room + FIT_SLACK_PX);
    if layout.overflow && (counted > budget || fixed > room) {
        let fitted = layout.general.and_then(|value| match layout.fit {
            Some(fit) => xlsx_model::numfmt::fit_general(value, budget, |candidate| {
                if measure(candidate) > room {
                    f32::INFINITY
                } else {
                    fit.width_of(candidate, true, &mut measure)
                }
            }),
            None => xlsx_model::numfmt::fit_general(value, budget, &mut measure),
        });
        let candidate = fitted.is_some();
        let fitted = fitted.unwrap_or_else(|| {
            let advance = measure("#");
            let count = if advance > 0.0 && layout.width > 0.0 {
                (layout.width / advance).floor().max(1.0) as usize
            } else {
                0
            };
            "#".repeat(count)
        });
        let width = measure(&fitted);
        let (left, span) = if candidate {
            laid_out(layout, width)
        } else {
            (layout.left, layout.width)
        };
        let x = left
            + match align {
                Align::Left => 0.0,
                Align::Center => (span - width) / 2.0,
                Align::Right => span - width,
            };
        paint(&fitted, x);
        return;
    }
    let extra = if has_fill {
        (layout.width - fixed).max(0.0)
    } else {
        0.0
    };
    let width = fixed + extra;
    let (left, span) = laid_out(layout, fixed);
    let mut x = left
        + match align {
            Align::Left => 0.0,
            Align::Center => (span - width) / 2.0,
            Align::Right => span - width,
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
                paint(&character.repeat(count), x);
            }
            x += extra;
            cursor = part.offset;
        }
    }
    if cursor < text.len() {
        paint(&text[cursor..], x);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_model::{CellValue, DateSystem};

    #[test]
    fn a_general_fallback_takes_only_candidates_that_stay_in_the_room() {
        let layout = NumberFormatLayout {
            left: 2.0,
            width: 62.0,
            parts: Vec::new(),
            general: Some(12_345_678.0),
            overflow: true,
            fit: Some(NumberFit {
                digit: 8.0,
                width: 64.0,
                room: 66.0,
            }),
        };
        let mut shown = String::new();
        paint_number_format(
            "12345678",
            &layout,
            Align::Right,
            |text| {
                text.chars()
                    .map(|c| if c.is_ascii_digit() { 8.48 } else { 4.0 })
                    .sum()
            },
            |run, _| shown.push_str(run),
        );
        assert_eq!(shown, "1.23E+07");
    }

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
                fit: None,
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
                fit: None,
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
