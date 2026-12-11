#![allow(dead_code)]

use crate::revision_colors::{CHANGE_BAR_COLOR, CHANGE_BAR_WIDTH_PX};

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum MarkColor {
    Value(&'static str),
    Author,
}

impl MarkColor {
    pub(crate) fn resolve(self, author: Option<&str>) -> Option<&str> {
        match self {
            Self::Value(value) => Some(value),
            Self::Author => author,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum LineStyle {
    Solid,
    Double,
    Dotted,
    Dashed,
    Wavy,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct LineSpec {
    pub(crate) style: Option<LineStyle>,
    pub(crate) color: Option<MarkColor>,
    pub(crate) width: Option<f64>,
    pub(crate) offset: Option<f64>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum Line {
    Off,
    On,
    Spec(LineSpec),
}

impl Line {
    pub(crate) fn spec(self) -> Option<LineSpec> {
        match self {
            Self::Spec(spec) => Some(spec),
            Self::Off | Self::On => None,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct Backdrop {
    pub(crate) color: MarkColor,
    pub(crate) radius: Option<f64>,
    pub(crate) pad_x: Option<f64>,
    pub(crate) pad_y: Option<f64>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum Side {
    Left,
    Right,
    Outer,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct MarginBar {
    pub(crate) side: Option<Side>,
    pub(crate) color: Option<MarkColor>,
    pub(crate) width: Option<f64>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum MarginBarRule {
    Off,
    On,
    Spec(MarginBar),
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct BarPaint {
    pub(crate) color: &'static str,
    pub(crate) width: f64,
}

impl MarginBarRule {
    fn paint(self) -> Option<BarPaint> {
        let bar = match self {
            MarginBarRule::Off => return None,
            MarginBarRule::On => MarginBar {
                side: None,
                color: None,
                width: None,
            },
            MarginBarRule::Spec(bar) => bar,
        };
        let color = match bar.color {
            Some(MarkColor::Value(color)) => color,
            Some(MarkColor::Author) | None => CHANGE_BAR_COLOR,
        };
        Some(BarPaint {
            color,
            width: bar.width.unwrap_or(CHANGE_BAR_WIDTH_PX),
        })
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(crate) struct MarkStyle {
    pub(crate) color: Option<MarkColor>,
    pub(crate) backdrop: Option<Backdrop>,
    pub(crate) underline: Option<Line>,
    pub(crate) strikethrough: Option<Line>,
    pub(crate) overline: Option<Line>,
    pub(crate) outline: Option<Line>,
    pub(crate) margin_bar: Option<MarginBarRule>,
    pub(crate) opacity: Option<f64>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum MarkBase {
    Default,
    Word,
}

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct MarkStyles {
    pub(crate) base: Option<MarkBase>,
    pub(crate) insertion: MarkStyle,
    pub(crate) deletion: MarkStyle,
    pub(crate) move_from: MarkStyle,
    pub(crate) move_to: MarkStyle,
    pub(crate) format_change: MarkStyle,
}

impl MarkStyles {
    pub(crate) fn margin_bar(&self) -> Option<BarPaint> {
        [
            &self.insertion,
            &self.deletion,
            &self.move_from,
            &self.move_to,
            &self.format_change,
        ]
        .into_iter()
        .find_map(|row| row.margin_bar.and_then(MarginBarRule::paint))
    }
}

const EMPTY_STYLE: MarkStyle = MarkStyle {
    color: None,
    backdrop: None,
    underline: None,
    strikethrough: None,
    overline: None,
    outline: None,
    margin_bar: None,
    opacity: None,
};

const fn rule(style: LineStyle, color: MarkColor, width: Option<f64>) -> Line {
    Line::Spec(LineSpec {
        style: Some(style),
        color: Some(color),
        width,
        offset: None,
    })
}

const DEFAULT_INSERTION: MarkStyle = MarkStyle {
    backdrop: Some(Backdrop {
        color: MarkColor::Value("rgba(52, 168, 83, 0.08)"),
        radius: None,
        pad_x: None,
        pad_y: None,
    }),
    underline: Some(rule(LineStyle::Dashed, MarkColor::Value("#2e7d32"), None)),
    ..EMPTY_STYLE
};

const DEFAULT_DELETION_COLOR: MarkColor = MarkColor::Value("#c62828");
const DEFAULT_DELETION: MarkStyle = MarkStyle {
    color: Some(DEFAULT_DELETION_COLOR),
    backdrop: Some(Backdrop {
        color: MarkColor::Value("rgba(211, 47, 47, 0.08)"),
        radius: None,
        pad_x: None,
        pad_y: None,
    }),
    strikethrough: Some(rule(LineStyle::Solid, DEFAULT_DELETION_COLOR, None)),
    ..EMPTY_STYLE
};

pub(crate) static DEFAULT_MARK_STYLES: MarkStyles = MarkStyles {
    base: Some(MarkBase::Default),
    insertion: DEFAULT_INSERTION,
    deletion: DEFAULT_DELETION,
    move_from: DEFAULT_DELETION,
    move_to: DEFAULT_INSERTION,
    format_change: MarkStyle {
        underline: Some(rule(
            LineStyle::Dotted,
            MarkColor::Value("#6a1b9a"),
            Some(1.0),
        )),
        ..EMPTY_STYLE
    },
};

const WORD_MARGIN_STYLE: MarkStyle = MarkStyle {
    margin_bar: Some(MarginBarRule::Spec(MarginBar {
        side: Some(Side::Outer),
        color: Some(MarkColor::Value(CHANGE_BAR_COLOR)),
        width: Some(CHANGE_BAR_WIDTH_PX),
    })),
    ..EMPTY_STYLE
};

pub(crate) static WORD_MARK_STYLES: MarkStyles = MarkStyles {
    base: Some(MarkBase::Word),
    insertion: MarkStyle {
        color: Some(MarkColor::Author),
        underline: Some(rule(LineStyle::Solid, MarkColor::Author, None)),
        ..WORD_MARGIN_STYLE
    },
    deletion: MarkStyle {
        color: Some(MarkColor::Author),
        strikethrough: Some(rule(LineStyle::Solid, MarkColor::Author, None)),
        ..WORD_MARGIN_STYLE
    },
    move_from: MarkStyle {
        color: Some(MarkColor::Author),
        strikethrough: Some(rule(LineStyle::Double, MarkColor::Author, None)),
        ..WORD_MARGIN_STYLE
    },
    move_to: MarkStyle {
        color: Some(MarkColor::Author),
        underline: Some(rule(LineStyle::Double, MarkColor::Author, None)),
        ..WORD_MARGIN_STYLE
    },
    format_change: WORD_MARGIN_STYLE,
};

pub(crate) fn preset(base: MarkBase) -> &'static MarkStyles {
    match base {
        MarkBase::Default => &DEFAULT_MARK_STYLES,
        MarkBase::Word => &WORD_MARK_STYLES,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn line(style: LineStyle, color: MarkColor, width: Option<f64>) -> Option<Line> {
        Some(Line::Spec(LineSpec {
            style: Some(style),
            color: Some(color),
            width,
            offset: None,
        }))
    }

    #[test]
    fn default_rows() {
        let backdrop = |color| {
            Some(Backdrop {
                color: MarkColor::Value(color),
                radius: None,
                pad_x: None,
                pad_y: None,
            })
        };
        let insertion = MarkStyle {
            backdrop: backdrop("rgba(52, 168, 83, 0.08)"),
            underline: line(LineStyle::Dashed, MarkColor::Value("#2e7d32"), None),
            ..MarkStyle::default()
        };
        let deletion = MarkStyle {
            color: Some(MarkColor::Value("#c62828")),
            backdrop: backdrop("rgba(211, 47, 47, 0.08)"),
            strikethrough: line(LineStyle::Solid, MarkColor::Value("#c62828"), None),
            ..MarkStyle::default()
        };
        assert_eq!(DEFAULT_MARK_STYLES.insertion, insertion);
        assert_eq!(DEFAULT_MARK_STYLES.deletion, deletion);
        assert_eq!(DEFAULT_MARK_STYLES.move_from, deletion);
        assert_eq!(DEFAULT_MARK_STYLES.move_to, insertion);
        assert_eq!(
            DEFAULT_MARK_STYLES.format_change,
            MarkStyle {
                underline: line(LineStyle::Dotted, MarkColor::Value("#6a1b9a"), Some(1.0)),
                ..MarkStyle::default()
            }
        );
    }

    #[test]
    fn word_rows() {
        let word = &WORD_MARK_STYLES;
        let author = MarkColor::Author;
        let single = line(LineStyle::Solid, author, None);
        let double = line(LineStyle::Double, author, None);
        let margin = MarkStyle {
            margin_bar: Some(MarginBarRule::Spec(MarginBar {
                side: Some(Side::Outer),
                color: Some(MarkColor::Value("#000000")),
                width: Some(0.96),
            })),
            ..MarkStyle::default()
        };
        for (row, underline, strikethrough) in [
            (word.insertion, single, None),
            (word.deletion, None, single),
            (word.move_from, None, double),
            (word.move_to, double, None),
        ] {
            assert_eq!(
                row,
                MarkStyle {
                    color: Some(author),
                    underline,
                    strikethrough,
                    ..margin
                }
            );
        }
        assert_eq!(word.format_change, margin);
    }

    #[test]
    fn preset_returns_the_matching_static() {
        for (base, styles) in [
            (MarkBase::Default, &DEFAULT_MARK_STYLES),
            (MarkBase::Word, &WORD_MARK_STYLES),
        ] {
            assert!(std::ptr::eq(preset(base), styles));
            assert_eq!(styles.base, Some(base));
        }
    }

    #[test]
    fn margin_bar_paint_follows_the_first_row_with_a_bar() {
        assert_eq!(DEFAULT_MARK_STYLES.margin_bar(), None);
        assert_eq!(
            WORD_MARK_STYLES.margin_bar(),
            Some(BarPaint {
                color: CHANGE_BAR_COLOR,
                width: CHANGE_BAR_WIDTH_PX,
            })
        );

        let mut styles = DEFAULT_MARK_STYLES.clone();
        styles.insertion.margin_bar = Some(MarginBarRule::Off);
        styles.deletion.margin_bar = Some(MarginBarRule::Spec(MarginBar {
            side: None,
            color: Some(MarkColor::Value("#123456")),
            width: Some(2.5),
        }));
        styles.move_to.margin_bar = Some(MarginBarRule::On);
        assert_eq!(
            MarkStyles {
                deletion: MarkStyle::default(),
                ..styles.clone()
            }
            .margin_bar(),
            Some(BarPaint {
                color: CHANGE_BAR_COLOR,
                width: CHANGE_BAR_WIDTH_PX,
            })
        );
        assert_eq!(
            styles.margin_bar(),
            Some(BarPaint {
                color: "#123456",
                width: 2.5,
            })
        );

        styles.deletion.margin_bar = Some(MarginBarRule::Spec(MarginBar {
            side: None,
            color: Some(MarkColor::Author),
            width: None,
        }));
        assert_eq!(
            styles.margin_bar(),
            Some(BarPaint {
                color: CHANGE_BAR_COLOR,
                width: CHANGE_BAR_WIDTH_PX,
            })
        );
    }
}
