//! data validation rules: what a cell accepts, and the messages around it.

use serde::{Deserialize, Serialize};

use crate::CellRange;

macro_rules! keywords {
    ($(#[$meta:meta])* $name:ident { $($(#[$note:meta])* $variant:ident => $word:literal),+ $(,)? }) => {
        $(#[$meta])*
        #[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
        pub enum $name {
            $($(#[$note])* #[serde(rename = $word)] $variant),+
        }

        impl $name {
            /// The word a file and the API spell this with.
            pub fn as_str(self) -> &'static str {
                match self {
                    $(Self::$variant => $word),+
                }
            }

            pub fn parse(word: &str) -> Option<Self> {
                match word {
                    $($word => Some(Self::$variant),)+
                    _ => None,
                }
            }
        }
    };
}

keywords! {
    DataValidationType {
        Any => "any",
        Whole => "whole",
        Decimal => "decimal",
        List => "list",
        Date => "date",
        Time => "time",
        TextLength => "textLength",
        Custom => "custom",
    }
}

impl DataValidationType {
    /// Whether the rule compares the input with one or two bounds.
    pub fn compares(self) -> bool {
        !matches!(self, Self::Any | Self::List | Self::Custom)
    }
}

keywords! {
    DataValidationOperator {
        Between => "between",
        NotBetween => "notBetween",
        Equal => "equal",
        NotEqual => "notEqual",
        GreaterThan => "greaterThan",
        LessThan => "lessThan",
        GreaterThanOrEqual => "greaterThanOrEqual",
        LessThanOrEqual => "lessThanOrEqual",
    }
}

impl DataValidationOperator {
    /// Whether the operator takes a second bound.
    pub fn has_two_bounds(self) -> bool {
        matches!(self, Self::Between | Self::NotBetween)
    }
}

keywords! {
    #[derive(Default)]
    DataValidationErrorStyle {
        #[default]
        Stop => "stop",
        Warning => "warning",
        Information => "information",
    }
}

/// A data validation rule. Relative references in its formulas are read from
/// the first cell of the range it covers.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DataValidationRule {
    #[serde(rename = "type")]
    pub kind: DataValidationType,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub operator: Option<DataValidationOperator>,
    /// The typed entries of a list; a list without them reads `formula1`.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub values: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula1: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula2: Option<String>,
    #[serde(default = "yes")]
    pub allow_blank: bool,
    /// Whether a list shows its arrow in the cell.
    #[serde(default = "yes")]
    pub in_cell_dropdown: bool,
    #[serde(default = "yes")]
    pub show_input_message: bool,
    #[serde(default = "yes")]
    pub show_error_message: bool,
    #[serde(default)]
    pub error_style: DataValidationErrorStyle,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub error_title: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub error: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub prompt_title: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub prompt: Option<String>,
}

fn yes() -> bool {
    true
}

impl DataValidationRule {
    /// A rule of `kind` with every option as a new rule has it.
    pub fn new(kind: DataValidationType) -> Self {
        Self {
            kind,
            operator: None,
            values: Vec::new(),
            formula1: None,
            formula2: None,
            allow_blank: true,
            in_cell_dropdown: true,
            show_input_message: true,
            show_error_message: true,
            error_style: DataValidationErrorStyle::Stop,
            error_title: None,
            error: None,
            prompt_title: None,
            prompt: None,
        }
    }

    pub fn formulas(&self) -> impl Iterator<Item = &String> {
        self.formula1.iter().chain(&self.formula2)
    }

    pub fn formulas_mut(&mut self) -> impl Iterator<Item = &mut String> {
        self.formula1.iter_mut().chain(&mut self.formula2)
    }
}

/// One validation edit of a session: `rule` over `range`, or none left there. No two of a sheet
/// share a cell, and none shares one with a rule the file still holds.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DataValidationEdit {
    pub range: CellRange,
    pub rule: Option<DataValidationRule>,
    /// The rule of the file this is a block of, by its number in the sheet's part. Such an edit
    /// without a rule only says that the session holds what is left of it; its range says nothing.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source: Option<u32>,
}

impl DataValidationEdit {
    /// Whether this is no rule and clears no cell, but says that the session holds one of the file.
    #[doc(hidden)]
    pub fn only_holds(&self) -> bool {
        self.rule.is_none() && self.source.is_some()
    }
}
