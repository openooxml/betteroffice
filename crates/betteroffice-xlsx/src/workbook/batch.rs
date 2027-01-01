//! Version-checked, all-or-nothing host edit batches.
//!
//! A batch resolves every step against the state its expected version names, stages the
//! resulting operations on a copy of the model and of the authority, rehearses the authority
//! update, and adopts both as one commit, or returns a refusal with nothing changed.

use std::collections::{BTreeSet, HashSet};
use std::fmt;
use std::sync::LazyLock;

use serde::de::{DeserializeOwned, Error as _, MapAccess, SeqAccess, Visitor};
use serde::ser::Error as _;
use serde::{Deserialize, Deserializer, Serialize, Serializer};
use serde_json::Value;
use xlsx_calc::graph::DepGraph;
use xlsx_calc::parser::parse_formula_for_cell;
use xlsx_calc::{RecalcResult, recalc_after_with_seed};
use xlsx_model::numfmt::{format_renders_date, format_value};
use xlsx_model::{
    CellRange, CellRef, CellValue, DataValidationRule, DifferentialFormat, FreezePane, MAX_COLS,
    MAX_ROWS, Sheet, SheetId,
};
use xlsx_ops::{
    CapturedFormat, CellState, NumberFormatMutation, Op, OpError, StylePatch, StyleProperty,
    table_header_at,
};
use xlsx_parse::{DefinedFunctionNames, FormulaNames, display_formula};
use xlsx_render::{display_text, format_code_for_cell};

use super::proposal_preview::{recalculated_cells, written_cells};
use super::rich_text::ExportText;
use super::staging::CommitHistory;
use super::state::spilled;
use super::target::{
    CellTarget, FindRequest, ProtectedSheets, RangeAddress, RangeTarget, ReadRequest, Resolved,
    cell_target, parse_cell, parse_range,
};
use super::{
    CalculationInputs, CalculationScope, FILTER_DATABASE_NAME, FormulaEntry, HiddenSizes,
    PreparedOps, StagedApply, Workbook, authority_error, calculation_result,
    cell_states_semantically_equal, cell_write_is_unchanged, cells_in, committed_formula,
    current_cell_state, edit_cell_state, entered_formula, entered_text, reached_sheets,
    refuse_collaborative_structure, refuse_rule_growth, typed_error, typed_formula_fails,
    validate_cell_input_state, validate_model_sheets, validate_op, validate_sheet_name,
    written_cell_style,
};
use crate::authority::{SyncOrigin, cell_format_fits};
use crate::data_validation::FileRules;
use crate::fill::{FillError, tiled_source, validate_fill_geometry};
use crate::move_range::{MoveBudget, MoveError, MovedAnswer};
use crate::sorted_json::tagged_json;
use crate::{
    CalculationOptions, CellAddress, Error, MutationResult, ProposedCellChange, RecalculatedCell,
    Result,
};

const MAX_STEPS: usize = 128;
/// Most target cells, guards and layout writes per batch.
const MAX_CELL_VISITS: u64 = 100_000;
const MAX_MERGE_WRITES: usize = 4096;
/// Most merge writes of one copy in a shared workbook, and most merge edits its sheet holds with
/// them: what four people copy apart from each other stays readable once it is joined.
const MAX_SHARED_COPY_MERGES: usize = 256;
const MAX_SHARED_SHEET_MERGES: usize = 1024;
const SOURCE_GUARD_MISPLACED: &str = "only copyRange takes sourceInputs";
/// Most UTF-16 units of inputs, formulas and guard text one batch may carry.
const MAX_TEXT_UNITS: u64 = 1_048_576;
/// Largest encoded authority a batch stages a copy of.
const MAX_STAGING_BYTES: usize = 256 * 1024 * 1024;
/// Most cells each calculation diagnostics list reports.
pub(super) const MAX_DIAGNOSTIC_CELLS: usize = 10_000;
/// Largest JSON request the `*_json` entry points decode.
pub const MAX_REQUEST_BYTES: usize = 16 * 1024 * 1024;
/// Largest JSON response a read, search, validation or application returns.
pub const MAX_RESPONSE_BYTES: usize = 64 * 1024 * 1024;

/// An opaque, session-scoped optimistic-concurrency token. Compare for equality only.
#[derive(Clone, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(transparent)]
pub struct DocumentVersion(String);

impl DocumentVersion {
    pub(super) fn new(nonce: &str, changes: u64) -> Self {
        Self(format!("{nonce}-{changes}"))
    }

    pub fn as_str(&self) -> &str {
        &self.0
    }
}

impl From<String> for DocumentVersion {
    fn from(token: String) -> Self {
        Self(token)
    }
}

impl From<&str> for DocumentVersion {
    fn from(token: &str) -> Self {
        Self(token.to_owned())
    }
}

impl fmt::Display for DocumentVersion {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.0)
    }
}

/// A random nonce naming one authority, independent of its client id and of other instances.
pub(super) fn mint_nonce() -> String {
    yrs::uuid_v4().replace('-', "")
}

/// Who asked for a batch. Provenance only: it neither grants permission nor selects history.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditSource {
    #[default]
    Host,
    Agent,
}

/// How an applied batch enters undo history.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditHistory {
    /// Exactly one undo step.
    #[default]
    Separate,
    /// No undo step; existing undo and redo entries stay. Standalone history replays inverse
    /// operations, so undoing an older step that wrote the same cell still overwrites it.
    /// Experimental: its interaction with standalone undo may change in a minor release.
    None,
}

/// Conditions on one cell's current state; an absent field imposes none.
#[derive(Clone, Debug, Default, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CellGuard {
    /// The stored value, a formula's current result included.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value: Option<CellValue>,
    /// Formula source without the leading `=`; `Some(None)` asserts there is no formula.
    #[serde(
        default,
        deserialize_with = "present",
        skip_serializing_if = "Option::is_none"
    )]
    pub formula: Option<Option<String>>,
    /// The formatted text or the structured export's display text.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub display_text: Option<String>,
}

fn present<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    deserializer: D,
) -> std::result::Result<Option<T>, D::Error> {
    T::deserialize(deserializer).map(Some)
}

/// Row-major conditions on a step's cells.
#[derive(Clone, Debug, Default, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct StepGuard {
    /// Shaped exactly like the step's target.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub cells: Vec<Vec<CellGuard>>,
    /// For `copyRange` alone: the inputs its source must still show, shaped exactly like it.
    #[serde(
        default,
        deserialize_with = "present",
        skip_serializing_if = "Option::is_none"
    )]
    pub source_inputs: Option<Vec<Vec<String>>>,
}

impl StepGuard {
    /// Whether `cells` counts: a guard without either condition has the wrong shape.
    fn guards_target(&self) -> bool {
        self.source_inputs.is_none() || !self.cells.is_empty()
    }
}

/// Which formula cells `replaceText` rewrites. Both modes search each cell's entered text;
/// value mode reports formula cells whose result matches instead of rewriting them.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ReplaceLookIn {
    #[default]
    Values,
    Formulas,
}

/// What a `replaceText` step searches, as Excel's Within. `workbook` marks one sheet of a
/// replace across the workbook: a hidden, very hidden or non-worksheet target is skipped.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ReplaceWithin {
    #[default]
    Sheet,
    Workbook,
}

impl ReplaceWithin {
    fn is_sheet(&self) -> bool {
        *self == Self::Sheet
    }
}

/// One definition for both directions. Reading goes through a second enum with the tag outside:
/// serde would read one tagged by its own field from a buffer, with another set of readers for
/// everything in it.
macro_rules! edit_operation {
    ($($variants:tt)*) => {
        #[derive(Clone, Debug, PartialEq, Serialize)]
        #[serde(
            tag = "op",
            rename_all = "camelCase",
            rename_all_fields = "camelCase",
            deny_unknown_fields
        )]
        #[non_exhaustive]
        pub enum EditOperation { $($variants)* }

        #[derive(Deserialize)]
        #[serde(
            remote = "EditOperation",
            rename_all = "camelCase",
            rename_all_fields = "camelCase",
            deny_unknown_fields
        )]
        #[allow(dead_code)]
        enum EditOperationDef { $($variants)* }

        /// The reading serde derives for the wire form, which the other one has to equal.
        #[cfg(test)]
        #[derive(Deserialize)]
        #[serde(
            tag = "op",
            remote = "EditOperation",
            rename_all = "camelCase",
            rename_all_fields = "camelCase",
            deny_unknown_fields
        )]
        #[allow(dead_code)]
        enum EditOperationTagged { $($variants)* }
    };
}

edit_operation! {
    /// What a user would type into each cell, parsed against the cell's current number format.
    SetCellInputs {
        target: RangeTarget,
        inputs: Vec<Vec<String>>,
    },
    #[doc(hidden)]
    #[serde(rename(serialize = "setCellInputs"), skip_deserializing)]
    SetCopiedCellInputs {
        target: RangeTarget,
        inputs: Vec<Vec<String>>,
        copy_from: CopyFrom,
    },
    SetCellValues {
        target: RangeTarget,
        values: Vec<Vec<CellValue>>,
    },
    /// Formula source without the leading `=`, stored as a formula whatever the cell's format.
    SetFormulas {
        target: RangeTarget,
        formulas: Vec<Vec<String>>,
    },
    #[doc(hidden)]
    #[serde(rename(serialize = "setFormulas"), skip_deserializing)]
    SetCopiedFormulas {
        target: RangeTarget,
        formulas: Vec<Vec<String>>,
        copy_from: CopyFrom,
    },
    /// Relative mutations resolve against each cell's current format.
    SetNumberFormat {
        target: RangeTarget,
        #[serde(deserialize_with = "number_format")]
        format: NumberFormatMutation,
    },
    PatchStyle {
        target: RangeTarget,
        patch: StylePatch,
    },
    ApplyFormat {
        target: RangeTarget,
        source: RangeTarget,
    },
    FillRange {
        source: RangeTarget,
        target: RangeTarget,
    },
    MoveRange {
        source: RangeTarget,
        target: RangeTarget,
    },
    /// Copies stored contents, shifting formulas, with formats and contained merges, once for
    /// each time the source fits into the target. Refuses `history: "none"`.
    CopyRange {
        source: RangeTarget,
        target: RangeTarget,
    },
    #[serde(rename = "setColumnWidth")]
    SetColumnWidth {
        target: RangeTarget,
        #[serde(deserialize_with = "Deserialize::deserialize")]
        width: Option<f64>,
    },
    #[serde(rename = "setRowHeight")]
    SetRowHeight {
        target: RangeTarget,
        #[serde(deserialize_with = "Deserialize::deserialize")]
        height: Option<f64>,
    },
    #[serde(rename = "setColumnsHidden")]
    SetColumnsHidden {
        target: RangeTarget,
        hidden: bool,
    },
    #[serde(rename = "setRowsHidden")]
    SetRowsHidden {
        target: RangeTarget,
        hidden: bool,
    },
    /// The range only identifies the sheet.
    #[serde(rename = "setFreezePanes")]
    SetFreezePanes {
        target: RangeTarget,
        rows: f64,
        columns: f64,
    },
    #[serde(rename = "mergeCells")]
    MergeCells {
        target: RangeTarget,
        #[serde(default)]
        across: bool,
    },
    #[serde(rename = "unmergeCells")]
    UnmergeCells {
        target: RangeTarget,
    },
    #[serde(rename = "setAutoFilter")]
    SetAutoFilter {
        target: RangeTarget,
        enabled: bool,
    },
    /// Makes a table of the target, header and totals rows included.
    #[serde(rename = "addTable")]
    AddTable {
        target: RangeTarget,
        name: String,
        #[serde(rename = "headerRow", default = "enabled")]
        header_row: bool,
        #[serde(rename = "totalsRow", default)]
        totals_row: bool,
        /// A built-in style; null draws none.
        #[serde(default = "default_table_style")]
        style: Option<String>,
    },
    AddConditionalFormat {
        target: RangeTarget,
        #[serde(with = "conditional_rule")]
        rule: ConditionalRule,
    },
    RemoveConditionalFormat {
        #[serde(rename = "sheetId", with = "sheet_anchor")]
        target: RangeTarget,
        rule_id: String,
    },
    /// Puts `rule` on the target, taking its cells from the rules they had.
    AddDataValidation {
        target: RangeTarget,
        rule: Box<DataValidationRule>,
    },
    /// Leaves the target's cells without a data validation.
    RemoveDataValidation {
        target: RangeTarget,
    },
    SetDefinedName {
        name: String,
        refers_to: String,
        #[serde(
            default,
            with = "optional_sheet_anchor",
            skip_serializing_if = "Option::is_none"
        )]
        scope: Option<RangeTarget>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        hidden: Option<bool>,
    },
    DeleteDefinedName {
        name: String,
        #[serde(
            default,
            with = "optional_sheet_anchor",
            skip_serializing_if = "Option::is_none"
        )]
        scope: Option<RangeTarget>,
    },
    /// Literal replacement in each cell's entered text inside `target`, case-insensitive
    /// unless `match_case`; the result is entered as if typed, as `setCellInputs` does.
    ///
    /// `values` reports formula cells as skipped; `formulas` rewrites them too. Dates,
    /// booleans, errors, merged followers, array-filled and locked cells are skipped; a
    /// rich text cell or an entry that would not parse is refused alone while the rest
    /// applies. Limit exhaustion refuses the whole batch. It takes no `expect` guards.
    ReplaceText {
        target: RangeTarget,
        query: String,
        replacement: String,
        /// Match only a cell whose whole searched text equals `query`.
        #[serde(default)]
        entire_cell: bool,
        #[serde(default)]
        look_in: ReplaceLookIn,
        /// Match letter case exactly.
        #[serde(default)]
        match_case: bool,
        #[serde(default, skip_serializing_if = "ReplaceWithin::is_sheet")]
        within: ReplaceWithin,
    },
    InsertRows {
        target: RangeTarget,
        position: String,
    },
    InsertColumns {
        target: RangeTarget,
        position: String,
    },
    DeleteRows {
        target: RangeTarget,
    },
    DeleteColumns {
        target: RangeTarget,
    },
    AddSheet {
        #[serde(skip, default = "empty_sheet_target")]
        target: RangeTarget,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        name: Option<String>,
        #[serde(
            default,
            deserialize_with = "optional_sheet_index",
            skip_serializing_if = "Option::is_none"
        )]
        index: Option<u64>,
    },
    RemoveSheet {
        #[serde(rename = "sheetId", with = "sheet_operation_target")]
        target: RangeTarget,
    },
    MoveSheet {
        #[serde(rename = "sheetId", with = "sheet_operation_target")]
        target: RangeTarget,
        index: u64,
    },
    RenameSheet {
        #[serde(rename = "sheetId", with = "sheet_operation_target")]
        target: RangeTarget,
        name: String,
    },
}

impl<'de> Deserialize<'de> for EditOperation {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> std::result::Result<Self, D::Error> {
        struct Fields;

        impl<'de> Visitor<'de> for Fields {
            type Value = EditOperation;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("internally tagged enum EditOperation")
            }

            fn visit_map<A: MapAccess<'de>>(
                self,
                mut map: A,
            ) -> std::result::Result<Self::Value, A::Error> {
                let mut fields = serde_json::Map::new();
                while let Some(field) = map.next_key::<String>()? {
                    if fields.contains_key(&field) {
                        let twice = format!("duplicate field `{field}`");
                        return Err(A::Error::custom(twice));
                    }
                    fields.insert(field, map.next_value()?);
                }
                let name = fields.remove("op");
                read_operation(name, Value::Object(fields), |text| {
                    EditOperationDef::deserialize(text)
                })
                .map_err(A::Error::custom)
            }

            fn visit_seq<A: SeqAccess<'de>>(
                self,
                mut list: A,
            ) -> std::result::Result<Self::Value, A::Error> {
                let name = list.next_element()?;
                let mut items = Vec::new();
                while let Some(item) = list.next_element()? {
                    items.push(item);
                }
                read_operation(name, Value::Array(items), |text| {
                    EditOperationDef::deserialize(text)
                })
                .map_err(A::Error::custom)
            }
        }

        deserializer.deserialize_any(Fields)
    }
}

impl EditOperation {
    /// Returns the operation's target.
    /// Sheet removal, movement and renaming use a whole-sheet target.
    /// Sheet addition uses an empty target.
    /// Rule removal and scoped names use an A1 anchor on their sheet.
    /// Workbook-scoped names use an A1 anchor with an empty sheet ID.
    pub fn target(&self) -> &RangeTarget {
        match self {
            Self::SetCellInputs { target, .. }
            | Self::SetCopiedCellInputs { target, .. }
            | Self::SetCellValues { target, .. }
            | Self::SetFormulas { target, .. }
            | Self::SetCopiedFormulas { target, .. }
            | Self::SetNumberFormat { target, .. }
            | Self::PatchStyle { target, .. }
            | Self::ApplyFormat { target, .. }
            | Self::FillRange { target, .. }
            | Self::MoveRange { target, .. }
            | Self::CopyRange { target, .. }
            | Self::SetColumnWidth { target, .. }
            | Self::SetRowHeight { target, .. }
            | Self::SetColumnsHidden { target, .. }
            | Self::SetRowsHidden { target, .. }
            | Self::SetFreezePanes { target, .. }
            | Self::MergeCells { target, .. }
            | Self::UnmergeCells { target }
            | Self::SetAutoFilter { target, .. }
            | Self::AddTable { target, .. }
            | Self::AddConditionalFormat { target, .. }
            | Self::RemoveConditionalFormat { target, .. }
            | Self::AddDataValidation { target, .. }
            | Self::RemoveDataValidation { target }
            | Self::ReplaceText { target, .. }
            | Self::InsertRows { target, .. }
            | Self::InsertColumns { target, .. }
            | Self::DeleteRows { target }
            | Self::DeleteColumns { target }
            | Self::AddSheet { target, .. }
            | Self::RemoveSheet { target }
            | Self::MoveSheet { target, .. }
            | Self::RenameSheet { target, .. } => target,
            Self::SetDefinedName { scope, .. } | Self::DeleteDefinedName { scope, .. } => {
                static WORKBOOK_ANCHOR: LazyLock<RangeTarget> =
                    LazyLock::new(|| sheet_anchor_for(String::new()));
                scope.as_ref().unwrap_or(&WORKBOOK_ANCHOR)
            }
        }
    }

    fn copy_from(&self) -> Option<&CopyFrom> {
        match self {
            Self::SetCopiedCellInputs { copy_from, .. }
            | Self::SetCopiedFormulas { copy_from, .. } => Some(copy_from),
            _ => None,
        }
    }

    fn is_structure(&self) -> bool {
        matches!(
            self,
            Self::InsertRows { .. }
                | Self::InsertColumns { .. }
                | Self::DeleteRows { .. }
                | Self::DeleteColumns { .. }
                | Self::AddSheet { .. }
                | Self::RemoveSheet { .. }
                | Self::MoveSheet { .. }
                | Self::RenameSheet { .. }
        )
    }

    fn is_defined_name(&self) -> bool {
        matches!(
            self,
            Self::SetDefinedName { .. } | Self::DeleteDefinedName { .. }
        )
    }

    fn is_data_validation(&self) -> bool {
        matches!(
            self,
            Self::AddDataValidation { .. } | Self::RemoveDataValidation { .. }
        )
    }

    fn is_conditional_format(&self) -> bool {
        matches!(
            self,
            Self::AddConditionalFormat { .. } | Self::RemoveConditionalFormat { .. }
        )
    }
}

fn enabled() -> bool {
    true
}

fn default_table_style() -> Option<String> {
    Some(xlsx_model::table_style::DEFAULT_TABLE_STYLE.to_owned())
}

fn optional_sheet_index<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> std::result::Result<Option<u64>, D::Error> {
    u64::deserialize(deserializer).map(Some)
}

mod sheet_operation_target {
    pub(super) use super::sheet_anchor::serialize;
    use super::*;

    pub(super) fn deserialize<'de, D: Deserializer<'de>>(
        deserializer: D,
    ) -> std::result::Result<RangeTarget, D::Error> {
        Ok(RangeTarget {
            sheet_id: String::deserialize(deserializer)?,
            range: RangeAddress::A1 {
                a1: "A1:XFD1048576".to_owned(),
            },
        })
    }
}

type ConditionalRule = (String, Option<String>, Vec<String>, DifferentialFormat);

mod conditional_rule {
    use super::*;
    use serde::ser::SerializeStruct;

    pub(super) fn serialize<S: Serializer>(
        (kind, operator, formulas, format): &ConditionalRule,
        serializer: S,
    ) -> std::result::Result<S::Ok, S::Error> {
        let mut rule = serializer.serialize_struct("rule", 3 + usize::from(operator.is_some()))?;
        rule.serialize_field("type", kind)?;
        if let Some(operator) = operator {
            rule.serialize_field("operator", operator)?;
        }
        rule.serialize_field("formulas", formulas)?;
        rule.serialize_field("format", format)?;
        rule.end()
    }

    pub(super) fn deserialize<'de, D: Deserializer<'de>>(
        deserializer: D,
    ) -> std::result::Result<ConditionalRule, D::Error> {
        #[derive(Deserialize)]
        #[serde(deny_unknown_fields)]
        struct Rule {
            #[serde(rename = "type")]
            kind: String,
            operator: Option<String>,
            formulas: Vec<String>,
            format: DifferentialFormat,
        }
        let Rule {
            kind,
            operator,
            formulas,
            format,
        } = Rule::deserialize(deserializer)?;
        Ok((kind, operator, formulas, format))
    }
}

fn sheet_anchor_for(sheet_id: String) -> RangeTarget {
    RangeTarget {
        sheet_id,
        range: RangeAddress::A1 {
            a1: "A1".to_owned(),
        },
    }
}

mod sheet_anchor {
    use super::*;

    pub(super) fn serialize<S: Serializer>(
        target: &RangeTarget,
        serializer: S,
    ) -> std::result::Result<S::Ok, S::Error> {
        serializer.serialize_str(&target.sheet_id)
    }

    pub(super) fn deserialize<'de, D: Deserializer<'de>>(
        deserializer: D,
    ) -> std::result::Result<RangeTarget, D::Error> {
        String::deserialize(deserializer).map(sheet_anchor_for)
    }
}

mod optional_sheet_anchor {
    use super::*;

    pub(super) fn serialize<S: Serializer>(
        target: &Option<RangeTarget>,
        serializer: S,
    ) -> std::result::Result<S::Ok, S::Error> {
        target
            .as_ref()
            .map(|anchor| &anchor.sheet_id)
            .serialize(serializer)
    }

    pub(super) fn deserialize<'de, D: Deserializer<'de>>(
        deserializer: D,
    ) -> std::result::Result<Option<RangeTarget>, D::Error> {
        Option::<String>::deserialize(deserializer).map(|id| id.map(sheet_anchor_for))
    }
}

/// Accepts `"percent"` as well as `{"type": "percent"}`.
fn number_format<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> std::result::Result<NumberFormatMutation, D::Error> {
    let value = match Value::deserialize(deserializer)? {
        Value::String(kind) => serde_json::json!({ "type": kind }),
        value => value,
    };
    read_value(value).map_err(D::Error::custom)
}

#[doc(hidden)]
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CopyFrom {
    sheet_id: String,
    row: i64,
    col: i64,
    a1: String,
}

impl CopyFrom {
    fn origin(&self) -> std::result::Result<CellRef, &'static str> {
        if !(0..i64::from(MAX_ROWS)).contains(&self.row)
            || !(0..i64::from(MAX_COLS)).contains(&self.col)
        {
            return Err("the copy source is outside the grid");
        }
        let origin = CellRef::new(self.row as u32, self.col as u32);
        if parse_cell(&self.a1) != Some(origin) {
            return Err("copyFrom.a1 does not match its row and column");
        }
        Ok(origin)
    }
}

#[derive(Deserialize)]
#[serde(
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
enum CopiedEdit {
    SetCellInputs {
        target: RangeTarget,
        inputs: Vec<Vec<String>>,
        copy_from: CopyFrom,
    },
    SetFormulas {
        target: RangeTarget,
        formulas: Vec<Vec<String>>,
        copy_from: CopyFrom,
    },
}

/// One batch step; on the wire the operation's fields sit beside `expect`.
#[derive(Clone, Debug, PartialEq)]
pub struct EditStep {
    pub operation: EditOperation,
    pub expect: Option<StepGuard>,
}

impl EditStep {
    pub fn new(operation: EditOperation) -> Self {
        Self {
            operation,
            expect: None,
        }
    }

    fn guards_source(&self) -> bool {
        self.expect
            .as_ref()
            .is_some_and(|guard| guard.source_inputs.is_some())
    }
}

impl Serialize for EditStep {
    fn serialize<S: Serializer>(&self, serializer: S) -> std::result::Result<S::Ok, S::Error> {
        let mut value = serde_json::to_value(&self.operation).map_err(S::Error::custom)?;
        if let (Some(expect), Value::Object(object)) = (&self.expect, &mut value) {
            object.insert(
                "expect".to_owned(),
                serde_json::to_value(expect).map_err(S::Error::custom)?,
            );
        }
        value.serialize(serializer)
    }
}

impl<'de> Deserialize<'de> for EditStep {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> std::result::Result<Self, D::Error> {
        let Value::Object(mut fields) = Value::deserialize(deserializer)? else {
            return Err(D::Error::custom("an edit step must be an object"));
        };
        let expect = fields.remove("expect").unwrap_or(Value::Null);
        let expect = read_value(expect).map_err(D::Error::custom)?;
        let name = fields.remove("op");
        let operation = if fields.contains_key("copyFrom")
            && matches!(
                name.as_ref().and_then(Value::as_str),
                Some("setCellInputs" | "setFormulas")
            ) {
            match read_operation(name, Value::Object(fields), |text| {
                CopiedEdit::deserialize(text)
            })
            .map_err(D::Error::custom)?
            {
                CopiedEdit::SetCellInputs {
                    target,
                    inputs,
                    copy_from,
                } => EditOperation::SetCopiedCellInputs {
                    target,
                    inputs,
                    copy_from,
                },
                CopiedEdit::SetFormulas {
                    target,
                    formulas,
                    copy_from,
                } => EditOperation::SetCopiedFormulas {
                    target,
                    formulas,
                    copy_from,
                },
            }
        } else {
            read_operation(name, Value::Object(fields), |text| {
                EditOperationDef::deserialize(text)
            })
            .map_err(D::Error::custom)?
        };
        Ok(Self { operation, expect })
    }
}

#[derive(Clone, Copy, Debug, Default, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CalculationRequest {
    /// The serial date volatile functions see; omitted, they have no clock.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub now_serial: Option<f64>,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EditRequest {
    pub expect_version: DocumentVersion,
    #[serde(default)]
    pub source: EditSource,
    #[serde(default)]
    pub history: EditHistory,
    #[serde(default)]
    pub calculation: CalculationRequest,
    pub steps: Vec<EditStep>,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
#[non_exhaustive]
pub enum EditFailureCode {
    StaleVersion,
    MissingTarget,
    ContentMismatch,
    OverlappingSteps,
    LockedTarget,
    Unsupported,
    InvalidStep,
    LimitExceeded,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditFailure {
    pub code: EditFailureCode,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub conflicting_step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub target: Option<RangeTarget>,
    pub message: String,
}

impl EditFailure {
    fn at(mut self, step_index: u32) -> Self {
        self.step_index = Some(step_index);
        self
    }
}

/// A policy refusal; the workbook is untouched at `version`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditRefusal {
    pub version: DocumentVersion,
    pub failure: EditFailure,
}

pub(super) fn failure(
    code: EditFailureCode,
    message: String,
    target: Option<RangeTarget>,
) -> EditFailure {
    EditFailure {
        code,
        step_index: None,
        conflicting_step_index: None,
        target,
        message,
    }
}

pub(super) fn refusal(version: DocumentVersion, failure: EditFailure) -> EditRefusal {
    EditRefusal { version, failure }
}

/// What one `replaceText` step searched and changed. Present only for that operation.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReplaceStats {
    /// Cells whose searched text matched `query`, including cells that could not be rewritten.
    pub matched: u32,
    /// Cells whose stored input changed.
    pub replaced: u32,
    /// Formula cells whose result matched in `values` mode; replacement leaves them untouched.
    pub skipped_formulas: u32,
    /// Matches on merged followers, array fills or locked cells of a protected sheet.
    pub skipped_locked: u32,
    /// Dates, booleans and errors whose displayed or entered text matched; they are untouched.
    #[serde(default)]
    pub skipped_values: u32,
    /// A1 references of the first skipped values, at most 10,000.
    #[serde(default)]
    pub skipped_cells: Vec<String>,
    /// Matched cells left unchanged because their new entry cannot be stored, at most 10,000.
    #[serde(default)]
    pub refused_cells: Vec<RefusedCell>,
    /// Every refused cell, including those past the `refused_cells` cap.
    #[serde(default)]
    pub refused: u32,
}

/// One matched cell a replace left unchanged, and why.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RefusedCell {
    /// A1 reference on the step's sheet.
    pub cell: String,
    pub reason: String,
}

fn refuse_cell(stats: &mut ReplaceStats, cell: CellRef, reason: String) {
    stats.refused = stats.refused.saturating_add(1);
    if stats.refused_cells.len() < MAX_DIAGNOSTIC_CELLS {
        stats.refused_cells.push(RefusedCell {
            cell: cell.to_a1(),
            reason,
        });
    }
}

/// What one step did, in request order.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditReceipt {
    pub step_index: u32,
    pub changed: bool,
    pub target: RangeTarget,
    /// Row-major. Empty for layout steps and `copyRange`.
    pub changed_cells: Vec<CellTarget>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub replace: Option<ReplaceStats>,
}

/// What one step would do against the validated state. It reserves nothing.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditPreview {
    pub step_index: u32,
    pub target: RangeTarget,
    pub would_change: bool,
    pub changed_cell_count: u32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub replace: Option<ReplaceStats>,
}

/// What recalculating after an applied batch did beyond the cells it wrote.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditCalculation {
    /// Dependents whose value moved.
    pub changed: Vec<CellTarget>,
    pub cycle_cells: Vec<CellTarget>,
    pub limited_cells: Vec<CellTarget>,
    /// Whether a list stopped at 10,000 cells.
    pub truncated: bool,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditValidation {
    pub base_version: DocumentVersion,
    pub would_apply: bool,
    pub previews: Vec<EditPreview>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditApplication {
    pub base_version: DocumentVersion,
    pub version: DocumentVersion,
    /// False when every step was a no-op: no history, update or version change.
    pub applied: bool,
    pub source: EditSource,
    pub receipts: Vec<EditReceipt>,
    /// Sheets whose cells the batch or its recalculation changed, as ids in sheet order.
    pub changed_sheets: Vec<String>,
    pub calculation: EditCalculation,
}

pub type ValidationOutcome = std::result::Result<EditValidation, EditRefusal>;
pub type EditOutcome = std::result::Result<EditApplication, EditRefusal>;

/// The JSON wire form of an outcome: the success body or the refusal, tagged with `ok`.
pub fn outcome_json<T: Serialize>(
    outcome: &std::result::Result<T, EditRefusal>,
) -> serde_json::Result<String> {
    match outcome {
        Ok(body) => tagged_json(body, true),
        Err(refusal) => tagged_json(refusal, false),
    }
}

/// Reads `value` by way of its text. Read straight from a [`Value`] it would need the readers of
/// everything in it a second time. A tree takes many times the room of its text, so it goes before
/// the text is read.
fn read_value<T: DeserializeOwned>(value: Value) -> std::result::Result<T, String> {
    let text = value.to_string();
    drop(value);
    serde_json::from_str(&text).map_err(|error| read_error(&error, &text))
}

/// Reads the operation `name` with the `fields` that stand beside its `op`, or after it in a list.
fn read_operation<T>(
    name: Option<Value>,
    mut fields: Value,
    read: impl FnOnce(
        &mut serde_json::Deserializer<serde_json::de::StrRead<'_>>,
    ) -> serde_json::Result<T>,
) -> std::result::Result<T, String> {
    let name = match name {
        Some(name) if name.is_string() => name,
        Some(name) => return Err(unexpected(&name, "variant identifier")),
        None => return Err("missing field `op`".to_owned()),
    };
    name_kinds(&mut fields);
    let text = format!("{{{name}:{fields}}}");
    drop(fields);
    read(&mut serde_json::Deserializer::from_str(&text)).map_err(|error| read_error(&error, &text))
}

/// Writes the names of ranges and values whose `kind` is given by its number, as a request may.
fn name_kinds(fields: &mut Value) {
    fn name(tagged: Option<&mut Value>, kinds: &[&str]) {
        let kind = match tagged {
            Some(Value::Object(fields)) => fields.get_mut("kind"),
            Some(Value::Array(items)) => items.first_mut(),
            _ => None,
        };
        let Some(kind) = kind else { return };
        let index = kind.as_u64().and_then(|index| usize::try_from(index).ok());
        if let Some(name) = index.and_then(|index| kinds.get(index)) {
            *kind = Value::from(*name);
        }
    }
    fn in_target(target: &mut Value) {
        let range = match target {
            Value::Object(target) => target.get_mut("range"),
            Value::Array(target) => target.get_mut(1),
            _ => None,
        };
        name(range, &["a1", "rowCol"]);
    }
    fn in_rows(rows: &mut Value) {
        let rows = rows.as_array_mut().into_iter().flatten();
        for cell in rows.filter_map(Value::as_array_mut).flatten() {
            name(Some(cell), &["empty", "number", "text", "bool", "error"]);
        }
    }
    match fields {
        Value::Object(fields) => {
            for (field, value) in fields {
                match field.as_str() {
                    "target" | "source" => in_target(value),
                    "values" => in_rows(value),
                    _ => {}
                }
            }
        }
        // in a list a target begins with the id of its sheet, values begin with a row
        Value::Array(items) => {
            for item in items {
                let row = item.get(0).is_some_and(Value::is_array);
                if row { in_rows(item) } else { in_target(item) }
            }
        }
        _ => {}
    }
}

/// The words of an `error` in `text`, which nobody sees, so without its place there. Where a name
/// was expected they say what stood there, as they do for a value.
fn read_error(error: &serde_json::Error, text: &str) -> String {
    let words = error.to_string();
    let place = format!(" at line {} column {}", error.line(), error.column());
    let words = words.strip_suffix(&place).unwrap_or(&words);
    let rest = text.get(error.column().saturating_sub(1)..).unwrap_or("");
    if words != "expected value" {
        return words.to_owned();
    }
    if rest.starts_with('}') {
        return "invalid value: map, expected map with a single key".to_owned();
    }
    match Value::deserialize(&mut serde_json::Deserializer::from_str(rest)) {
        Ok(found) => unexpected(&found, "string or map"),
        Err(_) => words.to_owned(),
    }
}

/// serde's words for `found` where `expected` should stand.
fn unexpected(found: &Value, expected: &str) -> String {
    use serde::de::Unexpected;
    let found = match found {
        Value::Null => Unexpected::Unit,
        Value::Bool(value) => Unexpected::Bool(*value),
        Value::Number(value) => match (value.as_u64(), value.as_i64()) {
            (Some(value), _) => Unexpected::Unsigned(value),
            (_, Some(value)) => Unexpected::Signed(value),
            _ => Unexpected::Float(value.as_f64().unwrap_or(f64::NAN)),
        },
        Value::String(value) => Unexpected::Str(value),
        Value::Array(_) => Unexpected::Seq,
        Value::Object(_) => Unexpected::Map,
    };
    serde_json::Error::invalid_type(found, &expected).to_string()
}

/// The properties a style patch writes, clears included.
fn style_claims(patch: &StylePatch) -> Vec<StyleProperty> {
    let mut claims = Vec::new();
    for (written, property) in [
        (patch.bold.is_some(), StyleProperty::Bold),
        (patch.italic.is_some(), StyleProperty::Italic),
        (patch.underline.is_some(), StyleProperty::Underline),
        (patch.strikethrough.is_some(), StyleProperty::Strikethrough),
        (patch.font_family.is_some(), StyleProperty::FontFamily),
        (patch.font_size.is_some(), StyleProperty::FontSize),
        (patch.text_color.is_some(), StyleProperty::TextColor),
        (patch.fill_color.is_some(), StyleProperty::FillColor),
        (patch.border.is_some(), StyleProperty::Borders),
        (
            patch.horizontal_alignment.is_some(),
            StyleProperty::HorizontalAlignment,
        ),
        (
            patch.vertical_alignment.is_some(),
            StyleProperty::VerticalAlignment,
        ),
        (patch.text_wrapping.is_some(), StyleProperty::TextWrapping),
    ] {
        if written || patch.clear.contains(&property) {
            claims.push(property);
        }
    }
    claims
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum LayoutClaim {
    Columns,
    Rows,
    FreezePane,
    Merge,
    AutoFilter,
    ConditionalFormat,
    DataValidation,
    Table,
}

impl LayoutClaim {
    fn of(operation: &EditOperation) -> Option<Self> {
        Some(match operation {
            EditOperation::SetColumnWidth { .. } | EditOperation::SetColumnsHidden { .. } => {
                Self::Columns
            }
            EditOperation::SetRowHeight { .. } | EditOperation::SetRowsHidden { .. } => Self::Rows,
            EditOperation::SetFreezePanes { .. } => Self::FreezePane,
            EditOperation::MergeCells { .. } | EditOperation::UnmergeCells { .. } => Self::Merge,
            EditOperation::SetAutoFilter { .. } => Self::AutoFilter,
            EditOperation::AddTable { .. } => Self::Table,
            EditOperation::AddConditionalFormat { .. }
            | EditOperation::RemoveConditionalFormat { .. } => Self::ConditionalFormat,
            EditOperation::AddDataValidation { .. }
            | EditOperation::RemoveDataValidation { .. } => Self::DataValidation,
            _ => return None,
        })
    }

    fn overlaps(self, left: CellRange, right: CellRange) -> bool {
        match self {
            Self::Columns => left.start.col <= right.end.col && right.start.col <= left.end.col,
            Self::Rows => left.start.row <= right.end.row && right.start.row <= left.end.row,
            Self::FreezePane | Self::AutoFilter | Self::ConditionalFormat => true,
            Self::Merge | Self::Table | Self::DataValidation => left.overlaps(&right),
        }
    }
}

#[derive(Default)]
struct Claims {
    content: bool,
    number_format: bool,
    style: Vec<StyleProperty>,
    all_style: bool,
    fill_source: Option<CellRange>,
    layout: Option<LayoutClaim>,
}

impl Claims {
    fn of(operation: &EditOperation) -> Self {
        match operation {
            EditOperation::SetCellInputs { .. }
            | EditOperation::SetCopiedCellInputs { .. }
            | EditOperation::SetCellValues { .. }
            | EditOperation::SetFormulas { .. }
            | EditOperation::SetCopiedFormulas { .. }
            | EditOperation::MoveRange { .. }
            | EditOperation::ReplaceText { .. } => Self {
                content: true,
                ..Self::default()
            },
            EditOperation::SetNumberFormat { .. } => Self {
                number_format: true,
                ..Self::default()
            },
            EditOperation::PatchStyle { patch, .. } => Self {
                style: style_claims(patch),
                ..Self::default()
            },
            EditOperation::ApplyFormat { .. }
            | EditOperation::FillRange { .. }
            | EditOperation::CopyRange { .. } => Self {
                content: !matches!(operation, EditOperation::ApplyFormat { .. }),
                number_format: true,
                all_style: true,
                ..Self::default()
            },
            _ => Self {
                layout: LayoutClaim::of(operation),
                ..Self::default()
            },
        }
    }

    fn conflicts(&self, other: &Self, left: CellRange, right: CellRange) -> bool {
        if let Some(layout) = self.layout
            && other.layout == Some(layout)
        {
            return layout.overlaps(left, right);
        }
        let Some(shared) = overlap(left, right) else {
            return false;
        };
        // A fill source covers the overlap exactly when it contains its bottom-right corner.
        self.fill_source
            .is_none_or(|source| !source.contains(shared.end))
            && other
                .fill_source
                .is_none_or(|source| !source.contains(shared.end))
            && ((self.content && other.content)
                || (self.content && other.layout == Some(LayoutClaim::Merge))
                || (other.content && self.layout == Some(LayoutClaim::Merge))
                || matches!(
                    (self.layout, other.layout),
                    (Some(LayoutClaim::Table), Some(LayoutClaim::Merge))
                        | (Some(LayoutClaim::Merge), Some(LayoutClaim::Table))
                )
                || (self.number_format && other.number_format)
                || (self.all_style && !other.style.is_empty())
                || (other.all_style && !self.style.is_empty())
                || self
                    .style
                    .iter()
                    .any(|property| other.style.contains(property)))
    }
}

enum Effect {
    /// The cells whose content changes, with their new state.
    Content(Vec<(CellRef, CellState, Option<Op>)>),
    NumberFormat(NumberFormatMutation),
    /// `None` for a patch that writes nothing.
    Style(Option<StylePatch>),
    ApplyFormat(Option<CapturedFormat>),
    FillRange(Vec<Op>),
    CopyRange {
        ops: Vec<Op>,
        /// The source, when the target repeats it onto its own cells.
        unmoved: Option<CellRange>,
    },
    MoveRange {
        ops: Vec<Op>,
        answers: Vec<MovedAnswer>,
        destination: CellRange,
    },
    Layout(Vec<Op>),
}

#[derive(Default)]
struct EditBudget {
    visits: u64,
    format_sources: u64,
    units: u64,
    single_copy: bool,
}

struct Planned {
    index: u32,
    resolved: Resolved,
    target: RangeTarget,
    claims: Claims,
    effect: Effect,
    replace: Option<ReplaceStats>,
}

impl Planned {
    fn merge_writes(&self) -> usize {
        let (Effect::CopyRange { ops, .. } | Effect::Layout(ops)) = &self.effect else {
            return 0;
        };
        ops.iter()
            .filter(|op| matches!(op, Op::MergeCells { .. } | Op::UnmergeCells { .. }))
            .count()
    }
}

struct Plan {
    base_version: DocumentVersion,
    source: EditSource,
    history: EditHistory,
    keys: Vec<String>,
    steps: Vec<Planned>,
    changed: Vec<StepChanges>,
    /// `None` when no step changes anything.
    staged: Option<super::staging::PreparedCommit>,
}

struct StagedEdits {
    application: EditApplication,
    steps: Vec<Planned>,
    changed: Vec<StepChanges>,
    /// `None` when no step changes anything.
    outcome: Option<StagedOutcome>,
}

struct CopyCalculation {
    recalculated: (DepGraph, RecalcResult),
    /// Whether the graph still matches the workbook once the copy is in it.
    keeps_graph: bool,
}

type StagedOutcome = (
    super::staging::PreparedCommit,
    Option<(DepGraph, RecalcResult)>,
);

/// What applying a batch would do; see [`Workbook::preview_edits`].
///
/// For betteroffice-agents, no promise.
#[doc(hidden)]
#[derive(Clone, Debug, PartialEq)]
pub struct EditsPreview {
    pub application: EditApplication,
    pub cells: Vec<ProposedCellChange>,
    pub recalculated: Vec<RecalculatedCell>,
}

struct StructurePlan {
    target: RangeTarget,
    prepared: Option<PreparedOps>,
}

fn empty_sheet_target() -> RangeTarget {
    RangeTarget {
        sheet_id: String::new(),
        range: RangeAddress::A1 { a1: String::new() },
    }
}

fn validate_structure_sheet_name(name: &str) -> Result<()> {
    let whitespace = |ch| {
        matches!(
            ch,
            '\t'..='\r'
                | ' '
                | '\u{a0}'
                | '\u{1680}'
                | '\u{2000}'..='\u{200a}'
                | '\u{2028}'
                | '\u{2029}'
                | '\u{202f}'
                | '\u{205f}'
                | '\u{3000}'
                | '\u{feff}'
        )
    };
    if utf16_units(name) > 31
        || name.eq_ignore_ascii_case("History")
        || name.chars().all(whitespace)
    {
        return Err(Error::InvalidOperation(format!(
            "invalid sheet name: {name:?}"
        )));
    }
    validate_sheet_name(name)
}

fn structure_failure(error: &Error) -> Option<EditFailureCode> {
    Some(match error {
        Error::LockedTarget(_) => EditFailureCode::LockedTarget,
        Error::SheetOutOfRange(_) | Error::Operation(OpError::SheetNotFound(_)) => {
            EditFailureCode::MissingTarget
        }
        Error::NoSheets
        | Error::CellOutOfRange(_)
        | Error::InvalidOperation(_)
        | Error::Operation(OpError::SheetIndexOutOfRange(_) | OpError::SheetNameNotWritable) => {
            EditFailureCode::InvalidStep
        }
        Error::CollaborativeStructureOperation
        | Error::CollaborativeSheetPosition
        | Error::CollaborativeStructureChanged
        | Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(_))
        | Error::Operation(_) => EditFailureCode::Unsupported,
        Error::CollaborationDataTooLarge { .. } => EditFailureCode::LimitExceeded,
        _ => return None,
    })
}

#[derive(Clone, Default)]
struct StepChanges {
    cells: BTreeSet<(SheetId, u32, u32)>,
    layout: bool,
}

impl StepChanges {
    fn any(&self) -> bool {
        self.layout || !self.cells.is_empty()
    }
}

fn layout_ops(
    operation: &EditOperation,
    resolved: Resolved,
    sheet_model: &Sheet,
    limit: usize,
    collaborative: bool,
) -> Result<Vec<Op>> {
    let Resolved { sheet, range } = resolved;
    let cols = (range.start.col..=range.end.col).take(limit);
    let rows = (range.start.row..=range.end.row).take(limit);
    Ok(match operation {
        EditOperation::SetColumnWidth { width, .. } => cols
            .map(|col| Op::SetColWidth {
                sheet,
                col,
                width: *width,
            })
            .collect(),
        EditOperation::SetRowHeight { height, .. } => rows
            .map(|row| Op::SetRowHeight {
                sheet,
                row,
                height: *height,
            })
            .collect(),
        EditOperation::SetColumnsHidden { hidden, .. } => cols
            .map(|col| Op::SetColVisibility {
                sheet,
                col,
                hidden: *hidden,
            })
            .collect(),
        EditOperation::SetRowsHidden { hidden, .. } => rows
            .map(|row| Op::SetRowVisibility {
                sheet,
                row,
                hidden: *hidden,
            })
            .collect(),
        EditOperation::SetFreezePanes { rows, columns, .. } => {
            if !(0.0..f64::from(MAX_ROWS)).contains(rows)
                || !(0.0..f64::from(MAX_COLS)).contains(columns)
                || rows.fract() != 0.0
                || columns.fract() != 0.0
            {
                return Err(Error::InvalidOperation(
                    "freeze pane is out of range".to_owned(),
                ));
            }
            let (rows, cols) = (*rows as u32, *columns as u32);
            vec![Op::SetFreezePane {
                sheet,
                pane: (rows != 0 || cols != 0)
                    .then(|| FreezePane::new(rows, cols, CellRef::new(rows, cols))),
            }]
        }
        EditOperation::MergeCells { across: true, .. } => rows
            .map(|row| Op::MergeCells {
                sheet,
                range: CellRange {
                    start: CellRef::new(row, range.start.col),
                    end: CellRef::new(row, range.end.col),
                },
            })
            .collect(),
        EditOperation::MergeCells { .. } => vec![Op::MergeCells { sheet, range }],
        EditOperation::UnmergeCells { .. } => {
            let mut ops = Vec::new();
            for merged in sheet_model
                .merges
                .iter()
                .filter(|merged| merged.overlaps(&range))
            {
                if !range.contains(merged.start) || !range.contains(merged.end) {
                    return Err(Error::InvalidOperation(format!(
                        "the target partly overlaps merge {}",
                        merged.to_a1()
                    )));
                }
                ops.push(Op::UnmergeCells {
                    sheet,
                    range: *merged,
                });
                if ops.len() == limit {
                    break;
                }
            }
            ops
        }
        EditOperation::SetAutoFilter { enabled, .. } => vec![Op::SetAutoFilter {
            sheet,
            range: enabled.then_some(range),
        }],
        EditOperation::AddTable {
            name,
            header_row,
            totals_row,
            style,
            ..
        } => vec![Op::AddTable {
            sheet,
            range,
            name: name.clone(),
            header_row: *header_row,
            totals_row: *totals_row,
            style: style.clone(),
        }],
        EditOperation::AddConditionalFormat {
            rule: (kind, operator, formulas, format),
            ..
        } => {
            let cleaned =
                xlsx_ops::validate_conditional_format(kind, operator.as_deref(), formulas, format)?;
            if collaborative && cleaned.iter().any(|formula| formula.starts_with('=')) {
                return Err(OpError::InvalidConditionalFormat(
                    "conditional format formulas are not in stored form".to_owned(),
                )
                .into());
            }
            vec![Op::AddConditionalFormat {
                sheet,
                range,
                kind: kind.clone(),
                operator: operator.clone(),
                formulas: if collaborative {
                    cleaned
                } else {
                    formulas.clone()
                },
                format: format.clone(),
            }]
        }
        EditOperation::RemoveConditionalFormat { rule_id, .. } => {
            vec![Op::RemoveConditionalFormat {
                sheet,
                id: rule_id.clone(),
            }]
        }
        EditOperation::AddDataValidation { rule, .. } => vec![Op::AddDataValidation {
            sheet,
            range,
            rule: (**rule).clone(),
        }],
        EditOperation::RemoveDataValidation { .. } => {
            vec![Op::RemoveDataValidation { sheet, range }]
        }
        _ => unreachable!("only layout operations lower to layout ops"),
    })
}

fn layout_changed(model: &xlsx_model::Workbook, sheet: SheetId, inverse: &[Op]) -> bool {
    let sheet = model.sheet(sheet);
    inverse.iter().any(|op| match op {
        Op::RestoreColDimension {
            col,
            width,
            hidden_width,
            ..
        } => sheet.is_some_and(|sheet| {
            sheet.col_widths.get(col) != width.as_ref()
                || sheet.hidden_col_widths.get(col) != hidden_width.as_ref()
        }),
        Op::RestoreRowDimension {
            row,
            height,
            hidden_height,
            ..
        } => sheet.is_some_and(|sheet| {
            sheet.row_heights.get(row) != height.as_ref()
                || sheet.hidden_row_heights.get(row) != hidden_height.as_ref()
        }),
        Op::SetFreezePane { pane, .. } => sheet.is_some_and(|sheet| sheet.freeze_pane != *pane),
        Op::RestoreAutoFilter { filter, .. } => {
            sheet.is_some_and(|sheet| sheet.auto_filter != *filter)
        }
        Op::SetDefinedNames { defined_names } => model.defined_names != *defined_names,
        Op::SetDataValidations { from, edits, .. } => {
            sheet.is_some_and(|sheet| sheet.data_validation_edits[*from as usize..] != *edits)
        }
        _ => true,
    })
}

/// Whether `ops` only take data validations from cells that have none.
fn operation_clears_nothing(workbook: &Workbook, ops: &[Op]) -> Result<bool> {
    match ops {
        [Op::RemoveDataValidation { sheet, range }] => {
            Ok(workbook.data_validations(*sheet, Some(*range))?.is_empty())
        }
        _ => Ok(false),
    }
}

fn layout_failure(error: &Error) -> Option<EditFailureCode> {
    Some(match error {
        Error::Operation(OpError::TooManyDefinedNames) => EditFailureCode::LimitExceeded,
        Error::Operation(OpError::ConditionalFormatNotFound(_) | OpError::SheetNotFound(_)) => {
            EditFailureCode::MissingTarget
        }
        Error::CollaborativeState(message) if message == "too many sheet merge edits" => {
            EditFailureCode::LimitExceeded
        }
        Error::CollaborativeStructureOperation
        | Error::CollaborativeSheetPosition
        | Error::CollaborativeStructureChanged => EditFailureCode::Unsupported,
        Error::InvalidOperation(_)
        | Error::Operation(
            OpError::InvalidAutoFilter(_)
            | OpError::InvalidTable(_)
            | OpError::InvalidConditionalFormat(_)
            | OpError::InvalidDataValidation(_)
            | OpError::InvalidDefinedName(_),
        ) => EditFailureCode::InvalidStep,
        _ => return None,
    })
}

fn name_table_operation(op: &Op) -> bool {
    matches!(op, Op::SetDefinedName { .. } | Op::DeleteDefinedName { .. })
}

fn writes_filter_or_name(op: &Op) -> bool {
    matches!(op, Op::SetAutoFilter { .. }) || name_table_operation(op)
}

fn matrix_fits<T>(matrix: &[Vec<T>], resolved: Resolved) -> bool {
    matrix.len() == resolved.rows() && matrix.iter().all(|row| row.len() == resolved.cols())
}

fn utf16_units(text: &str) -> u64 {
    text.encode_utf16().count() as u64
}

fn guard_text_units(step: &EditStep) -> u64 {
    step.expect
        .iter()
        .flat_map(|guard| guard.cells.iter().flatten())
        .map(|guard| {
            guard.display_text.as_deref().map_or(0, utf16_units)
                + guard
                    .formula
                    .as_ref()
                    .and_then(Option::as_deref)
                    .map_or(0, utf16_units)
                + match &guard.value {
                    Some(CellValue::Text { value }) => utf16_units(value),
                    _ => 0,
                }
        })
        .sum()
}

fn fill_text_units(sheet: &Sheet, source: CellRange, target: CellRange, remaining: u64) -> u64 {
    let rows = source.end.row - source.start.row + 1;
    let cols = source.end.col - source.start.col + 1;
    let mut units = 0;
    for at in cells_in(source) {
        let row_copies = u64::from((target.end.row - at.row) / rows + 1);
        let col_copies = u64::from((target.end.col - at.col) / cols + 1);
        let copies = row_copies * col_copies - 1;
        if copies > 0
            && let Some(cell) = sheet.cell(at)
        {
            let value = match &cell.value {
                CellValue::Text { value } => utf16_units(value),
                _ => 0,
            };
            let formula = cell.formula.as_deref().map_or(0, utf16_units);
            units += copies * (value + formula);
            if units > remaining {
                break;
            }
        }
    }
    units
}

/// Lowercased text plus each original char boundary as (folded, original) byte offsets.
fn fold_case(text: &str) -> (String, Vec<(usize, usize)>) {
    let mut folded = String::with_capacity(text.len());
    let mut bounds = Vec::with_capacity(text.len() + 1);
    for (at, ch) in text.char_indices() {
        bounds.push((folded.len(), at));
        folded.extend(super::caseless(ch));
    }
    bounds.push((folded.len(), text.len()));
    (folded, bounds)
}

/// Byte ranges in `text` of non-overlapping `query` matches, left to right.
fn match_ranges(text: &str, query: &str, match_case: bool) -> Vec<(usize, usize)> {
    if query.is_empty() {
        return Vec::new();
    }
    if match_case {
        return text
            .match_indices(query)
            .map(|(at, found)| (at, at + found.len()))
            .collect();
    }
    let (haystack, bounds) = fold_case(text);
    let (needle, _) = fold_case(query);
    let original = |offset: usize| {
        bounds
            .binary_search_by_key(&offset, |&(folded, _)| folded)
            .ok()
            .map(|index| bounds[index].1)
    };
    let mut ranges = Vec::new();
    let mut from = 0;
    while let Some(found) = haystack[from..].find(needle.as_str()) {
        let start = from + found;
        let end = start + needle.len();
        if let (Some(first), Some(last)) = (original(start), original(end)) {
            ranges.push((first, last));
            from = end;
        } else {
            from = start + haystack[start..].chars().next().map_or(1, char::len_utf8);
        }
    }
    ranges
}

/// Whether `text` matches `query` as Excel's Find does: case-insensitive unless `match_case`.
pub(super) fn text_matches(text: &str, query: &str, entire_cell: bool, match_case: bool) -> bool {
    if !entire_cell {
        !match_ranges(text, query, match_case).is_empty()
    } else if match_case {
        text == query
    } else {
        fold_case(text).0 == fold_case(query).0
    }
}

/// Literal replacement; `None` when `text` does not match `query`.
fn replacement_match(
    text: &str,
    query: &str,
    replacement: &str,
    entire_cell: bool,
    match_case: bool,
) -> Option<String> {
    if entire_cell {
        return text_matches(text, query, true, match_case).then(|| replacement.to_owned());
    }
    let ranges = match_ranges(text, query, match_case);
    if ranges.is_empty() {
        return None;
    }
    let mut next = String::with_capacity(text.len());
    let mut last = 0;
    for (start, end) in ranges {
        next.push_str(&text[last..start]);
        next.push_str(replacement);
        last = end;
    }
    next.push_str(&text[last..]);
    Some(next)
}

fn validate_formula(
    source: &str,
    workbook: &xlsx_model::Workbook,
    sheet: SheetId,
) -> std::result::Result<(), String> {
    if source.is_empty() {
        return Err("is empty".to_owned());
    }
    if source.starts_with('=') {
        return Err("starts with `=`; pass the source without it".to_owned());
    }
    if source.len() > xlsx_calc::lexer::MAX_FORMULA_BYTES {
        return Err("exceeds the formula length limit".to_owned());
    }
    if xlsx_ops::is_formula_source(source) {
        return Ok(());
    }
    parse_formula_for_cell(source, workbook, sheet)
        .map(|_| ())
        .map_err(|error| format!("does not parse: {error}"))
}

fn overlap(left: CellRange, right: CellRange) -> Option<CellRange> {
    let start = CellRef::new(
        left.start.row.max(right.start.row),
        left.start.col.max(right.start.col),
    );
    let end = CellRef::new(
        left.end.row.min(right.end.row),
        left.end.col.min(right.end.col),
    );
    (start.row <= end.row && start.col <= end.col).then_some(CellRange { start, end })
}

/// The first cell of `range` that follows a merge or that an array formula fills; writes to
/// it would split it from its owner.
fn write_lock(sheet: &Sheet, range: CellRange) -> Option<(CellRef, &'static str)> {
    for merged in &sheet.merges {
        let Some(shared) = overlap(*merged, range) else {
            continue;
        };
        let owner = CellRef::new(merged.start.row, merged.start.col);
        let first = CellRef::new(shared.start.row, shared.start.col);
        if first != owner {
            return Some((first, "follows a merged cell"));
        }
        if shared.end.col > shared.start.col {
            return Some((
                CellRef::new(first.row, first.col + 1),
                "follows a merged cell",
            ));
        }
        if shared.end.row > shared.start.row {
            return Some((
                CellRef::new(first.row + 1, first.col),
                "follows a merged cell",
            ));
        }
    }
    sheet.array_formulas().find_map(|(_, filled)| {
        overlap(filled, range).map(|shared| {
            (
                CellRef::new(shared.start.row, shared.start.col),
                "is filled by an array formula",
            )
        })
    })
}

const EMPTY: CellValue = CellValue::Empty;

impl Workbook {
    fn guard_mismatch(
        &self,
        sheet: SheetId,
        at: CellRef,
        guard: &CellGuard,
        names: FormulaNames<'_>,
        export: &ExportText<'_>,
    ) -> Option<&'static str> {
        let stored = self.model.sheet(sheet).and_then(|sheet| sheet.cell(at));
        if let Some(value) = &guard.value
            && stored.map_or(&EMPTY, |cell| &cell.value) != value
        {
            return Some("value");
        }
        if let Some(formula) = &guard.formula
            && stored
                .and_then(|cell| cell.formula.as_deref())
                .map(|formula| display_formula(formula, names))
                != formula
                    .as_deref()
                    .map(|formula| display_formula(formula, names))
        {
            return Some("formula");
        }
        if let Some(text) = &guard.display_text {
            let matches = stored.map_or(text.is_empty(), |cell| {
                let code = format_code_for_cell(&self.model.styles, cell);
                let current = format_value(&cell.value, &code, self.model.date_system);
                current.text == *text
                    || export.symbol_text(sheet, at, cell, &current).as_ref() == Some(text)
            });
            if !matches {
                return Some("display text");
            }
        }
        None
    }

    fn plan_defined_name(
        &self,
        index: u32,
        step: &EditStep,
        keys: &[String],
    ) -> std::result::Result<Planned, EditFailure> {
        let requested = step.operation.target();
        let at = |code, message| failure(code, message, Some(requested.clone()));
        let (name, scope) = match &step.operation {
            EditOperation::SetDefinedName { name, scope, .. }
            | EditOperation::DeleteDefinedName { name, scope } => (name, scope),
            _ => {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "an edit step has no defined-name operation".into(),
                ));
            }
        };
        let resolved = scope
            .as_ref()
            .map(|anchor| self.resolve_target(keys, anchor))
            .transpose()?;
        if step.expect.is_some() {
            return Err(at(
                EditFailureCode::InvalidStep,
                "defined-name edits take no expect guards".into(),
            ));
        }
        if name.eq_ignore_ascii_case(FILTER_DATABASE_NAME) {
            return Err(at(
                EditFailureCode::Unsupported,
                "_xlnm._FilterDatabase can only be edited through AutoFilter".into(),
            ));
        }
        let scope = resolved.map(|anchor| anchor.sheet);
        let op = if let EditOperation::SetDefinedName {
            refers_to, hidden, ..
        } = &step.operation
        {
            let existing = self.model.defined_names.iter().find(|defined| {
                defined.local_sheet == scope && defined.name.eq_ignore_ascii_case(name)
            });
            let names = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
            Op::SetDefinedName {
                name: name.clone(),
                refers_to: committed_formula(
                    refers_to.clone(),
                    existing.map(|defined| defined.formula.as_str()),
                    names.visible_from(scope),
                ),
                scope,
                hidden: *hidden,
            }
        } else {
            if self.is_collaborative() && name.is_empty() {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "invalid or reserved defined name".into(),
                ));
            }
            Op::DeleteDefinedName {
                name: name.clone(),
                scope,
            }
        };
        let a1 = CellRef::new(0, 0);
        Ok(Planned {
            index,
            resolved: resolved.unwrap_or(Resolved {
                sheet: SheetId(u32::MAX),
                range: CellRange::new(a1, a1),
            }),
            target: requested.clone(),
            claims: Claims::default(),
            effect: Effect::Layout(vec![op]),
            replace: None,
        })
    }

    fn plan_move_step(
        &self,
        index: u32,
        step: &EditStep,
        source: &RangeTarget,
        keys: &[String],
        protection: ProtectedSheets,
    ) -> Result<std::result::Result<Planned, EditFailure>> {
        let target = step.operation.target();
        let at = |code, message| failure(code, message, Some(target.clone()));
        let refuse = |code, message| Ok(Err(at(code, message)));
        let source_sheet = match self.resolve_target_sheet(keys, source) {
            Ok(sheet) => sheet,
            Err(failure) => return Ok(Err(failure)),
        };
        let sheet = match self.resolve_target_sheet(keys, target) {
            Ok(sheet) => sheet,
            Err(failure) => return Ok(Err(failure)),
        };
        if source_sheet != sheet {
            return refuse(
                EditFailureCode::InvalidStep,
                "move source and target must be on the same sheet".to_owned(),
            );
        }
        let source = match parse_range(&source.range) {
            Ok(range) => Resolved { sheet, range },
            Err(message) => {
                return Ok(Err(failure(
                    EditFailureCode::InvalidStep,
                    message,
                    Some(source.clone()),
                )));
            }
        };
        let requested = match parse_range(&target.range) {
            Ok(range) => Resolved { sheet, range },
            Err(message) => return refuse(EditFailureCode::InvalidStep, message),
        };
        if requested.cells() != 1
            && (requested.rows() != source.rows() || requested.cols() != source.cols())
        {
            return refuse(
                EditFailureCode::InvalidStep,
                "move target must be one cell or match the source dimensions".to_owned(),
            );
        }
        let destination = match self.move_range_target(sheet, source.range, requested.range.start) {
            Ok(range) => range,
            Err(error @ Error::CellOutOfRange(_)) => {
                return refuse(EditFailureCode::InvalidStep, error.to_string());
            }
            Err(error @ Error::RangeTooLarge { .. }) => {
                return refuse(EditFailureCode::LimitExceeded, error.to_string());
            }
            Err(error @ Error::InvalidOperation(_)) => {
                return refuse(EditFailureCode::Unsupported, error.to_string());
            }
            Err(error) => return Err(error),
        };
        if let Err(error) = self.ensure_cells_writable(
            sheet,
            cells_in(source.range).chain(cells_in(destination)),
            protection,
        ) {
            match error {
                Error::LockedTarget(_) => {
                    return refuse(EditFailureCode::LockedTarget, error.to_string());
                }
                error => return Err(error),
            }
        }
        let shared =
            overlap(source.range, destination).map_or(0, |range| Resolved { sheet, range }.cells());
        let visits = source.cells() * 2 - shared
            + if step.expect.is_some() {
                requested.cells()
            } else {
                0
            };
        let cell_limit =
            || format!("a batch addresses at most {MAX_CELL_VISITS} target and guard cells");
        let text_limit =
            || format!("a batch carries at most {MAX_TEXT_UNITS} UTF-16 units of text");
        let Some(dependent_cells) = MAX_CELL_VISITS.checked_sub(visits) else {
            return refuse(EditFailureCode::LimitExceeded, cell_limit());
        };
        let Some(text_units) = MAX_TEXT_UNITS.checked_sub(guard_text_units(step)) else {
            return refuse(EditFailureCode::LimitExceeded, text_limit());
        };
        if source.range.start != destination.start {
            let source_text = self.sheet(sheet)?.cells_in_range(source.range).try_fold(
                text_units,
                |remaining, (_, cell)| {
                    let value = match &cell.value {
                        CellValue::Text { value } => utf16_units(value),
                        _ => 0,
                    };
                    remaining.checked_sub(value + cell.formula.as_deref().map_or(0, utf16_units))
                },
            );
            if source_text.is_none() {
                return refuse(EditFailureCode::LimitExceeded, text_limit());
            }
        }
        let defined = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
        if let Some(guard) = &step.expect {
            if guard.source_inputs.is_some() {
                return refuse(
                    EditFailureCode::InvalidStep,
                    SOURCE_GUARD_MISPLACED.to_owned(),
                );
            }
            if !matrix_fits(&guard.cells, requested) {
                return refuse(
                    EditFailureCode::InvalidStep,
                    format!(
                        "the guard must be {} rows of {} cells, one per target cell",
                        requested.rows(),
                        requested.cols()
                    ),
                );
            }
            let names = defined.visible_from(Some(sheet));
            let text = self.export_text();
            for (cell, guard) in requested.iter().zip(guard.cells.iter().flatten()) {
                if let Some(field) = self.guard_mismatch(sheet, cell, guard, names, &text) {
                    return refuse(
                        EditFailureCode::ContentMismatch,
                        format!("the {field} of {} does not match its guard", cell.to_a1()),
                    );
                }
            }
        }
        let budget = MoveBudget {
            text_units,
            dependent_cells,
        };
        let mut ops = match self.plan_move_range(
            sheet,
            source.range,
            destination,
            protection,
            Some(budget),
        ) {
            Ok(ops) => ops,
            Err(MoveError::Unsupported(error)) => {
                return refuse(EditFailureCode::Unsupported, error.to_string());
            }
            Err(MoveError::Workbook(error @ Error::LockedTarget(_))) => {
                return refuse(EditFailureCode::LockedTarget, error.to_string());
            }
            Err(MoveError::Workbook(error)) => return Err(error),
            Err(MoveError::TextLimit) => {
                return refuse(EditFailureCode::LimitExceeded, text_limit());
            }
            Err(MoveError::CellLimit) => {
                return refuse(EditFailureCode::LimitExceeded, cell_limit());
            }
        };
        if let Some(owner) = ops
            .iter()
            .filter_map(super::worksheet_edit_target)
            .find(|&owner| !self.is_worksheet(owner))
        {
            return refuse(
                EditFailureCode::Unsupported,
                format!("sheet {} is not an editable worksheet", owner.0),
            );
        }
        let answers = if ops.is_empty() {
            Vec::new()
        } else {
            self.moved_answers(sheet, source.range, destination, &ops)
        };
        ops.retain_mut(|op| {
            let Op::SetCell { sheet, at, cell } = op else {
                return true;
            };
            let current = current_cell_state(&self.model, *sheet, *at);
            let names = defined.visible_from(Some(*sheet));
            cell.formula = cell
                .formula
                .take()
                .map(|formula| committed_formula(formula, current.formula.as_deref(), names));
            *cell != current
        });
        Ok(Ok(Planned {
            index,
            resolved: requested,
            target: requested.target(keys),
            claims: Claims::of(&step.operation),
            effect: Effect::MoveRange {
                ops,
                answers,
                destination,
            },
            replace: None,
        }))
    }

    fn copy_merges(
        &self,
        source: Resolved,
        target: Resolved,
        requested: &RangeTarget,
        allow_protected: bool,
        (keys, planned): (&[String], &[Planned]),
    ) -> std::result::Result<Vec<Op>, EditFailure> {
        let at = |code, message| failure(code, message, Some(requested.clone()));
        let limit = || {
            at(
                EditFailureCode::LimitExceeded,
                format!("a step makes at most {MAX_MERGE_WRITES} merge writes"),
            )
        };
        let unmerge = EditOperation::UnmergeCells {
            target: requested.clone(),
        };
        let sheet = target.sheet;
        let mut ops = layout_ops(
            &unmerge,
            target,
            &self.model.sheets[sheet.0 as usize],
            MAX_MERGE_WRITES + 1,
            self.is_collaborative(),
        )
        .map_err(|error| at(EditFailureCode::InvalidStep, error.to_string()))?;
        if ops.len() > MAX_MERGE_WRITES {
            return Err(limit());
        }
        let mut incoming = BTreeSet::new();
        for merge in &self.model.sheets[source.sheet.0 as usize].merges {
            if !source.range.contains(merge.start) || !source.range.contains(merge.end) {
                continue;
            }
            for row in (target.range.start.row..=target.range.end.row).step_by(source.rows()) {
                for col in (target.range.start.col..=target.range.end.col).step_by(source.cols()) {
                    let shift = |cell: CellRef| {
                        (
                            row + (cell.row - source.range.start.row),
                            col + (cell.col - source.range.start.col),
                        )
                    };
                    incoming.insert((shift(merge.start), shift(merge.end)));
                    if incoming.len() > MAX_MERGE_WRITES {
                        return Err(limit());
                    }
                }
            }
        }
        ops.retain(|op| match op {
            Op::UnmergeCells { range, .. } => !incoming.remove(&(
                (range.start.row, range.start.col),
                (range.end.row, range.end.col),
            )),
            _ => unreachable!(),
        });
        let writes = ops.len() + incoming.len();
        if writes > MAX_MERGE_WRITES {
            return Err(limit());
        }
        if writes > 0 && self.is_collaborative() {
            let authority = self
                .authority()
                .map_err(|error| at(EditFailureCode::InvalidStep, error.to_string()))?;
            let steps = planned.iter().filter(|step| step.resolved.sheet == sheet);
            let held = authority.merge_edits(&keys[sheet.0 as usize])
                + steps.map(Planned::merge_writes).sum::<usize>();
            if writes > MAX_SHARED_COPY_MERGES || held + writes > MAX_SHARED_SHEET_MERGES {
                return Err(at(
                    EditFailureCode::LimitExceeded,
                    format!(
                        "a copy in a shared workbook makes at most {MAX_SHARED_COPY_MERGES} merge writes, on a sheet with at most {MAX_SHARED_SHEET_MERGES}"
                    ),
                ));
            }
        }
        ops.reverse();
        ops.extend(incoming.into_iter().map(|(start, end)| Op::MergeCells {
            sheet,
            range: CellRange::new(CellRef::new(start.0, start.1), CellRef::new(end.0, end.1)),
        }));
        if !ops.is_empty()
            && let Some((code, message)) =
                self.step_write_refusal(&unmerge, target, allow_protected, None)
        {
            return Err(at(code, message));
        }
        Ok(ops)
    }

    /// Resolves one step against the current state; `planned` are the steps before it.
    fn plan_step(
        &self,
        index: u32,
        step: &EditStep,
        keys: &[String],
        planned: &[Planned],
        budget: &mut EditBudget,
        policy: (Option<f64>, bool),
    ) -> std::result::Result<Planned, EditFailure> {
        if step.operation.is_defined_name() {
            return self.plan_defined_name(index, step, keys);
        }
        let EditBudget {
            visits,
            format_sources,
            units,
            single_copy,
        } = budget;
        let (now_serial, allow_protected) = policy;
        let requested = step.operation.target();
        let at = |code, message: String| failure(code, message, Some(requested.clone()));
        let resolved = self.resolve_target(keys, requested)?;
        let target = resolved.target(keys);
        let defined = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
        let names = defined.visible_from(Some(resolved.sheet));
        let replaces = matches!(step.operation, EditOperation::ReplaceText { .. });
        let mut claims = Claims::of(&step.operation);
        if step.guards_source() && !matches!(step.operation, EditOperation::CopyRange { .. }) {
            return Err(at(
                EditFailureCode::InvalidStep,
                SOURCE_GUARD_MISPLACED.to_owned(),
            ));
        }
        if let EditOperation::FillRange { source, .. } = &step.operation {
            let source = self.resolve_target(keys, source)?;
            if source.sheet != resolved.sheet {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "fill source and target must be on the same sheet".to_owned(),
                ));
            }
            validate_fill_geometry(source.range, resolved.range).map_err(|error| {
                at(EditFailureCode::InvalidStep, Error::from(error).to_string())
            })?;
            claims.fill_source = Some(source.range);
        }
        let layout = claims.layout.is_some();
        if (replaces || layout) && step.expect.is_some() {
            return Err(at(
                EditFailureCode::InvalidStep,
                if layout {
                    "layout steps take no expect guards"
                } else {
                    "replaceText takes no expect guards"
                }
                .to_owned(),
            ));
        }
        // A replace scans stored cells only; charging its rectangle would refuse a
        // large target that holds a handful of cells.
        if !replaces && !layout {
            let mut addressed = resolved.cells();
            if step.expect.as_ref().is_some_and(StepGuard::guards_target) {
                addressed *= 2;
            }
            *visits = visits.saturating_add(addressed);
            if *visits > MAX_CELL_VISITS {
                return Err(at(
                    EditFailureCode::LimitExceeded,
                    format!("a batch addresses at most {MAX_CELL_VISITS} target and guard cells"),
                ));
            }
        }
        if let Some((code, message)) = self.step_write_refusal(
            &step.operation,
            resolved,
            allow_protected,
            claims.fill_source,
        ) {
            return Err(at(code, message));
        }
        let sheet = &self.model.sheets[resolved.sheet.0 as usize];
        let mut text = guard_text_units(step);
        match &step.operation {
            EditOperation::SetCellInputs { inputs: matrix, .. }
            | EditOperation::SetCopiedCellInputs { inputs: matrix, .. }
            | EditOperation::SetFormulas {
                formulas: matrix, ..
            }
            | EditOperation::SetCopiedFormulas {
                formulas: matrix, ..
            } => {
                if !matrix_fits(matrix, resolved) {
                    return Err(at(
                        EditFailureCode::InvalidStep,
                        format!(
                            "the values must be {} rows of {} cells, one per target cell",
                            resolved.rows(),
                            resolved.cols()
                        ),
                    ));
                }
                text += matrix
                    .iter()
                    .flatten()
                    .map(|value| utf16_units(value))
                    .sum::<u64>();
            }
            EditOperation::SetCellValues { values, .. } => {
                if !matrix_fits(values, resolved) {
                    return Err(at(
                        EditFailureCode::InvalidStep,
                        format!(
                            "the values must be {} rows of {} cells",
                            resolved.rows(),
                            resolved.cols()
                        ),
                    ));
                }
                text += values
                    .iter()
                    .flatten()
                    .map(|value| match value {
                        CellValue::Text { value } => utf16_units(value),
                        _ => 0,
                    })
                    .sum::<u64>();
            }
            EditOperation::ReplaceText {
                query, replacement, ..
            } => {
                if query.is_empty() {
                    return Err(at(
                        EditFailureCode::InvalidStep,
                        "a replaceText query cannot be empty".to_owned(),
                    ));
                }
                text += utf16_units(query) + utf16_units(replacement);
            }
            EditOperation::AddConditionalFormat {
                rule: (_, _, formulas, _),
                ..
            } => {
                text += formulas
                    .iter()
                    .map(|source| utf16_units(source))
                    .sum::<u64>();
            }
            EditOperation::AddDataValidation { rule, .. } => {
                text += rule
                    .formulas()
                    .chain(&rule.values)
                    .chain(&rule.error_title)
                    .chain(&rule.error)
                    .chain(&rule.prompt_title)
                    .chain(&rule.prompt)
                    .map(|source| utf16_units(source))
                    .sum::<u64>();
            }
            EditOperation::SetNumberFormat {
                format: NumberFormatMutation::Custom { pattern },
                ..
            } if pattern.is_empty() => {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "a custom number format needs a pattern".to_owned(),
                ));
            }
            _ => {}
        }
        if let Some(source) = claims.fill_source {
            text += fill_text_units(
                sheet,
                source,
                resolved.range,
                MAX_TEXT_UNITS.saturating_sub(units.saturating_add(text)),
            );
        }
        *units = units.saturating_add(text);
        if *units > MAX_TEXT_UNITS {
            return Err(at(
                EditFailureCode::LimitExceeded,
                format!("a batch carries at most {MAX_TEXT_UNITS} UTF-16 units of text"),
            ));
        }
        if let Some(guard) = &step.expect
            && guard.guards_target()
            && !matrix_fits(&guard.cells, resolved)
        {
            return Err(at(
                EditFailureCode::InvalidStep,
                format!(
                    "the guard must be {} rows of {} cells, one per target cell",
                    resolved.rows(),
                    resolved.cols()
                ),
            ));
        }
        if let EditOperation::SetFormulas { formulas, .. } = &step.operation {
            for (cell, source) in resolved.iter().zip(formulas.iter().flatten()) {
                validate_formula(source, &self.model, resolved.sheet).map_err(|problem| {
                    at(
                        EditFailureCode::InvalidStep,
                        format!("the formula for {} {problem}", cell.to_a1()),
                    )
                })?;
            }
        }
        if let Some(earlier) = planned.iter().find(|earlier| {
            earlier.resolved.sheet == resolved.sheet
                && earlier
                    .claims
                    .conflicts(&claims, earlier.resolved.range, resolved.range)
        }) {
            let overlap = if layout {
                "in the same layout"
            } else {
                "in the same cells"
            };
            let mut conflict = at(
                EditFailureCode::OverlappingSteps,
                format!(
                    "step {index} writes what step {} already writes {overlap}",
                    earlier.index
                ),
            );
            conflict.conflicting_step_index = Some(earlier.index);
            return Err(conflict);
        }
        if !replaces
            && !layout
            && claims.fill_source.is_none()
            && !matches!(
                step.operation,
                EditOperation::ApplyFormat { .. } | EditOperation::CopyRange { .. }
            )
            && let Some((cell, reason)) = write_lock(sheet, resolved.range)
        {
            return Err(at(
                EditFailureCode::LockedTarget,
                format!("{} {reason}", cell.to_a1()),
            ));
        }
        if let Some(guard) = &step.expect {
            let text = self.export_text();
            for (cell, guard) in resolved.iter().zip(guard.cells.iter().flatten()) {
                if let Some(field) = self.guard_mismatch(resolved.sheet, cell, guard, names, &text)
                {
                    return Err(at(
                        EditFailureCode::ContentMismatch,
                        format!("the {field} of {} does not match its guard", cell.to_a1()),
                    ));
                }
            }
        }
        let copy_origin = if let Some(source) = step.operation.copy_from() {
            if !keys
                .iter()
                .take(self.model.sheets.len())
                .any(|id| id == &source.sheet_id)
            {
                return Err(failure(
                    EditFailureCode::MissingTarget,
                    format!("no sheet has the id {:?}", source.sheet_id),
                    Some(RangeTarget {
                        sheet_id: source.sheet_id.clone(),
                        range: RangeAddress::A1 {
                            a1: source.a1.clone(),
                        },
                    }),
                ));
            }
            Some(
                source
                    .origin()
                    .map_err(|message| at(EditFailureCode::InvalidStep, message.to_owned()))?,
            )
        } else {
            None
        };
        let shift = |source: &str, origin: CellRef, destination: CellRef, cell: CellRef| {
            if cell.row - destination.row >= MAX_ROWS - origin.row
                || cell.col - destination.col >= MAX_COLS - origin.col
            {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "the copy source is outside the grid".to_owned(),
                ));
            }
            xlsx_parse::translate_formula(source, origin, destination).map_err(|_| {
                at(
                    EditFailureCode::InvalidStep,
                    format!(
                        "the formula for {} exceeds the formula length limit",
                        cell.to_a1()
                    ),
                )
            })
        };
        let mut format_source = |source: &RangeTarget| {
            let from = self.resolve_target(keys, source)?;
            if matches!(step.operation, EditOperation::CopyRange { .. })
                && (!resolved.rows().is_multiple_of(from.rows())
                    || !resolved.cols().is_multiple_of(from.cols()))
            {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "the target must hold the source a whole number of times".to_owned(),
                ));
            }
            let at_source = |code, message| failure(code, message, Some(source.clone()));
            *format_sources = format_sources.saturating_add(from.cells());
            if *format_sources > MAX_CELL_VISITS {
                return Err(at_source(
                    EditFailureCode::LimitExceeded,
                    format!("a batch captures at most {MAX_CELL_VISITS} source cells"),
                ));
            }
            if let Some((EditFailureCode::Unsupported, message)) =
                self.sheet_write_refusal(from.sheet)
            {
                return Err(at_source(EditFailureCode::Unsupported, message));
            }
            Ok(from)
        };
        let mut replace = None;
        let effect = match &step.operation {
            EditOperation::SetCellInputs { inputs, .. }
            | EditOperation::SetCopiedCellInputs { inputs, .. } => {
                let mut states = Vec::new();
                for (cell, input) in resolved.iter().zip(inputs.iter().flatten()) {
                    let header =
                        table_header_at(&self.model.tables, resolved.sheet, cell).is_some();
                    let translated = input
                        .strip_prefix('=')
                        .zip(copy_origin)
                        .map(|(formula, origin)| shift(formula, origin, resolved.range.start, cell))
                        .transpose()?
                        .map(|formula| format!("={formula}"));
                    let (mut state, format) = edit_cell_state(
                        &self.model,
                        &defined,
                        resolved.sheet,
                        cell,
                        translated.as_deref().unwrap_or(input),
                        now_serial,
                    );
                    let checked = (|| {
                        if translated.is_none() {
                            state.formula = entered_formula(
                                &self.model,
                                resolved.sheet,
                                cell,
                                state.formula.take(),
                            )?;
                        }
                        validate_cell_input_state(&state, header)
                    })();
                    checked.map_err(|error| {
                        let message = if matches!(
                            error,
                            Error::Operation(OpError::TableHeaderUnsupported(_))
                        ) {
                            error.to_string()
                        } else {
                            format!("the input for {}: {error}", cell.to_a1())
                        };
                        at(EditFailureCode::InvalidStep, message)
                    })?;
                    if format.is_some()
                        || header
                        || !cell_states_semantically_equal(
                            &current_cell_state(&self.model, resolved.sheet, cell),
                            &state,
                        )
                    {
                        states.push((cell, state, format));
                    }
                }
                Effect::Content(states)
            }
            EditOperation::SetCellValues { values, .. } => {
                let mut states = Vec::new();
                for (cell, value) in resolved.iter().zip(values.iter().flatten()) {
                    let current = current_cell_state(&self.model, resolved.sheet, cell);
                    let header =
                        table_header_at(&self.model.tables, resolved.sheet, cell).is_some();
                    let state = CellState {
                        value: match value {
                            CellValue::Empty if header => CellValue::Text {
                                value: String::new(),
                            },
                            value => value.clone(),
                        },
                        formula: None,
                        style: written_cell_style(
                            &self.model,
                            resolved.sheet,
                            cell,
                            !header && matches!(value, CellValue::Empty),
                        ),
                    };
                    validate_cell_input_state(&state, header).map_err(|error| {
                        at(
                            EditFailureCode::InvalidStep,
                            format!("the value for {}: {error}", cell.to_a1()),
                        )
                    })?;
                    if header || !cell_states_semantically_equal(&current, &state) {
                        states.push((cell, state, None));
                    }
                }
                Effect::Content(states)
            }
            EditOperation::SetFormulas { formulas, .. }
            | EditOperation::SetCopiedFormulas { formulas, .. } => {
                let mut states = Vec::new();
                for (cell, source) in resolved.iter().zip(formulas.iter().flatten()) {
                    let current = current_cell_state(&self.model, resolved.sheet, cell);
                    let source = if let Some(origin) = copy_origin {
                        let source = shift(source, origin, resolved.range.start, cell)?;
                        validate_formula(&source, &self.model, resolved.sheet).map_err(
                            |problem| {
                                at(
                                    EditFailureCode::InvalidStep,
                                    format!("the formula for {} {problem}", cell.to_a1()),
                                )
                            },
                        )?;
                        source
                    } else {
                        source.clone()
                    };
                    let formula =
                        Some(committed_formula(source, current.formula.as_deref(), names));
                    let formula = if copy_origin.is_some() {
                        formula
                    } else {
                        entered_formula(&self.model, resolved.sheet, cell, formula).map_err(
                            |error| {
                                let message = if matches!(
                                    error,
                                    Error::Operation(OpError::TableHeaderUnsupported(_))
                                ) {
                                    error.to_string()
                                } else {
                                    format!("the formula for {}: {error}", cell.to_a1())
                                };
                                at(EditFailureCode::InvalidStep, message)
                            },
                        )?
                    };
                    let state = CellState {
                        value: CellValue::Empty,
                        formula,
                        style: written_cell_style(&self.model, resolved.sheet, cell, false),
                    };
                    if (copy_origin.is_some()
                        && table_header_at(&self.model.tables, resolved.sheet, cell).is_some())
                        || !cell_states_semantically_equal(&current, &state)
                    {
                        states.push((cell, state, None));
                    }
                }
                Effect::Content(states)
            }
            EditOperation::SetNumberFormat { format, .. } => Effect::NumberFormat(format.clone()),
            EditOperation::PatchStyle { patch, .. } => {
                Effect::Style((!claims.style.is_empty()).then(|| patch.clone()))
            }
            EditOperation::ApplyFormat { source, .. } => {
                let resolved = format_source(source)?;
                let at_source = |code, message| failure(code, message, Some(source.clone()));
                let format = self
                    .capture_format(resolved.sheet, resolved.range)
                    .map_err(|error| at_source(EditFailureCode::InvalidStep, error.to_string()))?;
                Effect::ApplyFormat(Some(format))
            }
            EditOperation::CopyRange { source, .. } => {
                let from = format_source(source)?;
                let at_source = |code, message| failure(code, message, Some(source.clone()));
                if let Some(earlier) = planned.iter().find(|earlier| {
                    earlier.resolved.sheet == from.sheet
                        && earlier
                            .claims
                            .conflicts(&claims, earlier.resolved.range, from.range)
                }) {
                    let mut conflict = at_source(
                        EditFailureCode::OverlappingSteps,
                        format!(
                            "step {index} copies cells written by step {}",
                            earlier.index
                        ),
                    );
                    conflict.conflicting_step_index = Some(earlier.index);
                    return Err(conflict);
                }
                let source_sheet = &self.model.sheets[from.sheet.0 as usize];
                if *single_copy {
                    let tiles = resolved.cells() / from.cells();
                    let mut bytes = 0;
                    for cell in from.iter().filter_map(|at| source_sheet.cell(at)) {
                        let text = match (&cell.formula, &cell.value) {
                            (Some(formula), _) => formula.len(),
                            (None, CellValue::Text { value }) => value.len(),
                            _ => 0,
                        };
                        bytes += tiles * text as u64;
                        if bytes > MAX_REQUEST_BYTES as u64 {
                            return Err(at(
                                EditFailureCode::LimitExceeded,
                                format!("a request carries at most {MAX_REQUEST_BYTES} bytes"),
                            ));
                        }
                    }
                }
                let expected = step.expect.as_ref();
                if let Some(rows) = expected.and_then(|guard| guard.source_inputs.as_ref()) {
                    if !matrix_fits(rows, from) {
                        return Err(at_source(
                            EditFailureCode::InvalidStep,
                            "sourceInputs must have the shape of the source".to_owned(),
                        ));
                    }
                    let source_names = defined.visible_from(Some(from.sheet));
                    for (cell, input) in from.iter().zip(rows.iter().flatten()) {
                        let matches = match source_sheet.cell(cell) {
                            Some(xlsx_model::Cell {
                                formula: None,
                                value: CellValue::Number { value },
                                ..
                            }) => input
                                .parse::<f64>()
                                .is_ok_and(|number| number.to_bits() == value.to_bits()),
                            _ => {
                                let (shown, _) = super::shown_input_ref(
                                    &self.model,
                                    from.sheet,
                                    cell,
                                    source_names,
                                    None,
                                );
                                shown.as_ref() == input
                            }
                        };
                        if !matches {
                            return Err(at_source(
                                EditFailureCode::ContentMismatch,
                                format!("the input of {} has changed", cell.to_a1()),
                            ));
                        }
                    }
                }
                for (area, target) in [(from, source), (resolved, requested)] {
                    let at_area = |code, message| failure(code, message, Some(target.clone()));
                    if self
                        .model
                        .tables
                        .iter()
                        .any(|table| table.sheet == area.sheet && table.range.overlaps(&area.range))
                    {
                        return Err(at_area(
                            EditFailureCode::Unsupported,
                            "a copy cannot overlap an Excel table".to_owned(),
                        ));
                    }
                    if self.model.sheets[area.sheet.0 as usize]
                        .array_formulas()
                        .any(|(_, spill)| spill.overlaps(&area.range))
                    {
                        return Err(at_area(
                            EditFailureCode::LockedTarget,
                            "a copy cannot overlap an array formula".to_owned(),
                        ));
                    }
                }
                let sheets = (keys, planned);
                let merges =
                    self.copy_merges(from, resolved, requested, allow_protected, sheets)?;
                let mut styles = xlsx_model::workbook::ColumnDefaults::new(source_sheet);
                let mut destination = xlsx_model::workbook::ColumnDefaults::new(sheet);
                let check_styles =
                    self.model.styles.cell_xfs.len() > 1 || self.model.styles.xf_has_extra_xml(0);
                let mut formatted = false;
                // A picture in a cell is no part of its value: writing over one always counts.
                let pictures = self.known_pictures(resolved.sheet);
                let mut ops = Vec::new();
                for cell in resolved.iter() {
                    let origin = tiled_source(
                        from.range,
                        cell.row - resolved.range.start.row,
                        cell.col - resolved.range.start.col,
                    );
                    if check_styles && !formatted {
                        let src = styles.effective_style(origin).unwrap_or(0);
                        let dst = destination.effective_style(cell).unwrap_or(0);
                        if src != dst {
                            let a = self.model.styles.resolved_format(Some(src));
                            let b = self.model.styles.resolved_format(Some(dst));
                            formatted = a.font != b.font
                                || a.fill != b.fill
                                || a.border != b.border
                                || a.alignment != b.alignment
                                || a.number_format != b.number_format;
                        }
                    }
                    let current = current_cell_state(&self.model, resolved.sheet, cell);
                    let mut state = current_cell_state(&self.model, from.sheet, origin);
                    if let Some(formula) = state.formula.take() {
                        state.formula = Some(committed_formula(
                            shift(&formula, origin, cell, cell)?,
                            current.formula.as_deref(),
                            names,
                        ));
                        state.value = CellValue::Empty;
                    }
                    state.style = super::written_style(
                        sheet.cell(cell),
                        || destination.inherited_style(cell),
                        state.formula.is_none() && state.value == CellValue::Empty,
                    );
                    if !*single_copy {
                        if let Some(formula) = &state.formula {
                            *units += utf16_units(formula);
                        } else if let CellValue::Text { value } = &state.value {
                            *units += utf16_units(value);
                        }
                        if *units > MAX_TEXT_UNITS {
                            return Err(at(
                                EditFailureCode::LimitExceeded,
                                format!(
                                    "a batch carries at most {MAX_TEXT_UNITS} UTF-16 units of text"
                                ),
                            ));
                        }
                    }
                    validate_cell_input_state(&state, false)
                        .map_err(|error| at(EditFailureCode::InvalidStep, error.to_string()))?;
                    let unmoved = from.sheet == resolved.sheet && origin == cell;
                    if !cell_states_semantically_equal(&current, &state)
                        || !unmoved && pictures.contains(&cell)
                    {
                        ops.push(Op::SetCell {
                            sheet: resolved.sheet,
                            at: cell,
                            cell: state,
                        });
                    }
                }
                if formatted {
                    if !allow_protected {
                        self.ensure_cells_formattable(resolved.sheet, ProtectedSheets::Refuse)
                            .map_err(|error| {
                                at(EditFailureCode::LockedTarget, error.to_string())
                            })?;
                    }
                    let mut format =
                        self.capture_format(from.sheet, from.range)
                            .map_err(|error| {
                                at_source(EditFailureCode::InvalidStep, error.to_string())
                            })?;
                    format.kept.resize(
                        format.formats.len(),
                        xlsx_ops::KeptFacets {
                            protection: true,
                            xf_id: true,
                            quote_prefix: true,
                            pivot_button: true,
                            ..Default::default()
                        },
                    );
                    ops.push(Op::ApplyRangeFormat {
                        sheet: resolved.sheet,
                        range: resolved.range,
                        format,
                    });
                }
                ops.extend(merges);
                let same = |source: u32, target: u32, size| {
                    source
                        .checked_sub(target)
                        .is_some_and(|offset| (offset as usize).is_multiple_of(size))
                };
                let (source, target) = (from.range.start, resolved.range.start);
                let unmoved = (from.sheet == resolved.sheet
                    && same(source.row, target.row, from.rows())
                    && same(source.col, target.col, from.cols()))
                .then_some(from.range);
                Effect::CopyRange { ops, unmoved }
            }
            EditOperation::FillRange { .. } => Effect::FillRange(Vec::new()),
            EditOperation::MoveRange { .. } => {
                return Err(at(
                    EditFailureCode::InvalidStep,
                    "moveRange requires its own planner".to_owned(),
                ));
            }
            EditOperation::ReplaceText {
                query,
                replacement,
                entire_cell,
                look_in,
                match_case,
                within,
                ..
            } => {
                let sheet_ref = &self.model.sheets[resolved.sheet.0 as usize];
                let mut states = Vec::new();
                let mut stats = ReplaceStats::default();
                let rich_texts = std::cell::OnceCell::new();
                let searched = match within {
                    ReplaceWithin::Sheet => self.is_worksheet(resolved.sheet),
                    ReplaceWithin::Workbook => self.searched_by_default(resolved.sheet.0 as usize),
                };
                let cells = searched
                    .then(|| sheet_ref.cells_in_range(resolved.range))
                    .into_iter()
                    .flatten();
                for (cell, stored) in cells {
                    *visits = visits.saturating_add(1);
                    if *visits > MAX_CELL_VISITS {
                        return Err(at(
                            EditFailureCode::LimitExceeded,
                            format!("a replace scans at most {MAX_CELL_VISITS} stored cells"),
                        ));
                    }
                    if stored.formula.is_some() && *look_in == ReplaceLookIn::Values {
                        // Excel's value search still finds a formula's result; it is
                        // visible to the user but has no independent text to rewrite.
                        let display =
                            display_text(&self.model.styles, self.model.date_system, stored);
                        if text_matches(&display, query, *entire_cell, *match_case) {
                            stats.matched += 1;
                            stats.skipped_formulas += 1;
                        }
                        continue;
                    }
                    let (prefix, entered) =
                        entered_text(&self.model, resolved.sheet, cell, stored, names);
                    // Dates, booleans and errors have no locale-free entry, so they stay.
                    let locale_shaped = stored.formula.is_none()
                        && match &stored.value {
                            CellValue::Bool { .. } | CellValue::Error { .. } => true,
                            CellValue::Number { value } => format_renders_date(
                                &format_code_for_cell(&self.model.styles, stored),
                                *value,
                            ),
                            CellValue::Empty | CellValue::Text { .. } => false,
                        };
                    if locale_shaped {
                        let display =
                            display_text(&self.model.styles, self.model.date_system, stored);
                        if text_matches(&display, query, *entire_cell, *match_case)
                            || text_matches(&entered, query, *entire_cell, *match_case)
                        {
                            stats.matched += 1;
                            stats.skipped_values += 1;
                            if stats.skipped_cells.len() < MAX_DIAGNOSTIC_CELLS {
                                stats.skipped_cells.push(cell.to_a1());
                            }
                        }
                        continue;
                    }
                    let Some(next) =
                        replacement_match(&entered, query, replacement, *entire_cell, *match_case)
                    else {
                        continue;
                    };
                    stats.matched += 1;
                    if next == entered {
                        continue;
                    }
                    // A merged follower, an array-filled cell or a locked cell on a
                    // protected sheet has no independent text to rewrite; skip it
                    // instead of blocking the whole replace.
                    if !allow_protected && self.content_locked_cell(resolved.sheet, cell).is_some()
                    {
                        stats.skipped_locked += 1;
                        continue;
                    }
                    if write_lock(sheet_ref, CellRange::new(cell, cell)).is_some() {
                        stats.skipped_locked += 1;
                        continue;
                    }
                    let place = format!("{}!{}", sheet_ref.name, cell.to_a1());
                    if self.cell_text_may_be_rich(resolved.sheet, cell, stored, &rich_texts) {
                        let reason = if self
                            .cell_text_runs(resolved.sheet, cell)
                            .is_some_and(|runs| !runs.is_empty())
                        {
                            format!("{place} holds rich text that a replace would flatten")
                        } else {
                            format!("{place} may hold rich text that a replace would flatten")
                        };
                        refuse_cell(&mut stats, cell, reason);
                        continue;
                    }
                    // a text `#N/A` keeps only another such word a text
                    let freed = typed_error(&entered).is_some() && typed_error(&next).is_none();
                    let prefix = if freed { "" } else { prefix };
                    let input = format!("{prefix}{next}");
                    let header =
                        table_header_at(&self.model.tables, resolved.sheet, cell).is_some();
                    *units = units.saturating_add(utf16_units(&input));
                    if *units > MAX_TEXT_UNITS {
                        return Err(at(
                            EditFailureCode::LimitExceeded,
                            format!(
                                "a batch carries at most {MAX_TEXT_UNITS} UTF-16 units of text"
                            ),
                        ));
                    }
                    if !header && typed_formula_fails(&self.model, resolved.sheet, cell, &input) {
                        let reason = format!("{place}: the new formula {input} does not parse");
                        refuse_cell(&mut stats, cell, reason);
                        continue;
                    }
                    let (mut state, format) = edit_cell_state(
                        &self.model,
                        &defined,
                        resolved.sheet,
                        cell,
                        &input,
                        now_serial,
                    );
                    let typed = state.formula.take();
                    let stored_as = entered_formula(&self.model, resolved.sheet, cell, typed)
                        .and_then(|formula| {
                            state.formula = formula;
                            validate_cell_input_state(&state, header)
                        });
                    if let Err(error) = stored_as {
                        if matches!(error, Error::Operation(OpError::TableHeaderUnsupported(_))) {
                            return Err(at(EditFailureCode::InvalidStep, error.to_string()));
                        }
                        refuse_cell(&mut stats, cell, format!("{place}: {error}"));
                        continue;
                    }
                    if format.is_some()
                        || header
                        || !cell_states_semantically_equal(
                            &current_cell_state(&self.model, resolved.sheet, cell),
                            &state,
                        )
                    {
                        states.push((cell, state, format));
                    }
                }
                stats.replaced = states.len() as u32;
                replace = Some(stats);
                Effect::Content(states)
            }
            operation => {
                let remaining = (MAX_CELL_VISITS - *visits) as usize;
                let limit = if claims.layout == Some(LayoutClaim::Merge) {
                    remaining.min(MAX_MERGE_WRITES)
                } else {
                    remaining
                };
                let ops = layout_ops(
                    operation,
                    resolved,
                    sheet,
                    limit + 1,
                    self.is_collaborative(),
                )
                .map_err(|error| at(EditFailureCode::InvalidStep, error.to_string()))?;
                if claims.layout == Some(LayoutClaim::Merge) && ops.len() > MAX_MERGE_WRITES {
                    return Err(at(
                        EditFailureCode::LimitExceeded,
                        format!("a step makes at most {MAX_MERGE_WRITES} merge writes"),
                    ));
                }
                *visits += ops.len() as u64;
                if *visits > MAX_CELL_VISITS {
                    return Err(at(
                        EditFailureCode::LimitExceeded,
                        format!(
                            "a batch addresses at most {MAX_CELL_VISITS} cells and layout writes"
                        ),
                    ));
                }
                for op in &ops {
                    validate_op(&self.model, op).map_err(|error| {
                        at(
                            layout_failure(&error).unwrap_or(EditFailureCode::InvalidStep),
                            error.to_string(),
                        )
                    })?;
                    if let Op::MergeCells { range, .. } = op {
                        if let Some(merged) = sheet.merges.iter().find(|merged| {
                            merged.overlaps(range)
                                && !(range.contains(merged.start) && range.contains(merged.end))
                        }) {
                            return Err(at(
                                EditFailureCode::InvalidStep,
                                format!("the target partly overlaps merge {}", merged.to_a1()),
                            ));
                        }
                        if self.model.tables.iter().any(|table| {
                            table.sheet == resolved.sheet && range.overlaps(&table.range)
                        }) {
                            return Err(at(
                                EditFailureCode::InvalidStep,
                                "the merge range overlaps a table".to_owned(),
                            ));
                        }
                    }
                    if let Op::RemoveConditionalFormat { id, .. } = op {
                        let rule = sheet
                            .conditional_formats
                            .iter()
                            .flat_map(|group| &group.rules)
                            .find(|rule| rule.id == *id)
                            .ok_or_else(|| {
                                at(
                                    EditFailureCode::MissingTarget,
                                    OpError::ConditionalFormatNotFound(id.clone()).to_string(),
                                )
                            })?;
                        if !rule.editable() {
                            return Err(at(
                                EditFailureCode::Unsupported,
                                format!(
                                    "conditional format {id} of type {} is not editable",
                                    rule.rule_type
                                ),
                            ));
                        }
                    }
                }
                let nothing = operation_clears_nothing(self, &ops)
                    .map_err(|error| at(EditFailureCode::Unsupported, error.to_string()))?;
                if nothing {
                    Effect::Layout(Vec::new())
                } else {
                    Effect::Layout(ops)
                }
            }
        };
        Ok(Planned {
            index,
            resolved,
            target,
            claims,
            effect,
            replace,
        })
    }

    fn structure_op(
        &self,
        operation: &EditOperation,
        allow_protected: bool,
    ) -> std::result::Result<(RangeTarget, Op), EditFailure> {
        use EditOperation::{
            AddSheet, DeleteColumns, DeleteRows, InsertColumns, InsertRows, MoveSheet, RemoveSheet,
            RenameSheet,
        };

        let keys = self.sheet_keys();
        let count = keys.len();
        let invalid = |message: String, target: &RangeTarget| {
            failure(EditFailureCode::InvalidStep, message, Some(target.clone()))
        };
        let target = operation.target();
        if let AddSheet { name, index, .. } = operation {
            let index = index.unwrap_or(count as u64);
            if index > count as u64 {
                return Err(invalid(format!("sheet index {index} out of range"), target));
            }
            let name = name.clone().unwrap_or_else(|| {
                (count + 1..)
                    .map(|number| format!("Sheet{number}"))
                    .find(|name| {
                        !self
                            .model
                            .sheets
                            .iter()
                            .any(|sheet| sheet.name.eq_ignore_ascii_case(name))
                    })
                    .expect("there is an unused default sheet name")
            });
            validate_structure_sheet_name(&name)
                .map_err(|error| invalid(error.to_string(), target))?;
            return Ok((
                target.clone(),
                Op::AddSheet {
                    index: index as usize,
                    name,
                },
            ));
        }
        let resolved = self.resolve_target(&keys, target)?;
        let Resolved { sheet, range } = resolved;
        let sheet_step = matches!(
            operation,
            RemoveSheet { .. } | MoveSheet { .. } | RenameSheet { .. }
        );
        if let Some((code, message)) = self.sheet_write_refusal(sheet)
            && (code == EditFailureCode::Unsupported || sheet_step && !allow_protected)
        {
            return Err(failure(code, message, Some(target.clone())));
        }
        let op = match operation {
            InsertRows { position, .. } => Op::InsertRows {
                sheet,
                at: match position.as_str() {
                    "above" => range.start.row,
                    "below" => range.end.row + 1,
                    _ => {
                        return Err(invalid(
                            "row insertion position must be above or below".to_owned(),
                            target,
                        ));
                    }
                },
                count: resolved.rows() as u32,
            },
            InsertColumns { position, .. } => Op::InsertCols {
                sheet,
                at: match position.as_str() {
                    "left" => range.start.col,
                    "right" => range.end.col + 1,
                    _ => {
                        return Err(invalid(
                            "column insertion position must be left or right".to_owned(),
                            target,
                        ));
                    }
                },
                count: resolved.cols() as u32,
            },
            DeleteRows { .. } => Op::DeleteRows {
                sheet,
                at: range.start.row,
                count: resolved.rows() as u32,
            },
            DeleteColumns { .. } => Op::DeleteCols {
                sheet,
                at: range.start.col,
                count: resolved.cols() as u32,
            },
            RemoveSheet { .. } => {
                let index = sheet.0 as usize;
                if self.visible_sheet_neighbor(index).is_none() {
                    return Err(invalid(
                        "A workbook needs at least one sheet.".to_owned(),
                        target,
                    ));
                }
                Op::RemoveSheet { index }
            }
            MoveSheet { index, .. } => {
                if *index >= count as u64 {
                    return Err(invalid(format!("sheet index {index} out of range"), target));
                }
                Op::MoveSheet {
                    from: sheet.0 as usize,
                    to: *index as usize,
                }
            }
            RenameSheet { name, .. } => {
                validate_structure_sheet_name(name)
                    .map_err(|error| invalid(error.to_string(), target))?;
                Op::RenameSheet {
                    sheet,
                    name: name.clone(),
                }
            }
            _ => unreachable!("only targeted structure steps reach this planner"),
        };
        Ok((resolved.target(&keys), op))
    }

    fn prepare_structure(
        &self,
        op: Op,
        options: CalculationOptions,
        allow_protected: bool,
    ) -> Result<Option<PreparedOps>> {
        let mut ops = vec![op];
        self.check_ops_available(&ops)?;
        let mut preview = self.model.clone();
        if self.is_collaborative() {
            for sheet in &mut preview.sheets {
                HiddenSizes::take(sheet);
            }
        }
        let staged =
            self.stage_ops(&mut ops, FormulaEntry::Introduced, preview, allow_protected)?;
        if !staged.auxiliary_changed && self.model == staged.apply.model {
            if staged.axes != self.preserved.axes || staged.origins != self.preserved.origins {
                self.validate_alternate_projection(&self.model, &staged.origins, &staged.axes)?;
            }
            return Ok(None);
        }
        let prepared = self.prepare_ops(ops, staged.apply, options, &[])?;
        self.validate_prepared_alternate_preview(&prepared.commit.model, &prepared.commit.ops)?;
        if let Some(update) = prepared.commit.update() {
            let authority = self.authority()?;
            let baseline = authority.encode_state_as_update_v1();
            if !authority
                .rehearse_local_update(&baseline, update)
                .map_err(authority_error)?
            {
                return Err(Error::CollaborativeState(
                    "a staged structure edit does not integrate into this replica".to_owned(),
                ));
            }
        }
        Ok(Some(prepared))
    }

    fn plan_structure(
        &self,
        request: &EditRequest,
        step: &EditStep,
        allow_protected: bool,
    ) -> Result<std::result::Result<StructurePlan, EditRefusal>> {
        let version = self.version();
        let refuse = |problem| Ok(Err(refusal(version.clone(), problem)));
        if step.expect.is_some() {
            return refuse(
                failure(
                    EditFailureCode::InvalidStep,
                    "structure edits take no expect guards".to_owned(),
                    None,
                )
                .at(0),
            );
        }
        let (target, op) = match self.structure_op(&step.operation, allow_protected) {
            Ok(resolved) => resolved,
            Err(problem) => return refuse(problem.at(0)),
        };
        let options = CalculationOptions {
            now_serial: request.calculation.now_serial,
        };
        match self.prepare_structure(op, options, allow_protected) {
            Ok(prepared) => Ok(Ok(StructurePlan { target, prepared })),
            Err(error) => match structure_failure(&error) {
                Some(code) => refuse(failure(code, error.to_string(), Some(target)).at(0)),
                None => Err(error),
            },
        }
    }

    fn apply_structure(
        &mut self,
        request: &EditRequest,
        step: &EditStep,
        allow_protected: bool,
    ) -> Result<EditOutcome> {
        let StructurePlan { target, prepared } =
            match self.plan_structure(request, step, allow_protected)? {
                Ok(plan) => plan,
                Err(refusal) => return Ok(Err(refusal)),
            };
        let base_version = self.version();
        let receipt = EditReceipt {
            step_index: 0,
            changed: prepared.is_some(),
            target,
            changed_cells: Vec::new(),
            replace: None,
        };
        let mut changed_sheets = Vec::new();
        let mut calculation = EditCalculation::default();
        if let Some(prepared) = prepared {
            let op = prepared.commit.ops[0].clone();
            let mut affected: BTreeSet<_> = if matches!(op, Op::RenameSheet { .. }) {
                prepared.commit.sheets_changed_by_rename()
            } else {
                BTreeSet::new()
            };
            let options = CalculationOptions {
                now_serial: request.calculation.now_serial,
            };
            let result = self.commit_ops(prepared, options, &[], true, &mut |_| {})?;
            let keys = self.sheet_keys();
            let edited = match op {
                Op::AddSheet { index, .. } => Some(SheetId(index as u32)),
                Op::MoveSheet { to, .. } => Some(SheetId(to as u32)),
                Op::InsertRows { sheet, .. }
                | Op::InsertCols { sheet, .. }
                | Op::DeleteRows { sheet, .. }
                | Op::DeleteCols { sheet, .. }
                | Op::RenameSheet { sheet, .. } => Some(sheet),
                _ => None,
            };
            affected.extend(edited);
            affected.extend(result.changed.iter().map(|address| address.sheet));
            changed_sheets = affected
                .into_iter()
                .filter_map(|sheet| keys.get(sheet.0 as usize).cloned())
                .collect();
            calculation = structure_calculation(&keys, result);
        }
        Ok(Ok(EditApplication {
            base_version,
            version: self.version(),
            applied: receipt.changed,
            source: request.source,
            receipts: vec![receipt],
            changed_sheets,
            calculation,
        }))
    }

    fn check_edit_request(&self, request: &EditRequest) -> std::result::Result<(), EditRefusal> {
        let version = self.version();
        let refuse = |failure| Err(refusal(version.clone(), failure));
        if let Some(index) = request
            .steps
            .iter()
            .position(|step| matches!(step.operation, EditOperation::MoveRange { .. }))
        {
            let message = if request.steps.len() != 1 {
                Some("moveRange must be the only step in its request")
            } else if request.history == EditHistory::None {
                Some("moveRange edits must be recorded in history")
            } else {
                None
            };
            if let Some(message) = message {
                return refuse(
                    failure(EditFailureCode::InvalidStep, message.into(), None).at(index as u32),
                );
            }
        }
        if request.steps.len() != 1
            && let Some(index) = request
                .steps
                .iter()
                .position(|step| step.operation.is_structure() || step.operation.is_defined_name())
        {
            let message = if request.steps[index].operation.is_structure() {
                "a structure edit must be the only step in its request"
            } else {
                "a defined-name edit must be the only step in its request"
            };
            return refuse(
                failure(EditFailureCode::InvalidStep, message.into(), None).at(index as u32),
            );
        }
        let history_step = request.steps.iter().position(|step| {
            step.operation.is_structure()
                || matches!(step.operation, EditOperation::CopyRange { .. })
                || step.operation.is_defined_name()
                || step.operation.is_conditional_format()
                || step.operation.is_data_validation()
                || matches!(step.operation, EditOperation::AddTable { .. })
        });
        if request.steps.len() > MAX_STEPS
            && (history_step.is_some() || request.expect_version == version)
        {
            return refuse(failure(
                EditFailureCode::LimitExceeded,
                format!("a batch has at most {MAX_STEPS} steps"),
                None,
            ));
        }
        if request.history == EditHistory::None
            && let Some(index) = history_step
        {
            let message = if request.steps[index].operation.is_structure() {
                "structure edits must be recorded in history"
            } else if matches!(
                request.steps[index].operation,
                EditOperation::AddTable { .. }
            ) {
                "addTable edits must be recorded in history"
            } else if request.steps[index].operation.is_data_validation() {
                "data-validation edits must be recorded in history"
            } else if matches!(
                request.steps[index].operation,
                EditOperation::CopyRange { .. }
            ) {
                "copyRange edits must be recorded in history"
            } else {
                "conditional-format and defined-name edits must be recorded in history"
            };
            return refuse(
                failure(EditFailureCode::InvalidStep, message.into(), None).at(index as u32),
            );
        }
        if request.expect_version != version {
            return refuse(failure(
                EditFailureCode::StaleVersion,
                "the workbook changed since the expected version".to_owned(),
                None,
            ));
        }
        if self.authority.has_pending_updates() {
            return refuse(failure(
                EditFailureCode::Unsupported,
                "the workbook holds updates that are not integrated yet".to_owned(),
                None,
            ));
        }
        Ok(())
    }

    /// Resolves, stages and rehearses a batch without adopting it. `Err` is an internal failure.
    fn plan(
        &self,
        request: &EditRequest,
        allow_protected: bool,
    ) -> Result<std::result::Result<Plan, EditRefusal>> {
        let version = self.version();
        let refuse = |failure: EditFailure| Ok(Err(refusal(version.clone(), failure)));
        let keys = self.sheet_keys();
        let single_copy = request.steps.len() == 1
            && matches!(request.steps[0].operation, EditOperation::CopyRange { .. });
        let mut budget = EditBudget {
            single_copy,
            ..Default::default()
        };
        let mut steps: Vec<Planned> = Vec::with_capacity(request.steps.len());
        let protection = if allow_protected {
            ProtectedSheets::Allow
        } else {
            ProtectedSheets::Refuse
        };
        for (index, step) in request.steps.iter().enumerate() {
            let index = index as u32;
            if let EditOperation::MoveRange { source, .. } = &step.operation {
                match self.plan_move_step(index, step, source, &keys, protection)? {
                    Ok(planned) => steps.push(planned),
                    Err(failure) => return refuse(failure.at(index)),
                }
                continue;
            }
            let mut planned = match self.plan_step(
                index,
                step,
                &keys,
                &steps,
                &mut budget,
                (request.calculation.now_serial, allow_protected),
            ) {
                Ok(planned) => planned,
                Err(failure) => return refuse(failure.at(index)),
            };
            if let Some(source) = planned.claims.fill_source {
                let Resolved { sheet, range } = planned.resolved;
                let mut ops = match self.plan_fill_range(sheet, source, range, protection) {
                    Ok(ops) => ops,
                    Err(FillError::Workbook(error)) => return Err(error),
                    Err(error) => {
                        let code = match error {
                            FillError::Geometry | FillError::FormulaLimit => {
                                EditFailureCode::InvalidStep
                            }
                            FillError::LockedTarget(_) => EditFailureCode::LockedTarget,
                            _ => EditFailureCode::Unsupported,
                        };
                        return refuse(
                            failure(
                                code,
                                Error::from(error).to_string(),
                                Some(step.operation.target().clone()),
                            )
                            .at(index),
                        );
                    }
                };
                let defined = DefinedFunctionNames::for_locale(&self.model.defined_names, None);
                let names = defined.visible_from(Some(sheet));
                let pictures = self.known_pictures(sheet);
                ops.retain_mut(|op| {
                    let Op::SetCell { sheet, at, cell } = op else {
                        return true;
                    };
                    let current = current_cell_state(&self.model, *sheet, *at);
                    cell.formula = cell.formula.take().map(|formula| {
                        committed_formula(formula, current.formula.as_deref(), names)
                    });
                    *cell != current || pictures.contains(at)
                });
                planned.effect = Effect::FillRange(ops);
            }
            steps.push(planned);
        }
        let mut ops = Vec::new();
        for planned in &mut steps {
            if let Effect::Content(states) = &planned.effect {
                for (at, state, format) in states {
                    ops.push((
                        planned.index,
                        Op::SetCell {
                            sheet: planned.resolved.sheet,
                            at: *at,
                            cell: state.clone(),
                        },
                    ));
                    if let Some(format) = format {
                        ops.push((planned.index, format.clone()));
                    }
                }
            }
            if let Effect::FillRange(moved)
            | Effect::CopyRange { ops: moved, .. }
            | Effect::MoveRange { ops: moved, .. } = &mut planned.effect
            {
                ops.extend(
                    std::mem::take(moved)
                        .into_iter()
                        .map(|op| (planned.index, op)),
                );
            }
        }
        for planned in &steps {
            if let Effect::NumberFormat(format) = &planned.effect {
                ops.push((
                    planned.index,
                    Op::SetRangeNumberFormat {
                        sheet: planned.resolved.sheet,
                        range: planned.resolved.range,
                        format: format.clone(),
                    },
                ));
            }
        }
        for planned in &steps {
            if let Effect::Style(Some(patch)) = &planned.effect {
                ops.push((
                    planned.index,
                    Op::PatchRangeStyle {
                        sheet: planned.resolved.sheet,
                        range: planned.resolved.range,
                        patch: patch.clone(),
                    },
                ));
            }
        }
        for planned in &mut steps {
            if let Effect::ApplyFormat(format) = &mut planned.effect
                && let Some(format) = format.take()
            {
                ops.push((
                    planned.index,
                    Op::ApplyRangeFormat {
                        sheet: planned.resolved.sheet,
                        range: planned.resolved.range,
                        format,
                    },
                ));
            }
        }
        for planned in &mut steps {
            if let Effect::Layout(layout) = &mut planned.effect {
                ops.extend(
                    std::mem::take(layout)
                        .into_iter()
                        .map(|op| (planned.index, op)),
                );
            }
        }
        let unchanged = |steps: Vec<Planned>| {
            Ok(Ok(Plan {
                base_version: version.clone(),
                source: request.source,
                history: request.history,
                changed: vec![StepChanges::default(); steps.len()],
                keys: keys.clone(),
                steps,
                staged: None,
            }))
        };
        if ops.is_empty() {
            return unchanged(steps);
        }
        let baseline = if single_copy {
            None
        } else {
            let baseline = self.authority()?.encode_state_as_update_v1();
            if baseline.len() > MAX_STAGING_BYTES {
                return refuse(failure(
                    EditFailureCode::LimitExceeded,
                    format!(
                        "the workbook is too large to stage a batch: {} bytes",
                        baseline.len()
                    ),
                    None,
                ));
            }
            Some(baseline)
        };
        let mut preview = self.model.clone();
        let mut changed = vec![StepChanges::default(); steps.len()];
        let mut pending = Vec::with_capacity(ops.len());
        let mut file_rules = FileRules::default();
        for (step, mut op) in ops {
            let planned = &steps[step as usize];
            let change = &mut changed[step as usize];
            let layout = planned.claims.layout.is_some()
                || name_table_operation(&op)
                || matches!(op, Op::MergeCells { .. } | Op::UnmergeCells { .. });
            let moving = matches!(planned.effect, Effect::MoveRange { .. });
            let formats = preview.styles.cell_xfs.len();
            let staged = (|| -> Result<_> {
                if layout && self.is_collaborative() {
                    refuse_collaborative_structure(
                        std::slice::from_ref(&op),
                        preview.sheets.len(),
                    )?;
                }
                if !layout || matches!(planned.effect, Effect::CopyRange { .. }) {
                    validate_op(&preview, &op)?;
                }
                let (origins, axes) = (&self.preserved.origins, &self.preserved.axes);
                let read = |sheet| self.file_data_validations(&preview, sheet, origins, axes);
                if let Some(taken) = file_rules.taken_over(&preview, &op, read)? {
                    op = taken;
                }
                if let Op::SetCell { sheet, at, cell } = &op
                    && table_header_at(&preview.tables, *sheet, *at).is_some()
                {
                    self.ensure_table_header_write(&preview, &self.preserved.origins, &op)?;
                    if cell_write_is_unchanged(&preview, *sheet, *at, cell)? {
                        return Ok(None);
                    }
                }
                Ok(Some(xlsx_ops::apply_in_place(&mut preview, &op)?.0))
            })();
            let inverse = match staged {
                Ok(Some(inverse)) => inverse,
                Ok(None) => continue,
                Err(Error::Operation(
                    error @ (OpError::InvalidStyle(_)
                    | OpError::NumFmtTableFull
                    | OpError::TableHeaderUnsupported(_)),
                )) => {
                    let code = match error {
                        OpError::TableHeaderUnsupported(_) if moving => {
                            EditFailureCode::Unsupported
                        }
                        OpError::InvalidStyle(_) if moving => return Err(error.into()),
                        OpError::NumFmtTableFull => EditFailureCode::LimitExceeded,
                        _ => EditFailureCode::InvalidStep,
                    };
                    return refuse(
                        failure(code, error.to_string(), Some(planned.target.clone())).at(step),
                    );
                }
                Err(error) => {
                    if layout && let Some(code) = layout_failure(&error) {
                        return refuse(
                            failure(code, error.to_string(), Some(planned.target.clone())).at(step),
                        );
                    }
                    return Err(error);
                }
            };
            if (formats..preview.styles.cell_xfs.len())
                .any(|index| !cell_format_fits(&preview.styles.cell_format(Some(index as u32))))
            {
                return refuse(
                    failure(
                        EditFailureCode::LimitExceeded,
                        "a resulting cell format exceeds the size a workbook can share".to_owned(),
                        Some(planned.target.clone()),
                    )
                    .at(step),
                );
            }
            if matches!(op, Op::AddConditionalFormat { .. })
                && let Err(error) = refuse_rule_growth(&self.model, &preview)
            {
                return refuse(
                    failure(
                        EditFailureCode::LimitExceeded,
                        error.to_string(),
                        Some(planned.target.clone()),
                    )
                    .at(step),
                );
            }
            if inverse.is_empty()
                && matches!(
                    planned.effect,
                    Effect::ApplyFormat(_)
                        | Effect::FillRange(_)
                        | Effect::CopyRange { .. }
                        | Effect::MoveRange { .. }
                )
            {
                continue;
            }
            if layout {
                if !layout_changed(&preview, planned.resolved.sheet, &inverse) {
                    continue;
                }
                change.layout = true;
                if matches!(op, Op::AddTable { .. }) {
                    change
                        .cells
                        .extend(inverse.iter().filter_map(|undone| match undone {
                            Op::SetCell { sheet, at, .. } => Some((*sheet, at.row, at.col)),
                            _ => None,
                        }));
                }
            } else if let Op::SetCell { sheet, at, .. } = &op {
                if moving
                    && current_cell_state(&self.model, *sheet, *at)
                        == current_cell_state(&preview, *sheet, *at)
                {
                    continue;
                }
                change.cells.insert((*sheet, at.row, at.col));
            } else {
                for undone in &inverse {
                    if let Op::SetCell { at, .. } = undone {
                        change
                            .cells
                            .insert((planned.resolved.sheet, at.row, at.col));
                    }
                }
            }
            pending.push((step, op, inverse));
        }
        for (planned, change) in steps.iter().zip(&mut changed) {
            if matches!(planned.effect, Effect::FillRange(_)) && change.any() {
                let sheet = planned.resolved.sheet.0 as usize;
                let before = &self.model.sheets[sheet];
                let after = &preview.sheets[sheet];
                let pictures = self.known_pictures(planned.resolved.sheet);
                change.cells.retain(|&(_, row, col)| {
                    let at = CellRef::new(row, col);
                    before.cell(at) != after.cell(at) || pictures.contains(&at)
                });
            }
        }
        if !changed.iter().any(StepChanges::any) {
            return unchanged(steps);
        }
        let mut per_op = Vec::with_capacity(pending.len());
        let mut staged_ops = Vec::with_capacity(pending.len());
        for (step, op, inverse) in pending {
            let planned = &steps[step as usize];
            if matches!(planned.effect, Effect::FillRange(_)) && !changed[step as usize].any() {
                continue;
            }
            per_op.push(inverse);
            staged_ops.push(op);
        }
        let has_layout = changed.iter().any(|change| change.layout);
        if let Err(error) = validate_model_sheets(&preview) {
            if has_layout && let Some(code) = layout_failure(&error) {
                return refuse(failure(code, error.to_string(), None));
            }
            return Err(error);
        }
        if self.model.defined_names != preview.defined_names
            && staged_ops.iter().any(writes_filter_or_name)
            && let Some(package) = &self.source_package
            && let Err(error) =
                package.validate_defined_name_edits(&preview, &self.preserved.origins)
        {
            if matches!(
                error,
                Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(_))
            ) {
                return refuse(failure(
                    EditFailureCode::Unsupported,
                    error.to_string(),
                    None,
                ));
            }
            return Err(error);
        }
        let mut inverse = Vec::new();
        for chunk in per_op.into_iter().rev() {
            inverse.extend(chunk);
        }
        let history = match request.history {
            EditHistory::Separate => CommitHistory::Separate,
            EditHistory::None => CommitHistory::None,
        };
        let prepared = match self.prepare_commit(
            staged_ops,
            StagedApply::new(preview, inverse),
            SyncOrigin::User,
            history,
            baseline.as_deref(),
        ) {
            Ok(prepared) => prepared,
            Err(error @ Error::CollaborationDataTooLarge { .. }) => {
                return refuse(failure(
                    EditFailureCode::LimitExceeded,
                    error.to_string(),
                    None,
                ));
            }
            Err(error @ Error::Operation(OpError::TableHeaderUnsupported(_))) => {
                return refuse(failure(
                    if move_answers(&steps).is_some() {
                        EditFailureCode::Unsupported
                    } else {
                        EditFailureCode::InvalidStep
                    },
                    error.to_string(),
                    None,
                ));
            }
            Err(error) => {
                if has_layout && let Some(code) = layout_failure(&error) {
                    return refuse(failure(code, error.to_string(), None));
                }
                return Err(error);
            }
        };
        if prepared.ops.iter().any(|op| {
            matches!(
                op,
                Op::AddConditionalFormat { .. }
                    | Op::RemoveConditionalFormat { .. }
                    | Op::SetDataValidations { .. }
            )
        }) && let Some(package) = &self.source_package
            && let Err(error) = xlsx_parse::serialize_workbook_with_package_and_axes(
                &prepared.model,
                package.materialize()?,
                &self.preserved.origins,
                &self.preserved.shared_string_cells,
                &self.preserved.axes,
                xlsx_parse::SaveEdits {
                    changed: true,
                    moved_references: self.moved_references_since_open,
                },
                None,
                self.active_sheet,
                false,
                &self.picture_plan(&prepared.model),
            )
        {
            if matches!(error, xlsx_parse::ParseError::UnsupportedEdit(_)) {
                return refuse(failure(
                    EditFailureCode::Unsupported,
                    error.to_string(),
                    None,
                ));
            }
            return Err(error.into());
        }
        if let Some(baseline) = &baseline
            && !self
                .authority()?
                .rehearse_local_update(
                    baseline,
                    prepared.update().ok_or_else(|| {
                        Error::CollaborativeState("a staged edit batch has no update".to_owned())
                    })?,
                )
                .map_err(authority_error)?
        {
            return Err(Error::CollaborativeState(
                "a staged edit batch does not integrate into this replica".to_owned(),
            ));
        }
        Ok(Ok(Plan {
            base_version: version,
            source: request.source,
            history: request.history,
            keys,
            changed,
            steps,
            staged: Some(prepared),
        }))
    }

    /// Resolves, stages and rehearses a batch like [`Workbook::apply_edits`], then discards it.
    /// Nothing changes. `Err` is an internal failure.
    pub fn validate_edits(&self, request: &EditRequest) -> Result<ValidationOutcome> {
        self.validate_edits_with_policy(request, false)
    }

    fn validate_edits_with_policy(
        &self,
        request: &EditRequest,
        allow_protected: bool,
    ) -> Result<ValidationOutcome> {
        if let Err(refusal) = self.check_edit_request(request) {
            return Ok(Err(refusal));
        }
        if let Some(step) = request
            .steps
            .first()
            .filter(|step| step.operation.is_structure())
        {
            return Ok(self
                .plan_structure(request, step, allow_protected)?
                .map(|plan| EditValidation {
                    base_version: self.version(),
                    would_apply: plan.prepared.is_some(),
                    previews: vec![EditPreview {
                        step_index: 0,
                        target: plan.target,
                        would_change: plan.prepared.is_some(),
                        changed_cell_count: 0,
                        replace: None,
                    }],
                }));
        }
        let mut plan = match self.plan(request, allow_protected)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        if self.needs_alternate_preview()
            && let Some(prepared) = &mut plan.staged
        {
            let seeds = edit_seeds(&plan.steps, &plan.changed);
            let _ = self.recalculate_planned_edits(
                prepared,
                &seeds,
                request.calculation.now_serial,
                needs_full_edit_recalculation(&plan.steps, &plan.changed),
                move_answers(&plan.steps),
            );
            if let Err(refusal) = self.check_alternate_preview(&plan.base_version, prepared)? {
                return Ok(Err(refusal));
            }
        }
        Ok(Ok(EditValidation {
            base_version: plan.base_version,
            would_apply: plan.staged.is_some(),
            previews: plan
                .steps
                .iter()
                .zip(&plan.changed)
                .map(|(planned, change)| EditPreview {
                    step_index: planned.index,
                    target: planned.target.clone(),
                    would_change: change.any(),
                    changed_cell_count: change.cells.len() as u32,
                    replace: planned.replace.clone(),
                })
                .collect(),
        }))
    }

    /// Applies every step or none. A policy failure comes back as an [`EditRefusal`] with the
    /// workbook, its history and its proposals untouched; `Err` is an internal failure.
    ///
    /// An applied batch is one committed change, recalculated before the update is published:
    /// one undo step for [`EditHistory::Separate`], none for [`EditHistory::None`].
    pub fn apply_edits(&mut self, request: &EditRequest) -> Result<EditOutcome> {
        self.apply_edits_with_policy(request, false)
    }

    /// Ends the pictures in the cells `steps` wrote. `undoable` where the last step of the history
    /// is that write.
    fn end_pictures_under(&mut self, steps: &[Planned], undoable: bool) {
        let written = |step: &&Planned| step.claims.content && step.replace.is_none();
        for step in steps.iter().filter(written) {
            let range = match step.effect {
                Effect::MoveRange { destination, .. } => destination,
                _ => step.resolved.range,
            };
            let kept = match step.effect {
                Effect::CopyRange { unmoved, .. } => unmoved,
                _ => step.claims.fill_source,
            };
            self.end_overwritten_pictures(step.resolved.sheet, range, kept, undoable);
        }
    }

    fn apply_edits_with_policy(
        &mut self,
        request: &EditRequest,
        allow_protected: bool,
    ) -> Result<EditOutcome> {
        if let Err(refusal) = self.check_edit_request(request) {
            return Ok(Err(refusal));
        }
        if let Some(step) = request
            .steps
            .first()
            .filter(|step| step.operation.is_structure())
        {
            return self.apply_structure(request, step, allow_protected);
        }
        let plan = match self.plan(request, allow_protected)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let options = CalculationOptions {
            now_serial: request.calculation.now_serial,
        };
        self.apply_edit_plan(plan, options)
    }

    fn apply_edit_plan(
        &mut self,
        mut plan: Plan,
        options: CalculationOptions,
    ) -> Result<EditOutcome> {
        let Some((copy, unevaluated)) = self.calculate_copy(&mut plan, options)? else {
            return self.commit_edit_plan(plan, options, None);
        };
        let outcome = self.commit_edit_plan(plan, options, Some(copy));
        if !matches!(outcome, Ok(Ok(_)))
            && let Some(unevaluated) = unevaluated
        {
            self.graph = Some(self.copy_cell_graph(Some(&unevaluated)));
            self.mark_graph_current();
        }
        outcome
    }

    /// Recalculates a batch of one copy on the workbook's own graph, as typed cells are. Also
    /// gives what the graph taken for it knew of unevaluated cells. `None` leaves the batch to
    /// [`Workbook::recalculate_planned_edits`].
    fn calculate_copy(
        &mut self,
        plan: &mut Plan,
        options: CalculationOptions,
    ) -> Result<Option<(CopyCalculation, Option<DepGraph>)>> {
        let ([step], Some(prepared)) = (plan.steps.as_slice(), &mut plan.staged) else {
            return Ok(None);
        };
        if !matches!(step.effect, Effect::CopyRange { .. })
            || self.needs_cell_alternate_preview(
                std::iter::once(step.resolved.sheet),
                prepared.model.styles != self.model.styles,
            )?
        {
            return Ok(None);
        }
        let touched = prepared
            .ops
            .iter()
            .filter_map(|op| match op {
                Op::SetCell { sheet, at, cell } => Some((*sheet, *at, cell.formula.clone())),
                _ => None,
            })
            .collect::<Vec<_>>();
        let unevaluated = self.graph.as_ref().map(|graph| {
            let kept = DepGraph::build(&Default::default());
            kept.adopt_unevaluated(graph);
            kept
        });
        self.ensure_graph();
        let keeps_graph = self.keeps_graph_current(&touched);
        let mut graph = self.graph.take().expect("graph initialized");
        let result = super::recalculate_changed_cell_inputs(
            &mut prepared.model,
            &mut graph,
            &touched,
            &edit_seeds(&plan.steps, &plan.changed),
            options,
            self.rand_seed,
        );
        let calculation = CopyCalculation {
            recalculated: (graph, result),
            keeps_graph,
        };
        Ok(Some((calculation, unevaluated)))
    }

    fn commit_edit_plan(
        &mut self,
        plan: Plan,
        options: CalculationOptions,
        copy: Option<CopyCalculation>,
    ) -> Result<EditOutcome> {
        let is_copy = copy.is_some();
        let undoable = plan.history == EditHistory::Separate;
        let keeps_graph = copy.as_ref().is_none_or(|copy| copy.keeps_graph);
        let calculated = copy.map(|copy| copy.recalculated);
        let StagedEdits {
            application,
            steps,
            outcome,
            ..
        } = match self.stage_plan(plan, options.now_serial, calculated)? {
            Ok(staged) => staged,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let Some((prepared, recalculated)) = outcome else {
            return Ok(Ok(application));
        };
        let moved_answers = move_answers(&steps);
        if self.version() != application.base_version {
            return Ok(Err(refusal(
                self.version(),
                failure(
                    EditFailureCode::StaleVersion,
                    "the workbook changed while the batch was staged".to_owned(),
                    None,
                ),
            )));
        }
        let committed = if is_copy {
            self.commit_prepared_cell_inputs(prepared)
        } else {
            self.commit_prepared(prepared)
        };
        let update = match committed {
            Ok(update) => update,
            Err(error @ Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(_))) => {
                return Ok(Err(refusal(
                    self.version(),
                    failure(EditFailureCode::Unsupported, error.to_string(), None),
                )));
            }
            Err(error) => return Err(error),
        };
        self.end_pictures_under(&steps, undoable);
        match (recalculated, moved_answers) {
            (Some((graph, result)), Some(_)) => {
                self.adopt_calculated_preview(graph, &result, options);
            }
            (None, Some(answers)) => {
                if let Some(graph) = &self.graph {
                    graph.carry_answers(answers);
                }
                self.recalculate_scope(CalculationScope::Kept, &[], options);
            }
            (Some((graph, result)), None) => {
                self.dirty_geometry_cells(&result.changed);
                self.graph = Some(graph);
                if keeps_graph {
                    self.mark_graph_current();
                }
                self.last_calculation = calculation_result(&result);
                self.calculated_now = options.now_serial;
            }
            (None, None) => {}
        }
        self.publish(update);
        Ok(Ok(application))
    }

    /// Carries a batch out on a copy, up to the commit.
    fn stage_edits(
        &self,
        request: &EditRequest,
        allow_protected: bool,
    ) -> Result<std::result::Result<StagedEdits, EditRefusal>> {
        let plan = match self.plan(request, allow_protected)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        self.stage_plan(plan, request.calculation.now_serial, None)
    }

    /// `calculated` is the outcome of a plan already recalculated.
    fn stage_plan(
        &self,
        plan: Plan,
        now_serial: Option<f64>,
        calculated: Option<(DepGraph, RecalcResult)>,
    ) -> Result<std::result::Result<StagedEdits, EditRefusal>> {
        let Plan {
            base_version,
            source,
            keys,
            steps,
            changed,
            staged,
            ..
        } = plan;
        let receipts = steps
            .iter()
            .zip(&changed)
            .map(|(planned, change)| EditReceipt {
                step_index: planned.index,
                changed: change.any(),
                target: planned.target.clone(),
                changed_cells: if matches!(planned.effect, Effect::CopyRange { .. }) {
                    Vec::new()
                } else {
                    change
                        .cells
                        .iter()
                        .map(|&(sheet, row, col)| cell_target(&keys, sheet, CellRef::new(row, col)))
                        .collect()
                },
                replace: planned.replace.clone(),
            })
            .collect();
        let Some(mut prepared) = staged else {
            let application = EditApplication {
                version: base_version.clone(),
                base_version,
                applied: false,
                source,
                receipts,
                changed_sheets: Vec::new(),
                calculation: EditCalculation::default(),
            };
            return Ok(Ok(StagedEdits {
                application,
                steps,
                changed,
                outcome: None,
            }));
        };
        let seeds = edit_seeds(&steps, &changed);
        let recalculated = calculated.or_else(|| {
            self.recalculate_planned_edits(
                &mut prepared,
                &seeds,
                now_serial,
                needs_full_edit_recalculation(&steps, &changed),
                move_answers(&steps),
            )
        });
        let changed_sheets = steps
            .iter()
            .zip(&changed)
            .filter(|(planned, change)| {
                change.any()
                    && (!change.layout || planned.claims.layout.is_some() || planned.claims.content)
                    && !matches!(planned.effect, Effect::MoveRange { .. })
            })
            .map(|(planned, _)| planned.resolved.sheet)
            .chain(seeds.iter().map(|(sheet, _)| *sheet))
            .chain(prepared.rewritten_table_cells().filter_map(|(sheet, at)| {
                (super::stored_formula(&self.model, sheet, at)
                    != super::stored_formula(&prepared.model, sheet, at))
                .then_some(sheet)
            }))
            .chain(
                recalculated
                    .iter()
                    .flat_map(|(_, result)| result.changed.iter().map(|(sheet, _)| *sheet)),
            )
            .collect::<BTreeSet<_>>()
            .into_iter()
            .filter_map(|sheet| keys.get(sheet.0 as usize).cloned())
            .collect();
        let application = EditApplication {
            base_version,
            version: DocumentVersion::new(&self.version_nonce, self.committed_changes + 1),
            applied: true,
            source,
            receipts,
            changed_sheets,
            calculation: recalculated
                .as_ref()
                .map_or_else(EditCalculation::default, |(_, result)| {
                    edit_calculation(&keys, result, &seeds)
                }),
        };
        let bytes = serde_json::to_vec(&application)
            .map_err(|error| Error::InvalidOperation(error.to_string()))?
            .len();
        if bytes > MAX_RESPONSE_BYTES {
            return Ok(Err(refusal(
                application.base_version,
                failure(
                    EditFailureCode::LimitExceeded,
                    format!("the batch's result exceeds {MAX_RESPONSE_BYTES} bytes"),
                    None,
                ),
            )));
        }
        Ok(Ok(StagedEdits {
            application,
            steps,
            changed,
            outcome: Some((prepared, recalculated)),
        }))
    }

    /// What [`Workbook::apply_edits`] would do, with the cells it would write and the others it
    /// would recalculate. A step on whole sheets, rows or columns lists no cells. Nothing changes.
    ///
    /// For betteroffice-agents, no promise.
    #[doc(hidden)]
    pub fn preview_edits(
        &self,
        request: &EditRequest,
    ) -> Result<std::result::Result<EditsPreview, EditRefusal>> {
        if let Err(refusal) = self.check_edit_request(request) {
            return Ok(Err(refusal));
        }
        if let Some(step) = request
            .steps
            .first()
            .filter(|step| step.operation.is_structure())
        {
            let version = self.version();
            return Ok(self.plan_structure(request, step, false)?.map(|plan| {
                let applied = plan.prepared.is_some();
                EditsPreview {
                    application: EditApplication {
                        base_version: version.clone(),
                        version,
                        applied,
                        source: request.source,
                        receipts: vec![EditReceipt {
                            step_index: 0,
                            changed: applied,
                            target: plan.target,
                            changed_cells: Vec::new(),
                            replace: None,
                        }],
                        changed_sheets: Vec::new(),
                        calculation: EditCalculation::default(),
                    },
                    cells: Vec::new(),
                    recalculated: Vec::new(),
                }
            }));
        }
        let StagedEdits {
            application,
            changed,
            outcome,
            ..
        } = match self.stage_edits(request, false)? {
            Ok(staged) => staged,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let Some((prepared, recalculated)) = outcome else {
            return Ok(Ok(EditsPreview {
                application,
                cells: Vec::new(),
                recalculated: Vec::new(),
            }));
        };
        if self.needs_alternate_preview()
            && let Err(refusal) =
                self.check_alternate_preview(&application.base_version, &prepared)?
        {
            return Ok(Err(refusal));
        }
        let after = &prepared.model;
        let mut written: BTreeSet<_> = changed.into_iter().flat_map(|step| step.cells).collect();
        for (sheet, at) in prepared.rewritten_table_cells() {
            if super::stored_formula(&self.model, sheet, at)
                != super::stored_formula(after, sheet, at)
            {
                written.insert((sheet, at.row, at.col));
            }
        }
        let written = || {
            let cells = written.iter();
            cells.map(|&(sheet, row, col)| (sheet, CellRef::new(row, col)))
        };
        let recalc = recalculated.map(|(_, result)| result);
        let mut cells = written_cells(&self.model, after, written());
        for group in cells.chunk_by_mut(|a, b| a.address.sheet == b.address.sheet) {
            let sheet = group[0].address.sheet.0 as usize;
            let filled = [&self.model, after].map(|model| spilled(&model.sheets[sheet]));
            for change in group {
                let inputs = [&mut change.input_before, &mut change.input_after];
                for (filled, input) in filled.iter().zip(inputs) {
                    if filled.contains(&change.address.cell) {
                        input.clear();
                    }
                }
            }
        }
        Ok(Ok(EditsPreview {
            application,
            cells,
            recalculated: recalculated_cells(&self.model, after, recalc, &written().collect()),
        }))
    }

    /// Refuses a batch whose outcome the save cannot write next to alternate content.
    fn check_alternate_preview(
        &self,
        base_version: &DocumentVersion,
        prepared: &super::staging::PreparedCommit,
    ) -> Result<std::result::Result<(), EditRefusal>> {
        match self.validate_alternate_preview(&prepared.model, &self.preserved) {
            Ok(()) => Ok(Ok(())),
            Err(error @ Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(_))) => {
                Ok(Err(refusal(
                    base_version.clone(),
                    failure(EditFailureCode::Unsupported, error.to_string(), None),
                )))
            }
            Err(error) => Err(error),
        }
    }

    fn recalculate_planned_edits(
        &self,
        prepared: &mut super::staging::PreparedCommit,
        seeds: &[(SheetId, CellRef)],
        now_serial: Option<f64>,
        full_recalculation: bool,
        moved_answers: Option<&[MovedAnswer]>,
    ) -> Option<(DepGraph, RecalcResult)> {
        let Some(answers) = moved_answers else {
            return Some(self.recalculate_edit_preview(
                prepared,
                seeds,
                now_serial,
                full_recalculation,
            ));
        };
        let scope = CalculationScope::of(&self.model, &prepared.ops).confirmed(
            &CalculationInputs::of(&self.model, &reached_sheets(&prepared.ops)),
            &prepared.model,
        );
        if !self.is_collaborative() && scope == CalculationScope::Kept {
            return None;
        }
        let previous = self.graph_with_moved_answers(answers);
        Some(xlsx_calc::rebuild_and_recalc_all_after(
            &mut prepared.model,
            previous.as_ref(),
            now_serial,
            self.rand_seed,
        ))
    }

    pub(super) fn recalculate_edit_preview(
        &self,
        prepared: &mut super::staging::PreparedCommit,
        seeds: &[(SheetId, CellRef)],
        now_serial: Option<f64>,
        full_recalculation: bool,
    ) -> (DepGraph, RecalcResult) {
        if full_recalculation || (self.is_collaborative() && self.needs_alternate_preview()) {
            return xlsx_calc::rebuild_and_recalc_all_after(
                &mut prepared.model,
                self.graph.as_ref(),
                now_serial,
                self.rand_seed,
            );
        }
        let tables_changed =
            prepared.table_references_rewritten() || self.model.tables != prepared.model.tables;
        let names_changed = self.model.defined_names != prepared.model.defined_names
            && prepared.ops.iter().any(writes_filter_or_name);
        let tracks_or_filter_changed = prepared.ops.iter().any(|op| {
            matches!(
                op,
                Op::SetColWidth { .. }
                    | Op::SetColVisibility { .. }
                    | Op::SetRowHeight { .. }
                    | Op::SetRowVisibility { .. }
                    | Op::SetAutoFilter { .. }
            )
        });
        let model = &mut prepared.model;
        let mut graph = DepGraph::build(model);
        // the staged values were computed before the batch, so a batch that
        // changes the currency evidence recalculates every formula
        graph.computed_with_currency_of(&self.model);
        match &self.graph {
            Some(previous) => graph.adopt_unevaluated(previous),
            None => super::assume_unevaluated(&graph, &self.last_calculation),
        }
        let recalculated = if tables_changed || tracks_or_filter_changed || names_changed {
            xlsx_calc::engine::recalc_all_kept(model, &mut graph, now_serial, self.rand_seed)
        } else {
            recalc_after_with_seed(model, &mut graph, seeds, now_serial, self.rand_seed)
        };
        (graph, recalculated)
    }

    /// [`Workbook::read_cells`] over JSON. An oversized request or response is refused with
    /// `limit-exceeded`; a malformed request is [`Error::InvalidRequest`].
    pub fn read_cells_json(&self, request: &str) -> Result<String> {
        if let Some(refused) = self.oversized_request(request) {
            return Ok(refused);
        }
        self.bounded_json(&self.read_cells(&decode::<ReadRequest>(request)?)?)
    }

    /// [`Workbook::find_text`] over JSON, bounded like [`Workbook::read_cells_json`].
    pub fn find_text_json(&self, request: &str) -> Result<String> {
        if let Some(refused) = self.oversized_request(request) {
            return Ok(refused);
        }
        self.bounded_json(&self.find_text(&decode::<FindRequest>(request)?)?)
    }

    /// [`Workbook::validate_edits`] over JSON, bounded like [`Workbook::read_cells_json`].
    pub fn validate_edits_json(&self, request: &str) -> Result<String> {
        if let Some(refused) = self.oversized_request(request) {
            return Ok(refused);
        }
        let (request, allow_protected) = self.decode_agent_edits(request)?;
        self.bounded_json(&self.validate_edits_with_policy(&request, allow_protected)?)
    }

    /// [`Workbook::apply_edits`] over JSON; the result is bounded before the batch commits.
    pub fn apply_edits_json(&mut self, request: &str) -> Result<String> {
        if let Some(refused) = self.oversized_request(request) {
            return Ok(refused);
        }
        let (request, allow_protected) = self.decode_agent_edits(request)?;
        let outcome = self.apply_edits_with_policy(&request, allow_protected)?;
        encode(&outcome)
    }

    pub fn apply_edits_json_with_calculation(
        &mut self,
        request: &str,
        calculation: CalculationOptions,
    ) -> Result<String> {
        if let Some(refused) = self.oversized_request(request) {
            return Ok(refused);
        }
        let mut decoded = decode::<EditRequest>(request)?;
        decoded.calculation.now_serial = decoded.calculation.now_serial.or(calculation.now_serial);
        let outcome = self.apply_edits(&decoded)?;
        encode(&outcome)
    }

    fn decode_agent_edits(&self, request: &str) -> Result<(EditRequest, bool)> {
        if !request.contains("\"protectedSheets\"") {
            return Ok((decode::<EditRequest>(request)?, false));
        }
        let mut value = decode::<Value>(request)?;
        let protection = value
            .as_object_mut()
            .and_then(|object| object.remove("protectedSheets"));
        let allow = match protection.as_ref().and_then(Value::as_str) {
            Some("allow") => true,
            Some("refuse") => false,
            None if protection.is_none() => false,
            _ => {
                return Err(Error::InvalidRequest(
                    super::target::PROTECTED_SHEETS_VALUES.to_owned(),
                ));
            }
        };
        let request: EditRequest = read_value(value).map_err(Error::InvalidRequest)?;
        if allow && (request.source != EditSource::Agent || self.is_collaborative()) {
            return Err(Error::InvalidRequest(
                super::target::PROTECTED_SHEETS_STANDALONE.to_owned(),
            ));
        }
        Ok((request, allow))
    }

    fn oversized_request(&self, request: &str) -> Option<String> {
        (request.len() > MAX_REQUEST_BYTES).then(|| {
            self.limit_refusal(format!(
                "a request carries at most {MAX_REQUEST_BYTES} bytes"
            ))
        })
    }

    fn bounded_json<T: Serialize>(
        &self,
        outcome: &std::result::Result<T, EditRefusal>,
    ) -> Result<String> {
        let json = encode(outcome)?;
        if json.len() <= MAX_RESPONSE_BYTES {
            return Ok(json);
        }
        Ok(self.limit_refusal(format!("the result exceeds {MAX_RESPONSE_BYTES} bytes")))
    }

    fn limit_refusal(&self, message: String) -> String {
        let refused: std::result::Result<(), EditRefusal> = Err(refusal(
            self.version(),
            failure(EditFailureCode::LimitExceeded, message, None),
        ));
        encode(&refused).expect("a refusal encodes")
    }
}

fn decode<T: DeserializeOwned>(request: &str) -> Result<T> {
    serde_json::from_str(request).map_err(|error| Error::InvalidRequest(error.to_string()))
}

fn encode<T: Serialize>(outcome: &std::result::Result<T, EditRefusal>) -> Result<String> {
    outcome_json(outcome).map_err(|error| Error::InvalidOperation(error.to_string()))
}

fn needs_full_edit_recalculation(steps: &[Planned], changed: &[StepChanges]) -> bool {
    steps.iter().zip(changed).any(|(planned, change)| {
        !change.cells.is_empty()
            && matches!(
                planned.effect,
                Effect::ApplyFormat(_) | Effect::FillRange(_)
            )
    })
}

fn edit_seeds(steps: &[Planned], changed: &[StepChanges]) -> Vec<(SheetId, CellRef)> {
    steps
        .iter()
        .zip(changed)
        .filter(|(planned, _)| planned.claims.content)
        .flat_map(|(_, change)| {
            change
                .cells
                .iter()
                .map(|&(sheet, row, col)| (sheet, CellRef::new(row, col)))
        })
        .collect()
}

fn move_answers(steps: &[Planned]) -> Option<&[MovedAnswer]> {
    match &steps.first()?.effect {
        Effect::MoveRange { answers, .. } => Some(answers),
        _ => None,
    }
}

fn edit_calculation(
    keys: &[String],
    result: &RecalcResult,
    seeds: &[(SheetId, CellRef)],
) -> EditCalculation {
    let written = seeds
        .iter()
        .map(|(sheet, cell)| (sheet.0, cell.row, cell.col))
        .collect::<HashSet<_>>();
    let dependents = result
        .changed
        .iter()
        .filter(|(sheet, cell)| !written.contains(&(sheet.0, cell.row, cell.col)))
        .copied()
        .collect::<Vec<_>>();
    let (changed, changed_cut) = capped_targets(keys, &dependents);
    let (cycle_cells, cycles_cut) = capped_targets(keys, &result.cycle_cells);
    let (limited_cells, limited_cut) = capped_targets(keys, &result.limited_cells);
    EditCalculation {
        changed,
        cycle_cells,
        limited_cells,
        truncated: changed_cut || cycles_cut || limited_cut,
    }
}

fn structure_calculation(keys: &[String], result: MutationResult) -> EditCalculation {
    let targets = |addresses: Vec<CellAddress>| {
        let cells = addresses
            .into_iter()
            .map(|address| (address.sheet, address.cell))
            .collect::<Vec<_>>();
        capped_targets(keys, &cells)
    };
    let (changed, changed_cut) = targets(result.changed);
    let (cycle_cells, cycles_cut) = targets(result.cycle_cells);
    let (limited_cells, limited_cut) = targets(result.limited_cells);
    EditCalculation {
        changed,
        cycle_cells,
        limited_cells,
        truncated: changed_cut || cycles_cut || limited_cut,
    }
}

fn capped_targets(keys: &[String], cells: &[(SheetId, CellRef)]) -> (Vec<CellTarget>, bool) {
    let targets = cells
        .iter()
        .filter(|(sheet, _)| (sheet.0 as usize) < keys.len())
        .take(MAX_DIAGNOSTIC_CELLS)
        .map(|(sheet, cell)| cell_target(keys, *sheet, *cell))
        .collect();
    (targets, cells.len() > MAX_DIAGNOSTIC_CELLS)
}

#[cfg(test)]
#[path = "batch_wire_tests.rs"]
mod wire_tests;

#[cfg(test)]
mod tests {
    use super::super::CELL_WRITE_CHECKS;
    use super::*;
    use crate::RangeAddress;
    use serde_json::json;
    use xlsx_model::CellProvider;

    #[test]
    fn apply_format_round_trips_and_names_the_destination() {
        let target = json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2:D4"}});
        let wire = json!({
            "op": "applyFormat",
            "target": target,
            "source": {"sheetId": "sheet:1", "range": {
                "kind": "rowCol", "start": {"row": 0, "col": 0}, "end": {"row": 1, "col": 1}
            }},
        });
        let step: EditStep = serde_json::from_value(wire.clone()).unwrap();
        assert!(matches!(step.operation, EditOperation::ApplyFormat { .. }));
        assert_eq!(
            serde_json::to_value(step.operation.target()).unwrap(),
            target
        );
        assert_eq!(serde_json::to_value(step).unwrap(), wire);
    }

    #[test]
    fn fill_range_round_trips_and_names_the_destination() {
        let target = json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2:D4"}});
        let wire = json!({
            "op": "fillRange",
            "source": {"sheetId": "sheet:0", "range": {
                "kind": "rowCol", "start": {"row": 1, "col": 1}, "end": {"row": 1, "col": 2}
            }},
            "target": target,
        });
        let step: EditStep = serde_json::from_value(wire.clone()).unwrap();
        assert!(matches!(step.operation, EditOperation::FillRange { .. }));
        assert_eq!(
            serde_json::to_value(step.operation.target()).unwrap(),
            target
        );
        assert_eq!(serde_json::to_value(step).unwrap(), wire);
    }

    #[test]
    fn move_range_round_trips_and_names_the_destination() {
        let target = json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2"}});
        let wire = json!({
            "op": "moveRange",
            "source": {"sheetId": "sheet:0", "range": {
                "kind": "rowCol", "start": {"row": 0, "col": 0}, "end": {"row": 1, "col": 1}
            }},
            "target": target,
        });
        let step: EditStep = serde_json::from_value(wire.clone()).unwrap();
        assert!(matches!(step.operation, EditOperation::MoveRange { .. }));
        assert_eq!(
            serde_json::to_value(step.operation.target()).unwrap(),
            target
        );
        assert_eq!(serde_json::to_value(step).unwrap(), wire);
    }

    #[test]
    fn move_range_plans_cross_sheet_rewrites_without_mutating_the_workbook() {
        let mut model = xlsx_model::Workbook::default();
        let mut data = Sheet::new("Data");
        data.set_cell(
            CellRef::new(0, 0),
            xlsx_model::Cell {
                value: CellValue::Number { value: 7.0 },
                ..Default::default()
            },
        );
        let mut other = Sheet::new("Other");
        other.set_cell(
            CellRef::new(0, 0),
            xlsx_model::Cell {
                formula: Some("Data!A1*2".to_owned()),
                ..Default::default()
            },
        );
        model.sheets.extend([data, other]);
        let workbook = Workbook::from_model(model).unwrap();
        let version = workbook.version();
        let request = serde_json::from_value(json!({
            "expectVersion": version,
            "steps": [{
                "op": "moveRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2"}},
            }],
        }))
        .unwrap();
        let plan = workbook.plan(&request, false).unwrap().unwrap();
        assert_eq!(plan.changed[0].cells.len(), 3);
        let staged = plan.staged.unwrap();
        let at = CellRef::new(0, 0);
        assert_eq!(
            super::super::stored_formula(&staged.model, SheetId(1), at),
            Some("Data!B2*2")
        );
        assert_eq!(
            super::super::stored_formula(&workbook.model, SheetId(1), at),
            Some("Data!A1*2")
        );
        assert_eq!(workbook.version(), version);
    }

    fn overlapping_move_model() -> xlsx_model::Workbook {
        let mut model = xlsx_model::Workbook::default();
        let mut data = Sheet::new("Data");
        for (row, value) in [(0, 1.0), (1, 2.0)] {
            data.set_cell(
                CellRef::new(row, 0),
                xlsx_model::Cell {
                    value: CellValue::Number { value },
                    ..Default::default()
                },
            );
        }
        for (at, formula) in [
            (CellRef::new(2, 0), "A1+A2"),
            (CellRef::new(0, 1), "A3"),
            (CellRef::new(4, 1), "SUM(A1:A3)"),
        ] {
            data.set_cell(
                at,
                xlsx_model::Cell {
                    formula: Some(formula.to_owned()),
                    ..Default::default()
                },
            );
        }
        model.sheets.push(data);
        model
    }

    fn assert_overlapping_move(model: &xlsx_model::Workbook) {
        let sheet = SheetId(0);
        let value = |row| model.sheet(sheet).unwrap().cell(CellRef::new(row, 0));
        assert!(value(0).is_none_or(|cell| cell.value == CellValue::Empty));
        assert_eq!(value(1).unwrap().value, CellValue::Number { value: 1.0 });
        assert_eq!(value(2).unwrap().value, CellValue::Number { value: 2.0 });
        assert_eq!(
            super::super::stored_formula(model, sheet, CellRef::new(3, 0)),
            Some("A2+A3")
        );
        assert_eq!(
            super::super::stored_formula(model, sheet, CellRef::new(0, 1)),
            Some("A4")
        );
        assert_eq!(
            super::super::stored_formula(model, sheet, CellRef::new(4, 1)),
            Some("SUM(A2:A4)")
        );
    }

    #[test]
    fn move_range_records_each_cell_once_when_source_and_target_overlap() {
        let model = overlapping_move_model();
        let source = CellRange::new(CellRef::new(0, 0), CellRef::new(2, 0));
        let target = CellRange::new(CellRef::new(1, 0), CellRef::new(3, 0));
        let ops = crate::move_range::move_range_ops(&model, SheetId(0), source, target, None)
            .unwrap_or_else(|_| panic!("the move plans"));
        let mut cells = ops
            .iter()
            .map(|op| match op {
                Op::SetCell { sheet, at, .. } => (sheet.0, at.row, at.col),
                _ => panic!("a move writes cells only"),
            })
            .collect::<Vec<_>>();
        let planned = cells.len();
        cells.dedup();
        assert_eq!(cells.len(), planned);
        assert_eq!(planned, 6);

        let mut workbook = Workbook::from_model(model.clone()).unwrap();
        workbook
            .move_range(
                SheetId(0),
                source,
                CellRef::new(1, 0),
                crate::CalculationOptions::default(),
            )
            .unwrap();
        assert_overlapping_move(&workbook.model);

        let workbook = Workbook::from_model(model).unwrap();
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "moveRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:A3"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A2"}},
            }],
        }))
        .unwrap();
        let plan = workbook.plan(&request, false).unwrap().unwrap();
        assert_eq!(plan.changed[0].cells.len(), planned);
        assert_overlapping_move(&plan.staged.unwrap().model);
    }

    #[test]
    fn move_range_budgets_source_text_before_preservation_checks() {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        for row in 0..40 {
            sheet.set_cell(
                CellRef::new(row, 0),
                xlsx_model::Cell {
                    value: CellValue::Text {
                        value: "😀".repeat(16_000),
                    },
                    ..Default::default()
                },
            );
        }
        sheet.merges.push(CellRange::parse_a1("A1:A2").unwrap());
        model.sheets.push(sheet);
        let mut workbook = Workbook::from_model(model).unwrap();
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "moveRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:A40"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B1"}},
            }],
        }))
        .unwrap();
        let refusal = workbook.validate_edits(&request).unwrap().unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
        assert_eq!(
            workbook.apply_edits(&request).unwrap().unwrap_err(),
            refusal
        );
    }

    #[test]
    fn move_range_refuses_locked_target_before_cell_budget() {
        let mut parts =
            ooxml_opc::unzip_parts(&super::super::edit_tests::workbook_bytes()).unwrap();
        let (_, xml) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        *xml = std::str::from_utf8(xml)
            .unwrap()
            .replace("</worksheet>", "<sheetProtection sheet=\"1\"/></worksheet>")
            .into_bytes();
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "moveRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:A60000"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B1"}},
            }],
        }))
        .unwrap();
        let refusal = workbook.validate_edits(&request).unwrap().unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::LockedTarget);
        assert_eq!(
            workbook.apply_edits(&request).unwrap().unwrap_err(),
            refusal
        );
    }

    #[test]
    fn move_range_checks_destination_guard_before_merged_range() {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.merges.push(CellRange::parse_a1("A1:B1").unwrap());
        model.sheets.push(sheet);
        let mut workbook = Workbook::from_model(model).unwrap();
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "moveRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:B1"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "C1"}},
                "expect": {"cells": [[{"displayText": "wrong"}]]},
            }],
        }))
        .unwrap();
        let refusal = workbook.validate_edits(&request).unwrap().unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::ContentMismatch);
        assert_eq!(
            workbook.apply_edits(&request).unwrap().unwrap_err(),
            refusal
        );
    }

    #[test]
    fn move_range_carries_formula_answers_through_undo_and_redo() {
        let mut model = xlsx_model::Workbook::default();
        model.sheets.push(Sheet::new("Data"));
        let mut workbook = Workbook::from_model(model).unwrap();
        let options = CalculationOptions::default();
        let sheet = SheetId(0);
        let a1 = CellRef::new(0, 0);
        let b1 = CellRef::new(0, 1);
        let d1 = CellRef::new(0, 3);
        workbook.edit_cell(sheet, d1, "1", options).unwrap();
        workbook
            .edit_cell(sheet, a1, "=IFERROR(TYPO(1),D1)", options)
            .unwrap();
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "moveRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B1"}},
            }],
        }))
        .unwrap();
        assert!(
            workbook
                .validate_edits(&request)
                .unwrap()
                .unwrap()
                .would_apply
        );
        assert!(workbook.apply_edits(&request).unwrap().unwrap().applied);
        assert!(workbook.undo(options).unwrap().applied);
        assert_eq!(
            workbook.model.value(sheet, a1),
            CellValue::Number { value: 1.0 }
        );
        assert_eq!(workbook.model.value(sheet, b1), CellValue::Empty);
        assert!(workbook.redo(options).unwrap().applied);
        assert_eq!(workbook.model.value(sheet, a1), CellValue::Empty);
        workbook.edit_cell(sheet, d1, "2", options).unwrap();
        assert_eq!(
            workbook.model.value(sheet, b1),
            CellValue::Number { value: 2.0 }
        );
    }

    #[test]
    fn a_stale_copy_leaves_later_calculations_as_they_were() {
        let options = CalculationOptions::default();
        let sheet = SheetId(0);
        let run = |stale: bool| {
            let mut data = Sheet::new("Data");
            for (col, (value, formula)) in [
                (1.0, None),
                (2.0, Some("A1*2")),
                (42.0, Some("TYPO(1)")),
                (7.0, Some("3+4")),
                (43.0, Some("C1+A1")),
                (2.0, Some("IFERROR(TYPO(1),B1)")),
            ]
            .into_iter()
            .enumerate()
            {
                let cell = xlsx_model::Cell {
                    value: CellValue::Number { value },
                    formula: formula.map(str::to_owned),
                    ..Default::default()
                };
                data.set_cell(CellRef::new(0, col as u32), cell);
            }
            let mut model = xlsx_model::Workbook::default();
            model.sheets.push(data);
            let mut workbook = Workbook::from_model(model).unwrap();
            workbook.recalculate_all(options);
            let edit = |workbook: &mut Workbook, col: u32, input: &str| {
                workbook
                    .edit_cell(sheet, CellRef::new(0, col), input, options)
                    .unwrap();
            };
            edit(&mut workbook, 6, "=IFERROR(TYPO(1),A1)");
            workbook.recalculate_all(options);
            let request = serde_json::from_value(json!({
                "expectVersion": workbook.version(),
                "steps": [{
                    "op": "copyRange",
                    "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "D1"}},
                    "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B1:C1"}},
                }],
            }))
            .unwrap();
            let plan = workbook.plan(&request, false).unwrap().unwrap();
            edit(&mut workbook, 0, "2");
            let counts = workbook.graph_reuse_counts();
            if stale {
                let refusal = workbook
                    .apply_edit_plan(plan, options)
                    .unwrap()
                    .unwrap_err();
                assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
                assert!(workbook.graph_current());
            }
            edit(&mut workbook, 0, "3");
            workbook.recalculate_all(options);
            assert_eq!(workbook.graph_reuse_counts(), (counts.0 + 1, counts.1));
            (0..7)
                .map(|col| workbook.model.value(sheet, CellRef::new(0, col)))
                .collect::<Vec<_>>()
        };
        // a stored value that rests on an unknown function stays; a typed one follows its inputs
        let expected =
            [3.0, 6.0, 42.0, 7.0, 43.0, 2.0, 3.0].map(|value| CellValue::Number { value });
        assert_eq!(run(false), expected);
        assert_eq!(run(true), expected);
    }

    #[test]
    fn fill_range_budgets_repeated_text_and_formulas_before_planning() {
        for formula in [false, true] {
            let mut model = xlsx_model::Workbook::default();
            let mut sheet = Sheet::new("Data");
            let cell = if formula {
                xlsx_model::Cell {
                    formula: Some(format!("N(\"{}\")", "x".repeat(32_763))),
                    ..Default::default()
                }
            } else {
                xlsx_model::Cell {
                    value: CellValue::Text {
                        value: "x".repeat(32_767),
                    },
                    ..Default::default()
                }
            };
            sheet.set_cell(CellRef::new(0, 0), cell);
            model.sheets.push(sheet);
            let mut workbook = Workbook::from_model(model).unwrap();
            let target =
                |a1: &str| json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": a1}});
            let request = |a1: &str| {
                serde_json::from_value::<EditRequest>(json!({
                    "expectVersion": workbook.version(),
                    "steps": [{"op": "fillRange", "source": target("A1"), "target": target(a1)}],
                }))
                .unwrap()
            };
            assert!(
                workbook
                    .validate_edits(&request("A1:A33"))
                    .unwrap()
                    .unwrap()
                    .would_apply
            );
            let requests = [request("A1:A34"), request("A1:A100000")];
            for request in requests {
                let refusal = workbook.validate_edits(&request).unwrap().unwrap_err();
                assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
                assert_eq!(
                    workbook.apply_edits(&request).unwrap().unwrap_err(),
                    refusal
                );
            }
        }
    }

    #[test]
    fn fill_range_surfaces_package_failures_as_errors() {
        let mut workbook = Workbook::open(&super::super::edit_tests::workbook_bytes()).unwrap();
        workbook.defer_source_package_for_test().unwrap();
        let Some(super::super::PackageSlot::Deferred { rebuilt, .. }) = &workbook.source_package
        else {
            unreachable!();
        };
        assert!(
            rebuilt
                .set(Err("fill fixture package failure".to_owned()))
                .is_ok()
        );
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "fillRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:A2"}},
            }],
        }))
        .unwrap();
        for error in [
            workbook.validate_edits(&request).unwrap_err(),
            workbook.apply_edits(&request).unwrap_err(),
        ] {
            assert!(
                matches!(error, Error::Package(message) if message == "fill fixture package failure")
            );
        }
    }

    #[test]
    fn fill_range_that_only_changes_styles_recalculates_formula_caches() {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        let mut format = xlsx_model::CellFormat::default();
        format.font.size_pt = Some(20.0);
        let style = model.styles.intern_cell_format(&format).unwrap();
        let source = CellRef::new(0, 0);
        let target = CellRef::new(0, 1);
        let h1 = CellRef::new(0, 7);
        for (at, style) in [(source, style), (target, None)] {
            sheet.set_cell(
                at,
                xlsx_model::Cell {
                    style,
                    value: CellValue::Number { value: 1.0 },
                    ..Default::default()
                },
            );
        }
        let cached = CellValue::Number { value: 999.0 };
        sheet.set_cell(
            h1,
            xlsx_model::Cell {
                formula: Some("2+3".to_owned()),
                value: cached.clone(),
                ..Default::default()
            },
        );
        model.sheets.push(sheet);
        let bytes =
            ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
        let mut workbook = Workbook::open(&bytes).unwrap();
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "fillRange",
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1"}},
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:B1"}},
            }],
        }))
        .unwrap();
        let preview = workbook.validate_edits(&request).unwrap().unwrap();
        assert_eq!(preview.previews[0].changed_cell_count, 1);
        let sheet = SheetId(0);
        assert_eq!(workbook.model.value(sheet, h1), cached);
        let result = workbook.apply_edits(&request).unwrap().unwrap();
        assert!(result.applied);
        assert_eq!(
            workbook.model.value(sheet, h1),
            CellValue::Number { value: 5.0 }
        );
    }

    #[test]
    fn fill_range_plans_from_the_original_source_and_recalculates_all_formulas() {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        for (col, value, formula) in [
            (0, 7.0, None),
            (1, 14.0, Some("A1+$A$1")),
            (7, 999.0, Some("2+3")),
        ] {
            sheet.set_cell(
                CellRef::new(0, col),
                xlsx_model::Cell {
                    value: CellValue::Number { value },
                    formula: formula.map(str::to_owned),
                    ..Default::default()
                },
            );
        }
        model.sheets.push(sheet);
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut workbook = Workbook::open(&bytes).unwrap();
        let target = |a1| json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": a1}});
        let request = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [
                {"op": "setCellValues", "target": target("A1"), "values": [[{"kind": "number", "value": 8.0}]]},
                {"op": "fillRange", "source": target("A1:B1"), "target": target("A1:B3")},
            ],
        }))
        .unwrap();
        {
            let plan = workbook.plan(&request, false).unwrap().unwrap();
            assert!(needs_full_edit_recalculation(&plan.steps, &plan.changed));
            assert_eq!(
                plan.changed[1].cells,
                BTreeSet::from([
                    (SheetId(0), 1, 0),
                    (SheetId(0), 1, 1),
                    (SheetId(0), 2, 0),
                    (SheetId(0), 2, 1)
                ]),
            );
        }
        let sheet = SheetId(0);
        let h1 = CellRef::new(0, 7);
        assert_eq!(
            workbook.model.value(sheet, h1),
            CellValue::Number { value: 999.0 },
        );
        assert!(
            workbook
                .sheet(sheet)
                .unwrap()
                .cell(CellRef::new(1, 0))
                .is_none()
        );

        let applied = workbook.apply_edits(&request).unwrap().unwrap();
        assert!(applied.applied);
        assert_eq!(
            applied.receipts[1]
                .changed_cells
                .iter()
                .map(|cell| cell.a1.as_str())
                .collect::<Vec<_>>(),
            ["A2", "B2", "A3", "B3"],
        );
        assert_eq!(
            workbook.model.value(sheet, CellRef::new(0, 0)),
            CellValue::Number { value: 8.0 },
        );
        assert_eq!(
            workbook.model.value(sheet, CellRef::new(1, 0)),
            CellValue::Number { value: 7.0 },
        );
        let b2 = workbook
            .sheet(sheet)
            .unwrap()
            .cell(CellRef::new(1, 1))
            .unwrap();
        assert_eq!(b2.formula.as_deref(), Some("A2+$A$1"));
        assert_eq!(b2.value, CellValue::Number { value: 15.0 });
        assert_eq!(
            workbook.model.value(sheet, h1),
            CellValue::Number { value: 5.0 }
        );
        assert_eq!(workbook.history_state().undo_depth, 1);
    }

    #[test]
    fn apply_format_tiles_the_frozen_source_and_reports_changed_cells() {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        let source_styles: Vec<_> = (0..4)
            .map(|index| {
                let mut format = xlsx_model::CellFormat::default();
                format.font.size_pt = Some(10.0 + f64::from(index));
                let style = model.styles.intern_cell_format(&format).unwrap();
                sheet.set_cell(
                    CellRef::new(index / 2, index % 2),
                    xlsx_model::Cell {
                        style,
                        value: CellValue::Number {
                            value: f64::from(index),
                        },
                        ..Default::default()
                    },
                );
                style
            })
            .collect();
        model.sheets.push(sheet);
        let mut workbook = Workbook::from_model(model).unwrap();
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "applyFormat",
                "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B1:F3"}},
                "source": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:B2"}},
            }],
        }))
        .unwrap();
        let applied = workbook.apply_edits(&request).unwrap().unwrap();
        assert_eq!(applied.receipts[0].changed_cells.len(), 15);
        let sheet = workbook.sheet(SheetId(0)).unwrap();
        for row in 0..3 {
            for col in 1..6 {
                let cell = sheet.cell(CellRef::new(row, col)).unwrap();
                assert_eq!(
                    cell.style,
                    source_styles[((row % 2) * 2 + (col - 1) % 2) as usize],
                );
            }
        }
        assert_eq!(
            sheet.cell(CellRef::new(0, 1)).unwrap().value,
            CellValue::Number { value: 1.0 },
        );
    }

    #[test]
    fn apply_format_matches_legacy_for_a_style_only_blank_and_cached_formulas() {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        let mut format = xlsx_model::CellFormat::default();
        format.font.size_pt = Some(14.0);
        let style = model.styles.intern_cell_format(&format).unwrap();
        for (col, formula, value, style) in [
            (0, None, 1.0, style),
            (1, Some("2+3"), 999.0, None),
            (2, Some(r#"SUMPRODUCT((A1:A10="")*1)"#), 99.0, None),
        ] {
            sheet.set_cell(
                CellRef::new(0, col),
                xlsx_model::Cell {
                    value: CellValue::Number { value },
                    formula: formula.map(str::to_owned),
                    style,
                },
            );
        }
        model.sheets.push(sheet);
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let sheet = SheetId(0);
        let a1 = CellRef::new(0, 0);
        let a4 = CellRef::new(3, 0);
        let options = CalculationOptions::default();
        let values = |workbook: &Workbook| {
            [1, 2].map(|col| workbook.model.value(sheet, CellRef::new(0, col)))
        };
        for collaborative in [false, true] {
            let open = |id| {
                if collaborative {
                    Workbook::open_collaborative(&bytes, id).unwrap()
                } else {
                    Workbook::open(&bytes).unwrap()
                }
            };
            let (mut legacy, mut batch) = (open(123), open(456));
            assert!(batch.model.full_precision);
            let cached = [999.0, 99.0].map(|value| CellValue::Number { value });
            assert_eq!(values(&legacy), cached);
            assert_eq!(values(&batch), cached);
            assert!(batch.sheet(sheet).unwrap().cell(a4).is_none());

            let sheet_id = batch.sheet_keys()[0].clone();
            let request = serde_json::from_value(json!({
                "expectVersion": batch.version(),
                "steps": [{
                    "op": "applyFormat",
                    "target": {"sheetId": sheet_id, "range": {"kind": "a1", "a1": "A4"}},
                    "source": {"sheetId": sheet_id, "range": {"kind": "a1", "a1": "A1"}},
                }],
            }))
            .unwrap();
            let preview = batch.validate_edits(&request).unwrap().unwrap();
            assert!(preview.would_apply);
            assert_eq!(values(&batch), cached);
            let captured = legacy
                .capture_format(sheet, CellRange::new(a1, a1))
                .unwrap();
            let painted = legacy
                .apply_format(sheet, CellRange::new(a4, a4), captured, options)
                .unwrap();
            assert!(painted.applied);
            assert!(batch.apply_edits(&request).unwrap().unwrap().applied);
            let blank = legacy.sheet(sheet).unwrap().cell(a4).unwrap();
            assert_eq!(blank.value, CellValue::Empty);
            assert_eq!(
                blank.style,
                legacy.sheet(sheet).unwrap().cell(a1).unwrap().style,
            );
            assert_eq!(batch.sheet(sheet).unwrap().cell(a4), Some(blank));
            let calculated = [5.0, 9.0].map(|value| CellValue::Number { value });
            assert_eq!(values(&legacy), calculated);
            assert_eq!(values(&batch), values(&legacy));

            assert!(legacy.undo(options).unwrap().applied);
            assert!(batch.undo(options).unwrap().applied);
            assert!(legacy.sheet(sheet).unwrap().cell(a4).is_none());
            assert!(batch.sheet(sheet).unwrap().cell(a4).is_none());
            assert_eq!(values(&legacy), calculated);
            assert_eq!(values(&batch), values(&legacy));
        }
    }

    #[test]
    fn apply_format_budgets_source_cells_separately_and_cumulatively() {
        let mut model = xlsx_model::Workbook::default();
        model.sheets.push(Sheet::new("Data"));
        let workbook = Workbook::from_model(model).unwrap();
        let target = |a1: &str| json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": a1}});
        let paint = |destination: &str, source: &str| {
            json!({
                "op": "applyFormat", "target": target(destination), "source": target(source),
            })
        };
        let request = |steps: Vec<Value>| -> EditRequest {
            serde_json::from_value(json!({"expectVersion": workbook.version(), "steps": steps}))
                .unwrap()
        };
        let boundary = request(vec![paint("B1:B100000", "A1")]);
        let preview = workbook.validate_edits(&boundary).unwrap().unwrap();
        assert!(!preview.would_apply);

        let excessive = request(vec![paint("B1", "A1"), paint("C1", "A1:A100000")]);
        let refusal = workbook.validate_edits(&excessive).unwrap().unwrap_err();
        assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
        assert_eq!(refusal.failure.step_index, Some(1));
    }

    #[test]
    fn copied_steps_round_trip_with_the_existing_wire_tags() {
        let target = json!({"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2"}});
        let copy_from = json!({"sheetId": "sheet:1", "row": 0, "col": 0, "a1": "A1"});
        for mut wire in [
            json!({
                "op": "setCellInputs", "target": target, "inputs": [["=A1"]],
                "copyFrom": copy_from, "expect": {"cells": [[{"formula": null}]]}
            }),
            json!({
                "op": "setFormulas", "target": target, "formulas": [["A1"]],
                "copyFrom": copy_from
            }),
        ] {
            let step: EditStep = serde_json::from_value(wire.clone()).unwrap();
            assert!(step.operation.copy_from().is_some());
            assert_eq!(step.operation.target().sheet_id, "sheet:0");
            assert_eq!(serde_json::to_value(&step).unwrap(), wire);
            wire.as_object_mut().unwrap().remove("expect");
            assert_eq!(serde_json::to_value(&step.operation).unwrap(), wire);
        }
        let unsupported = json!({
            "op": "setCellValues", "target": target, "values": [[{"kind": "empty"}]],
            "copyFrom": copy_from
        });
        let error = serde_json::from_value::<EditStep>(unsupported).unwrap_err();
        assert!(error.to_string().contains("unknown field `copyFrom`"));
    }

    #[test]
    fn copied_steps_shift_by_one_offset_and_keep_carried_formula_text() {
        let mut model = xlsx_model::Workbook::default();
        model
            .sheets
            .extend([Sheet::new("Data"), Sheet::new("Other")]);
        let mut workbook = Workbook::from_model(model).unwrap();
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [
                {
                    "op": "setFormulas",
                    "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "B2:C2"}},
                    "formulas": [["A3+$A$1+A$1+$A3", "Other!A1&\"a\u{1}b\""]],
                    "copyFrom": {"sheetId": "sheet:1", "row": 0, "col": 0, "a1": "A1"}
                },
                {
                    "op": "setCellInputs",
                    "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1:B1"}},
                    "inputs": [["=A1", "'=A1"]],
                    "copyFrom": {"sheetId": "sheet:0", "row": 1, "col": 1, "a1": "B2"}
                }
            ]
        }))
        .unwrap();
        let outcome = workbook.apply_edits(&request).unwrap().unwrap();
        assert!(outcome.applied);
        let sheet = workbook.sheet(SheetId(0)).unwrap();
        for (row, col, expected) in [
            (0, 0, "#REF!"),
            (1, 1, "B4+$A$1+B$1+$A4"),
            (1, 2, "Other!B2&\"a\u{1}b\""),
        ] {
            let cell = sheet.cell(CellRef::new(row, col)).unwrap();
            assert_eq!(cell.formula.as_deref(), Some(expected));
        }
        let text = sheet.cell(CellRef::new(0, 1)).unwrap();
        assert_eq!(text.formula, None);
        assert_eq!(
            text.value,
            CellValue::Text {
                value: "=A1".into()
            }
        );
    }

    #[test]
    fn a_table_free_batch_skips_the_header_write_comparison() {
        let mut model = xlsx_model::Workbook::default();
        model.sheets.push(Sheet::new("Sheet1"));
        let mut workbook = Workbook::from_model(model).unwrap();
        let sheet = SheetId(0);
        workbook
            .edit_cell(
                sheet,
                CellRef::new(0, 0),
                "old",
                CalculationOptions::default(),
            )
            .unwrap();
        workbook
            .edit_cell(
                sheet,
                CellRef::new(0, 1),
                "=1+1",
                CalculationOptions::default(),
            )
            .unwrap();

        let before = CELL_WRITE_CHECKS.get();
        let applied = workbook
            .apply_edits(&EditRequest {
                expect_version: workbook.version(),
                source: Default::default(),
                history: Default::default(),
                calculation: Default::default(),
                steps: vec![EditStep::new(EditOperation::SetCellValues {
                    target: RangeTarget {
                        sheet_id: "sheet:0".into(),
                        range: RangeAddress::A1 { a1: "A1:B1".into() },
                    },
                    values: vec![vec![CellValue::Number { value: 3.0 }; 2]],
                })],
            })
            .unwrap()
            .unwrap();
        assert_eq!(applied.receipts[0].changed_cells.len(), 2);
        assert_eq!(CELL_WRITE_CHECKS.get(), before);
    }
}
