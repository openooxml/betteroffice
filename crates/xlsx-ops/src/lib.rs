//! invertible op log: undo/redo, provenance-tagged proposals, and address
//! remapping. applying an op returns its inverse, so history is replay.

mod add_table;
mod apply;
mod conditional_formats;
mod data_validations;
mod formatting;
mod input;
mod op;
mod proposals;
mod remap;
mod table_header;
mod undo;

#[doc(hidden)]
pub use apply::InPlaceBatch;
#[doc(hidden)]
pub use apply::validate_defined_name_formula_in;
pub use apply::{
    InvertedOp, OpError, apply, apply_in_place, apply_ops, ensure_op_available,
    filter_database_formula, remap_ref, validate_auto_filter_range, validate_conditional_format,
    validate_defined_name, validate_defined_name_formula,
};
pub use conditional_formats::{
    ensure_conditional_formats_allow_edit, ensure_conditional_formats_allow_move,
};
pub use data_validations::MAX_DATA_VALIDATION_EDITS;
#[doc(hidden)]
pub use data_validations::{
    authored_data_validation, check_data_validation, data_validation_op, data_validation_range,
    taken_over,
};
pub use formatting::{
    BorderLineStyle, BorderPatch, BorderPreset, CapturedFormat, HorizontalAlignment, KeptFacets,
    NumberFormatMutation, PreservedCellFormat, StylePatch, StyleProperty, TextWrapping,
    VerticalAlignment,
};
#[doc(hidden)]
pub use input::date_input;
pub use input::{
    ParsedInput, cell_state_for_input, cell_state_for_input_no_eval, cell_state_from_parsed,
    is_formula_source, parse_input, parse_input_with_context, parse_input_with_separators,
};
#[cfg(any(test, feature = "fuzzing"))]
pub use op::OracleOp;
pub use op::{CellState, Op, Provenance, Transaction};
pub use proposals::{Proposal, ProposalGhost, ProposalSet, ProposedEdit};
#[doc(hidden)]
pub use remap::refused_row_edits;
pub use remap::{ProposalSheets, insertion_keeps_chart_anchor_on_grid, remap_proposal_formula};
#[doc(hidden)]
pub use table_header::{
    normalize_table_header, references_table_column, table_header_at, table_header_write_at,
};
pub use undo::UndoStack;
