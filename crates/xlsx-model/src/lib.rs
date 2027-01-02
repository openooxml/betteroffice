//! workbook model: address types, cell values, and the cell-access trait the
//! calc engine reads through. pure data — no io, no xml, no dom.

pub mod addr;
pub mod chart;
pub mod data_validation;
pub mod date;
mod fmath;
mod model_text;
pub mod numfmt;
#[doc(hidden)]
pub mod old_text;
#[cfg(test)]
mod old_text_beside_serde;
#[cfg(test)]
mod old_text_tests;
#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub mod open_timing;
pub mod progress;
pub mod rich_text;
pub mod sheet_qualifier;
#[doc(hidden)]
pub mod sort;
pub mod styles;
pub mod table_style;
mod table_style_presets;
pub mod value;
pub mod workbook;

#[cfg(feature = "test-counters")]
#[doc(hidden)]
#[macro_export]
macro_rules! open_timing {
    ($($tokens:tt)*) => { $($tokens)* };
}

#[cfg(not(feature = "test-counters"))]
#[doc(hidden)]
#[macro_export]
macro_rules! open_timing {
    ($($tokens:tt)*) => {};
}

pub use addr::{CellRange, CellRef, ColId, MAX_COLS, MAX_ROWS, RowId, SheetId};
pub use chart::{
    AnchorCell, AnchorEditAs, AnchorExtent, AnchorPos, BoxPlot, BoxPlotSeries, ChartAnchor,
    ChartEdit, ChartMetadata, ChartRef, ChartRefKind, ChartSeriesInfo, ChartSeriesName,
    PictureContent, PictureCrop, PictureHandle, PictureTurn, SheetChart, SheetControl,
    SheetPicture,
};
pub use data_validation::{
    DataValidationEdit, DataValidationErrorStyle, DataValidationOperator, DataValidationRule,
    DataValidationType,
};
pub use date::DateSystem;
pub use rich_text::{RichRun, RunBaseline, RunStyle, RunUnderline};
pub use styles::{
    Alignment, Border, BorderEdge, BorderStyle, CellFormat, Color, DifferentialFormat, Fill, Font,
    FormatCode, HAlign, NumFmtTableFull, NumberFormat, PatternType, PoolMarks, Protection,
    Stylesheet, Theme, VAlign, Xf,
};
pub use value::{CellValue, ErrorValue};
#[doc(hidden)]
pub use workbook::FILTER_CRITERIA;
pub use workbook::{
    AutoFilter, Cell, CellProvider, ColStyle, ConditionalFormatRule, ConditionalFormatting,
    CreatedTable, DefinedName, FreezePane, Hyperlink, MAX_SPILL_CELLS, Sheet, SheetFormat,
    SparseCells, Table, TableStyleElement, TableStyleElementType, Workbook,
};
