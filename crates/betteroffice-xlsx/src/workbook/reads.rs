use std::ops::Range;

use serde::{Deserialize, Serialize};
use xlsx_calc::{ColumnRange, RowRange};
use xlsx_model::Stylesheet;
use xlsx_parse::{DefinedFunctionNames, display_formula};

use super::batch::MAX_REQUEST_BYTES;
use super::target::MAX_READ_CELLS;
use crate::{
    CellEdit, CellRange, CellRef, DataValidationRule, DifferentialFormat, Error, Result, Sheet,
    SheetId, SheetInfo, Viewport, Workbook,
};

/// Sheet metadata shared by binding payloads.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetInfoWire {
    sheet_ids: Vec<String>,
    sheet_names: Vec<String>,
    active_sheet: u32,
    content_width: f32,
    content_height: f32,
    frozen_rows: u32,
    frozen_cols: u32,
    initial_scroll_x: f32,
    initial_scroll_y: f32,
    auto_filter: Option<String>,
}

impl SheetInfoWire {
    /// Combines typed sheet metadata with its auto-filter.
    pub fn new(info: SheetInfo, auto_filter: Option<String>) -> Self {
        Self {
            sheet_ids: info.sheet_ids,
            sheet_names: info.sheet_names,
            active_sheet: info.active_sheet.0,
            content_width: info.content_width,
            content_height: info.content_height,
            frozen_rows: info.frozen_rows,
            frozen_cols: info.frozen_cols,
            initial_scroll_x: info.initial_scroll_x,
            initial_scroll_y: info.initial_scroll_y,
            auto_filter,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct CellEditWire {
    a1: String,
    input: String,
    is_formula: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    is_array_formula: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    is_picture: Option<bool>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct TextSearchMatchWire {
    sheet: u32,
    sheet_id: String,
    sheet_name: String,
    row: u32,
    col: u32,
    a1: String,
    text: String,
}

fn read_json(value: &impl Serialize) -> Result<String> {
    serde_json::to_string(value).map_err(|error| Error::InvalidOperation(error.to_string()))
}

/// Longest `columns` or `rows` span a layout read parses; a valid A1 span is far shorter.
const MAX_SPAN_BYTES: usize = 32;

#[derive(Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SheetLayoutRequest {
    columns: Option<String>,
    rows: Option<String>,
}

#[derive(Debug, PartialEq, Serialize)]
struct SheetLayout {
    ok: bool,
    columns: Vec<ColumnLayout>,
    rows: Vec<RowLayout>,
}

#[derive(Debug, PartialEq, Serialize)]
struct ColumnLayout {
    index: u32,
    width: f64,
    hidden: bool,
}

#[derive(Debug, PartialEq, Serialize)]
struct RowLayout {
    index: u32,
    height: f64,
    hidden: bool,
}

impl SheetLayout {
    const REFUSED: Self = Self {
        ok: false,
        columns: Vec::new(),
        rows: Vec::new(),
    };

    fn read(sheet: &Sheet, styles: &Stylesheet, request: &SheetLayoutRequest) -> Self {
        let column_span = |source: &str| ColumnRange::parse_a1(source).map(|r| (r.start, r.end));
        let row_span = |source: &str| RowRange::parse_a1(source).map(|r| (r.start, r.end));
        let (Some(columns), Some(rows)) = (
            layout_span(request.columns.as_deref(), column_span),
            layout_span(request.rows.as_deref(), row_span),
        ) else {
            return Self::REFUSED;
        };
        if u64::from(columns.end - columns.start) + u64::from(rows.end - rows.start)
            > MAX_READ_CELLS
        {
            return Self::REFUSED;
        }
        let default_width = xlsx_render::default_col_width(sheet, styles);
        let default_height = xlsx_render::declared_row_height(sheet);
        Self {
            ok: true,
            columns: columns
                .map(|index| {
                    let hidden = sheet.col_hidden(index);
                    let preserved = sheet.hidden_col_widths.get(&index).filter(|_| hidden);
                    let width = preserved
                        .into_iter()
                        .chain(sheet.col_widths.get(&index))
                        .copied()
                        .find(|width| width.is_finite() && *width > 0.0)
                        .unwrap_or(default_width);
                    ColumnLayout {
                        index,
                        width,
                        hidden,
                    }
                })
                .collect(),
            rows: rows
                .map(|index| {
                    let hidden = sheet.row_hidden(index);
                    let height = if hidden {
                        sheet
                            .hidden_row_heights
                            .get(&index)
                            .copied()
                            .filter(|height| height.is_finite() && *height > 0.0)
                            .unwrap_or(default_height)
                    } else {
                        sheet
                            .row_heights
                            .get(&index)
                            .copied()
                            .filter(|height| height.is_finite() && *height > 0.0)
                            .unwrap_or(default_height)
                    };
                    RowLayout {
                        index,
                        height,
                        hidden,
                    }
                })
                .collect(),
        }
    }
}

/// An omitted span reads no tracks; a single column or row reads as a span of one.
fn layout_span<E>(
    source: Option<&str>,
    parse: impl Fn(&str) -> std::result::Result<(u32, u32), E>,
) -> Option<Range<u32>> {
    let source = match source {
        None => return Some(0..0),
        Some(source) if source.len() > MAX_SPAN_BYTES => return None,
        Some(source) if source.contains(':') => source.to_owned(),
        Some(source) => format!("{source}:{source}"),
    };
    let (start, end) = parse(&source).ok()?;
    Some(start..end.checked_add(1)?)
}

/// Filters and pagination for [`Workbook::list_defined_names`].
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename = "Request", deny_unknown_fields)]
pub struct DefinedNamesRequest {
    /// Omitted selects all scopes; null selects workbook scope.
    #[serde(
        default,
        deserialize_with = "scope_filter",
        skip_serializing_if = "Option::is_none"
    )]
    pub scope: Option<Option<u32>>,
    /// Number of matching names to skip, defaulting to zero.
    pub offset: Option<usize>,
    /// Page size from 1 to 100, defaulting to 100.
    pub limit: Option<usize>,
}

fn scope_filter<'de, D: serde::Deserializer<'de>>(
    deserializer: D,
) -> std::result::Result<Option<Option<u32>>, D::Error> {
    Option::<u32>::deserialize(deserializer).map(Some)
}

/// One defined name in source order.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DefinedNameInfo {
    /// Whether the name is hidden.
    pub hidden: bool,
    /// Defined name spelling.
    pub name: String,
    /// Formula or reference without a leading equals sign.
    pub refers_to: String,
    /// Local sheet index, or null for workbook scope.
    pub scope: Option<u32>,
}

/// A page of defined names at the current document version.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DefinedNamesResult {
    /// Matching names in source order.
    pub items: Vec<DefinedNameInfo>,
    /// Offset of the next page, or null at the end.
    pub next_offset: Option<usize>,
    /// Total matching names before pagination.
    pub total: usize,
    /// Document version observed by this read.
    pub version: String,
    /// Set while the whole table is over the engine's size bound, which
    /// collaborators can reach together. Adding to it is refused, deleting always
    /// works, and it still saves, but such a file reopens only in other
    /// applications until the table is back under the bound.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub over_limit: bool,
}

/// A data validation rule and the cells it covers. Relative references in its
/// formulas are read from the top left corner of the rectangle around `ranges`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DataValidationInfo {
    /// The covered ranges in A1 notation.
    pub ranges: Vec<String>,
    /// The rule, as `addDataValidation` takes it.
    pub rule: DataValidationRule,
    /// Whether the file keeps the rule in its extension list, as Excel does
    /// for a rule that refers to another sheet.
    pub extension: bool,
}

/// One conditional-format rule and its sheet range.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ConditionalFormatInfo {
    /// Source differential-format index, when present.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dxf_id: Option<u32>,
    /// Whether the rule type supports editing.
    pub editable: bool,
    /// Supported differential formatting properties.
    pub format: DifferentialFormat,
    /// Rule formulas in source order.
    pub formulas: Vec<String>,
    /// Rule identifier.
    pub id: String,
    /// Comparison operator, when present.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub operator: Option<String>,
    /// Rule evaluation priority.
    pub priority: u32,
    /// Source range or space-separated ranges in A1 notation.
    pub range: String,
    /// Conditional-format rule type.
    #[serde(rename = "type")]
    pub rule_type: String,
}

/// Limits reached by the last recalculation.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CalculationStatus {
    /// Limited cells formatted relative to the active sheet.
    pub limited_cells: Vec<String>,
    /// Whether recalculation exhausted its shared budget, omitted when false.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub budget_exhausted: bool,
    /// Formula cells the engine could not compute, at most 10,000.
    pub unevaluated_cells: Vec<UnevaluatedStatus>,
}

/// A formula cell the engine could not compute. Iterative cycle members
/// and uncomputable functions keep Excel's saved value or blank.
/// Other gaps may show an engine result when the file saved none.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct UnevaluatedStatus {
    /// The cell formatted relative to the active sheet.
    pub address: String,
    /// The uncomputable and unknown functions involved, sorted; empty when
    /// only gaps of the engine were.
    pub functions: Vec<String>,
}

pub(super) fn sheet_auto_filter(sheet: &Sheet) -> Option<String> {
    sheet
        .auto_filter
        .as_ref()
        .map(|filter| filter.range.to_a1())
}

impl Workbook {
    /// Serializes metadata for the active sheet, including its auto-filter.
    pub fn sheet_info_json(&self) -> Result<String> {
        self.sheet_info_wire_json(self.sheet_info()?)
    }

    /// Serializes metadata for a sheet without changing the active sheet.
    pub fn sheet_info_for_json(&self, sheet: SheetId) -> Result<String> {
        self.sheet_info_wire_json(self.sheet_info_for(sheet)?)
    }

    fn sheet_info_wire_json(&self, info: SheetInfo) -> Result<String> {
        let auto_filter = self.auto_filter(info.active_sheet)?;
        read_json(&SheetInfoWire::new(info, auto_filter))
    }

    /// Serializes editable cell input with array-formula membership.
    pub fn cell_json(&self, sheet: SheetId, cell: CellRef) -> Result<String> {
        let cell = self.cell(sheet, cell)?;
        let pictures = self.pictures_among(sheet, std::iter::once(&cell));
        read_json(&self.cell_edit_wire(sheet, cell, &pictures)?)
    }

    /// The cells of `sheet` that hold a picture, none unless one of `cells` shows an error: no other
    /// cell can hold one, and to look for them reads the drawings of the sheet.
    fn pictures_among<'a>(
        &self,
        sheet: SheetId,
        mut cells: impl Iterator<Item = &'a CellEdit>,
    ) -> Vec<CellRef> {
        match cells.any(|cell| !cell.is_formula && cell.input.starts_with('#')) {
            true => self.picture_cells(sheet),
            false => Vec::new(),
        }
    }

    fn cell_edit_wire(
        &self,
        sheet: SheetId,
        cell: CellEdit,
        pictures: &[CellRef],
    ) -> Result<CellEditWire> {
        Ok(CellEditWire {
            a1: cell.cell.to_a1(),
            is_array_formula: self.is_array_formula(sheet, cell.cell)?.then_some(true),
            is_picture: pictures.contains(&cell.cell).then_some(true),
            input: cell.input,
            is_formula: cell.is_formula,
        })
    }

    /// Serializes row-major editable cell inputs as a JSON array.
    pub fn range_cells_json(&self, sheet: SheetId, range: CellRange) -> Result<String> {
        self.range_cells_json_with_separators(sheet, range, None)
    }

    #[doc(hidden)]
    pub fn range_cells_json_with_separators(
        &self,
        sheet: SheetId,
        range: CellRange,
        conventions: Option<&crate::FormatConventions>,
    ) -> Result<String> {
        let cells = self.range_cells_with_separators(sheet, range, conventions)?;
        let mut pictures = self.pictures_among(sheet, cells.iter().flatten());
        pictures.retain(|at| range.contains(*at));
        let cells = cells
            .into_iter()
            .map(|row| {
                row.into_iter()
                    .map(|cell| self.cell_edit_wire(sheet, cell, &pictures))
                    .collect::<Result<Vec<_>>>()
            })
            .collect::<Result<Vec<_>>>()?;
        read_json(&cells)
    }

    /// Serializes formatted-text matches with sheet identities.
    pub fn search_text_json(
        &self,
        query: &str,
        case_sensitive: bool,
        limit: Option<u32>,
    ) -> Result<String> {
        let info = self.sheet_info()?;
        let matches = self
            .search_text(query, case_sensitive, limit.map(|limit| limit as usize))
            .into_iter()
            .map(|result| {
                let sheet = result.address.sheet.0;
                TextSearchMatchWire {
                    sheet,
                    sheet_id: info.sheet_ids[sheet as usize].clone(),
                    sheet_name: info.sheet_names[sheet as usize].clone(),
                    row: result.address.cell.row,
                    col: result.address.cell.col,
                    a1: result.address.cell.to_a1(),
                    text: result.text,
                }
            })
            .collect::<Vec<_>>();
        read_json(&matches)
    }

    /// Serializes uniform formatting properties for a selection.
    pub fn selection_formatting_json(&self, sheet: SheetId, range: CellRange) -> Result<String> {
        read_json(&self.selection_formatting(sheet, range)?)
    }

    /// Serializes overlapping merged ranges as a JSON array.
    pub fn merged_range_list_json(&self, sheet: SheetId, range: CellRange) -> Result<String> {
        read_json(&self.merged_ranges(sheet, range)?)
    }

    /// Serializes merged ranges visible in a JSON viewport as an array.
    pub fn visible_merged_ranges_json(&self, sheet: SheetId, viewport: &str) -> Result<String> {
        let viewport: Viewport = serde_json::from_str(viewport)
            .map_err(|error| Error::InvalidRequest(error.to_string()))?;
        read_json(&self.visible_merged_ranges(sheet, &viewport)?)
    }

    /// Serializes chart metadata for a sheet as a JSON array.
    pub fn charts_json(&self, sheet: SheetId) -> Result<String> {
        read_json(&self.charts(sheet)?)
    }

    /// Serializes limits reached by the last recalculation.
    pub fn calculation_status_json(&self) -> Result<String> {
        read_json(&self.calculation_status())
    }

    /// Returns the sheet's auto-filter range in A1 notation, or None when absent.
    pub fn auto_filter(&self, sheet: SheetId) -> Result<Option<String>> {
        self.sheet(sheet).map(sheet_auto_filter)
    }

    /// Returns whether the cell belongs to an array formula, including its anchor.
    pub fn is_array_formula(&self, sheet: SheetId, at: CellRef) -> Result<bool> {
        self.validate_cell(at)?;
        Ok(self
            .sheet(sheet)?
            .array_formulas()
            .any(|(_, range)| range.contains(at)))
    }

    /// Lists defined names in source order with optional scope and pagination.
    pub fn list_defined_names(&self, request: &DefinedNamesRequest) -> Result<DefinedNamesResult> {
        let offset = request.offset.unwrap_or(0);
        let limit = request.limit.unwrap_or(100);
        if !(1..=100).contains(&limit) {
            return Err(Error::InvalidOperation(
                "limit must be between 1 and 100".into(),
            ));
        }
        if let Some(Some(scope)) = request.scope
            && self.model().sheet(SheetId(scope)).is_none()
        {
            return Err(Error::InvalidOperation(
                "scope sheet is out of range".into(),
            ));
        }
        let names = self.model().defined_names.iter().filter(|name| {
            request
                .scope
                .is_none_or(|scope| scope == name.local_sheet.map(|sheet| sheet.0))
        });
        let total = names.clone().count();
        let defined = DefinedFunctionNames::for_locale(&self.model().defined_names, None);
        let items = names
            .skip(offset)
            .take(limit)
            .map(|name| DefinedNameInfo {
                hidden: name.hidden,
                name: name.name.clone(),
                refers_to: display_formula(&name.formula, defined.visible_from(name.local_sheet))
                    .into_owned(),
                scope: name.local_sheet.map(|sheet| sheet.0),
            })
            .collect::<Vec<_>>();
        let next = offset.saturating_add(items.len());
        Ok(DefinedNamesResult {
            items,
            next_offset: (next < total).then_some(next),
            total,
            version: self.version().to_string(),
            over_limit: xlsx_model::workbook::defined_names_bytes(&self.model().defined_names)
                > xlsx_model::workbook::MAX_DEFINED_NAME_BYTES,
        })
    }

    /// Lists defined names using the engine's JSON request and response shapes.
    pub fn list_defined_names_json(&self, request: &str) -> Result<String> {
        let request = serde_json::from_str(request)
            .map_err(|error| Error::InvalidOperation(error.to_string()))?;
        let result = self.list_defined_names(&request)?;
        crate::sorted_json::sorted_json(&result)
            .map_err(|error| Error::InvalidOperation(error.to_string()))
    }

    /// Lists conditional-format rules in group and rule order.
    pub fn conditional_formats(&self, sheet: SheetId) -> Result<Vec<ConditionalFormatInfo>> {
        let sheet_ref = self
            .model()
            .sheet(sheet)
            .ok_or_else(|| Error::InvalidOperation(format!("sheet {} not found", sheet.0)))?;
        let defined = DefinedFunctionNames::for_locale(&self.model().defined_names, None);
        let names = defined.visible_from(Some(sheet));
        Ok(sheet_ref
            .conditional_formats
            .iter()
            .flat_map(|group| {
                group.rules.iter().map(|rule| ConditionalFormatInfo {
                    dxf_id: rule.dxf_id,
                    editable: rule.editable(),
                    format: rule.format.clone(),
                    formulas: rule
                        .formulas
                        .iter()
                        .map(|formula| display_formula(formula, names).into_owned())
                        .collect(),
                    id: rule.id.clone(),
                    operator: rule.operator.clone(),
                    priority: rule.priority,
                    range: group.sqref.clone(),
                    rule_type: rule.rule_type.clone(),
                })
            })
            .collect())
    }

    /// Lists conditional-format rules using the engine's JSON response shape.
    pub fn conditional_formats_json(&self, sheet: SheetId) -> Result<String> {
        let items = self.conditional_formats(sheet)?;
        crate::sorted_json::sorted_json(&items)
            .map_err(|error| Error::InvalidOperation(error.to_string()))
    }

    /// Lists the data validations of a sheet, or those on `range`, as a save
    /// would write them.
    pub fn data_validations(
        &self,
        sheet: SheetId,
        range: Option<CellRange>,
    ) -> Result<Vec<DataValidationInfo>> {
        self.sheet(sheet)?;
        let index = sheet.0 as usize;
        let found = match &self.source_package {
            Some(package) => package.materialize()?.data_validations(
                self.model(),
                index,
                &self.preserved.origins,
                &self.preserved.axes,
            )?,
            None => xlsx_parse::new_workbook_data_validations(self.model(), index)?,
        };
        let defined = DefinedFunctionNames::for_locale(&self.model().defined_names, None);
        let names = defined.visible_from(Some(sheet));
        Ok(found
            .into_iter()
            .filter(|found| {
                range.is_none_or(|range| found.ranges.iter().any(|held| held.overlaps(&range)))
            })
            .map(|mut found| {
                for formula in found.rule.formulas_mut() {
                    *formula = display_formula(formula, names).into_owned();
                }
                DataValidationInfo {
                    ranges: found.ranges.iter().map(CellRange::to_a1).collect(),
                    rule: found.rule,
                    extension: found.extension,
                }
            })
            .collect())
    }

    /// Lists data validations, on an A1 `range` when one is given, using the
    /// engine's JSON response shape.
    pub fn data_validations_json(&self, sheet: SheetId, range: Option<&str>) -> Result<String> {
        let range = range
            .map(|range| {
                CellRange::parse_a1(range).map_err(|error| {
                    Error::InvalidRequest(format!("invalid range {range}: {error}"))
                })
            })
            .transpose()?;
        read_json(&self.data_validations(sheet, range)?)
    }

    /// Reads every column and row of the JSON request's `columns` and `rows` A1 spans, in the
    /// units `<col width>` and `<row ht>` take. A hidden track reports the size unhiding
    /// restores. An unknown sheet, an unparsable span, or more than 100,000 tracks reads
    /// `ok: false` with no tracks.
    pub fn read_sheet_layout_json(&self, sheet: SheetId, request: &str) -> Result<String> {
        if request.len() > MAX_REQUEST_BYTES {
            return read_json(&SheetLayout::REFUSED);
        }
        let request: SheetLayoutRequest = serde_json::from_str(request)
            .map_err(|error| Error::InvalidRequest(error.to_string()))?;
        let layout = match self.model().sheet(sheet) {
            Some(sheet) => SheetLayout::read(sheet, &self.model().styles, &request),
            None => SheetLayout::REFUSED,
        };
        read_json(&layout)
    }

    /// Returns the last recalculation's limited cells and budget status.
    pub fn calculation_status(&self) -> CalculationStatus {
        let calculation = self.last_calculation();
        CalculationStatus {
            limited_cells: calculation
                .limited_cells
                .iter()
                .map(|address| self.format_address(*address))
                .collect(),
            budget_exhausted: calculation.budget_exhausted,
            unevaluated_cells: calculation
                .unevaluated_cells
                .iter()
                .take(super::batch::MAX_DIAGNOSTIC_CELLS)
                .map(|cell| UnevaluatedStatus {
                    address: self.format_address(cell.address),
                    functions: cell.functions.clone(),
                })
                .collect(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_model::Workbook as WorkbookModel;
    use xlsx_ops::Op;

    const DEFAULT_WIDTH: f64 = 9.140625;

    fn sheet() -> Sheet {
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths.insert(1, 20.5);
        sheet.col_widths.insert(2, 0.0);
        sheet.hidden_col_widths.insert(2, 14.0);
        sheet.col_widths.insert(3, 0.0);
        sheet.row_heights.insert(1, 30.0);
        sheet.row_heights.insert(4, 0.0);
        sheet.hidden_row_heights.insert(4, 22.5);
        sheet.row_heights.insert(5, 0.0);
        sheet
    }

    fn read(sheet: &Sheet, columns: Option<&str>, rows: Option<&str>) -> SheetLayout {
        let request = SheetLayoutRequest {
            columns: columns.map(Into::into),
            rows: rows.map(Into::into),
        };
        SheetLayout::read(sheet, &Stylesheet::default(), &request)
    }

    fn column(index: u32, width: f64, hidden: bool) -> ColumnLayout {
        ColumnLayout {
            index,
            width,
            hidden,
        }
    }

    fn row(index: u32, height: f64, hidden: bool) -> RowLayout {
        RowLayout {
            index,
            height,
            hidden,
        }
    }

    #[test]
    fn columns_report_overrides_hidden_sizes_and_the_default() {
        let layout = read(&sheet(), Some("A:E"), None);
        assert!(layout.ok);
        assert_eq!(
            layout.columns,
            vec![
                column(0, DEFAULT_WIDTH, false),
                column(1, 20.5, false),
                column(2, 14.0, true),
                column(3, DEFAULT_WIDTH, true),
                column(4, DEFAULT_WIDTH, false),
            ]
        );
        assert!(layout.rows.is_empty());
    }

    #[test]
    fn rows_report_overrides_hidden_sizes_and_the_default() {
        let layout = read(&sheet(), None, Some("1:6"));
        assert!(layout.ok);
        assert!(layout.columns.is_empty());
        assert_eq!(
            layout.rows,
            vec![
                row(0, 15.0, false),
                row(1, 30.0, false),
                row(2, 15.0, false),
                row(3, 15.0, false),
                row(4, 22.5, true),
                row(5, 15.0, true),
            ]
        );
    }

    #[test]
    fn defaults_follow_the_sheet_format() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.format.default_col_width = Some(12.5);
        sheet.format.default_row_height_pt = Some(18.0);
        let layout = read(&sheet, Some("B"), Some("3"));
        assert_eq!(layout.columns, vec![column(1, 12.5, false)]);
        assert_eq!(layout.rows, vec![row(2, 18.0, false)]);
        sheet.format.default_col_width = None;
        sheet.format.base_col_width = Some(10);
        assert_eq!(
            read(&sheet, Some("B"), None).columns,
            vec![column(1, 2925.0 / 256.0, false)]
        );
    }

    #[test]
    fn spans_read_every_index_in_order() {
        let layout = read(&sheet(), Some("D:B"), Some("3:2"));
        assert!(layout.ok);
        let columns: Vec<_> = layout.columns.iter().map(|column| column.index).collect();
        let rows: Vec<_> = layout.rows.iter().map(|row| row.index).collect();
        assert_eq!(columns, [1, 2, 3]);
        assert_eq!(rows, [1, 2]);
    }

    #[test]
    fn unparsable_spans_read_nothing() {
        for (columns, rows) in [
            (Some("A1:B2"), None),
            (Some("1:2"), None),
            (Some(""), None),
            (None, Some("A:B")),
        ] {
            assert_eq!(read(&sheet(), columns, rows), SheetLayout::REFUSED);
        }
    }

    #[test]
    fn spans_longer_than_the_span_bound_read_nothing() {
        let span = format!("{}A:B", " ".repeat(30));
        assert_eq!(span.len(), MAX_SPAN_BYTES + 1);
        assert_eq!(read(&sheet(), Some(&span), None), SheetLayout::REFUSED);
        assert_eq!(read(&sheet(), None, Some(&span)), SheetLayout::REFUSED);
    }

    #[test]
    fn a_hidden_row_reports_the_height_unhiding_it_gives() {
        let mut model = WorkbookModel::default();
        let mut sheet = Sheet::new("Sheet1");
        sheet.format.default_row_height_pt = Some(18.0);
        model.sheets.push(sheet);
        let visibility = |hidden| Op::SetRowVisibility {
            sheet: SheetId(0),
            row: 2,
            hidden,
        };
        xlsx_ops::apply(&mut model, &visibility(true)).unwrap();
        let reported = read(&model.sheets[0], None, Some("3")).rows;
        assert_eq!(reported, vec![row(2, 18.0, true)]);
        xlsx_ops::apply(&mut model, &visibility(false)).unwrap();
        assert_eq!(
            read(&model.sheets[0], None, Some("3")).rows,
            vec![row(2, 18.0, false)]
        );
    }

    #[test]
    fn more_tracks_than_the_read_bound_read_nothing() {
        let layout = read(&sheet(), Some("A:XFD"), Some("1:83616"));
        assert!(layout.ok);
        assert_eq!(
            layout.columns.len() + layout.rows.len(),
            MAX_READ_CELLS as usize
        );
        assert_eq!(
            read(&sheet(), Some("A:XFD"), Some("1:83617")),
            SheetLayout::REFUSED
        );
        assert_eq!(
            read(&sheet(), None, Some("1:1048576")),
            SheetLayout::REFUSED
        );
    }

    #[test]
    fn the_json_read_refuses_an_unknown_sheet() {
        let mut model = WorkbookModel::default();
        model.sheets.push(sheet());
        let workbook = Workbook::from_model_collaborative(model, 73).unwrap();
        assert_eq!(
            workbook
                .read_sheet_layout_json(SheetId(1), r#"{"columns":"A"}"#)
                .unwrap(),
            r#"{"ok":false,"columns":[],"rows":[]}"#
        );
        assert_eq!(
            workbook
                .read_sheet_layout_json(SheetId(0), r#"{"columns":"B","rows":"2"}"#)
                .unwrap(),
            concat!(
                r#"{"ok":true,"columns":[{"index":1,"width":20.5,"hidden":false}],"#,
                r#""rows":[{"index":1,"height":30.0,"hidden":false}]}"#
            )
        );
        assert!(
            workbook
                .read_sheet_layout_json(SheetId(0), r#"{"cols":"B"}"#)
                .is_err()
        );
    }
}
