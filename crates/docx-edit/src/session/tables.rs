use serde_json::Value;

use super::args::{edit_ctx, loc_index, parse_any_object, text_receipt_json, writable_story};
use super::{EditSessionCore, EngineError, EngineResult};
use crate::page_numbers::FormulaUpdate;
use crate::{
    CellLoc, EditCtx, EditingDoc, LaidOutTable, Position, RowFormat, TableLocator, TableRange,
};

/// `None` while the layout is not of the current document, and the JSON `null` for a table
/// the layout does not hold.
fn laid_out_json<T: serde::Serialize>(
    read: Result<LaidOutTable<T>, String>,
) -> EngineResult<Option<String>> {
    let known = match read.map_err(EngineError::message)? {
        LaidOutTable::Pending => return Ok(None),
        LaidOutTable::Unknown => None,
        LaidOutTable::Known(value) => Some(value),
    };
    serde_json::to_string(&known)
        .map(Some)
        .map_err(EngineError::message)
}

impl EditSessionCore {
    #[allow(clippy::too_many_arguments)]
    pub fn insert_table(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        rows: u32,
        columns: u32,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .insert_table(&ctx, Position::new(story, index), rows, columns)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn insert_table_fragment(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        fragment_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        self.on_stack(|| {
            writable_story(self.engine.doc(), story)?;
            let index = loc_index(self.engine.doc(), story, para_id, offset)?;
            let ctx = edit_ctx(author_name, author_date)?;
            let fragment: Value =
                serde_json::from_str(fragment_json).map_err(EngineError::message)?;
            let receipt = self
                .engine
                .doc()
                .insert_table_fragment(&ctx, Position::new(story, index), &fragment)
                .map_err(EngineError::message)?;
            serde_json::to_string(&receipt).map_err(EngineError::message)
        })
    }

    pub fn validate_table_fragment(&self, fragment_json: &str) -> EngineResult<()> {
        let fragment: Value = serde_json::from_str(fragment_json).map_err(EngineError::message)?;
        EditingDoc::validate_table_fragment(&fragment).map_err(EngineError::message)
    }

    pub fn insert_row(
        &self,
        at_json: &str,
        after: bool,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        let at: CellLoc = serde_json::from_str(at_json).map_err(EngineError::message)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .insert_row(&ctx, &at, after)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn insert_column(&self, at_json: &str, after: bool) -> EngineResult<String> {
        let at: CellLoc = serde_json::from_str(at_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .insert_column(&EditCtx::local("", ""), &at, after)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn delete_row(
        &self,
        range_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .delete_row(&ctx, &range)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn delete_column(&self, range_json: &str) -> EngineResult<String> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .delete_column(&EditCtx::local("", ""), &range)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn delete_table(
        &self,
        table_json: &str,
        author_name: Option<String>,
        author_date: Option<String>,
    ) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let ctx = edit_ctx(author_name, author_date)?;
        let receipt = self
            .engine
            .doc()
            .delete_table(&ctx, &table)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn merge_cells(&self, range_json: &str) -> EngineResult<String> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .merge_cells(&EditCtx::local("", ""), &range)
            .map_err(EngineError::from)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn split_cell(
        &self,
        at_json: &str,
        rows: Option<u32>,
        columns: Option<u32>,
    ) -> EngineResult<String> {
        let at: CellLoc = serde_json::from_str(at_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .split_cell_grid(&EditCtx::local("", ""), &at, rows, columns)
            .map_err(EngineError::from)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_cell_shading(
        &self,
        range_json: &str,
        color: Option<String>,
    ) -> EngineResult<String> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .set_cell_shading(&EditCtx::local("", ""), &range, color.as_deref())
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_cell_text_format(&self, range_json: &str, patch_json: &str) -> EngineResult<String> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        let patch = parse_any_object(patch_json, "cell format patch")?;
        let receipt = self
            .engine
            .doc()
            .set_cell_text_format(&EditCtx::local("", ""), &range, &patch)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn style_no_wrap(&self, at_json: &str) -> EngineResult<bool> {
        let at: CellLoc = serde_json::from_str(at_json).map_err(EngineError::message)?;
        self.engine
            .doc()
            .style_no_wrap(&at)
            .map_err(EngineError::message)
    }

    pub fn set_cell_borders(&self, range_json: &str, borders_json: &str) -> EngineResult<String> {
        let range: TableRange = serde_json::from_str(range_json).map_err(EngineError::message)?;
        let borders = parse_any_object(borders_json, "cell borders")?;
        let receipt = self
            .engine
            .doc()
            .set_cell_borders(&EditCtx::local("", ""), &range, &borders)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_column_width(&self, at_json: &str, width_twips: f64) -> EngineResult<String> {
        let at: CellLoc = serde_json::from_str(at_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .set_column_width(&EditCtx::local("", ""), &at, width_twips)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_row_height(
        &self,
        at_json: &str,
        height_twips: f64,
        rule: &str,
    ) -> EngineResult<String> {
        let at: CellLoc = serde_json::from_str(at_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .set_row_height(&EditCtx::local("", ""), &at, height_twips, rule)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn table_has_header_row(&self, table_json: &str) -> EngineResult<bool> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        self.engine
            .doc()
            .table_has_header_row(&table)
            .map_err(EngineError::message)
    }

    pub fn table_rows_sharing_ranges(&self, table_json: &str) -> EngineResult<Vec<u32>> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        self.engine
            .doc()
            .table_rows_sharing_ranges(&table)
            .map_err(EngineError::message)
    }

    pub fn reorder_rows(&self, table_json: &str, order: &[u32]) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .reorder_rows(&EditCtx::local("", ""), &table, order)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_column_widths(&self, table_json: &str, widths_json: &str) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let widths: Vec<f64> = serde_json::from_str(widths_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .set_column_widths(&EditCtx::local("", ""), &table, &widths)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn shown_column_widths(&self, table_json: &str) -> EngineResult<Option<String>> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        laid_out_json(self.engine.shown_column_widths(&table))
    }

    pub fn equal_row_heights(
        &self,
        table_json: &str,
        first_row: u32,
        last_row: u32,
    ) -> EngineResult<Option<String>> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        laid_out_json(self.engine.equal_row_heights(&table, first_row, last_row))
    }

    pub fn style_cant_split(
        &self,
        table_json: &str,
        first_row: u32,
        last_row: u32,
    ) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let rows = self
            .engine
            .doc()
            .style_cant_split(&table, first_row, last_row)
            .map_err(EngineError::message)?;
        serde_json::to_string(&rows).map_err(EngineError::message)
    }

    pub fn set_row_formats(&self, table_json: &str, formats_json: &str) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let formats: Vec<(u32, u32, RowFormat)> =
            serde_json::from_str(formats_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .set_row_formats(&EditCtx::local("", ""), &table, &formats)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_table_header_rows(&self, table_json: &str, count: f64) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        if count.fract() != 0.0 || !(0.0..=f64::from(u32::MAX)).contains(&count) {
            return Err(EngineError::message(format!(
                "{count} is not a number of rows"
            )));
        }
        let receipt = self
            .engine
            .doc()
            .set_table_header_rows(&EditCtx::local("", ""), &table, count as u32)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn insert_formula(
        &self,
        story: &str,
        para_id: &str,
        offset: u32,
        instruction: &str,
        result: &str,
    ) -> EngineResult<String> {
        writable_story(self.engine.doc(), story)?;
        let index = loc_index(self.engine.doc(), story, para_id, offset)?;
        let receipt = self
            .engine
            .doc()
            .insert_formula(
                &EditCtx::local("", ""),
                Position::new(story, index),
                instruction,
                result,
            )
            .map_err(EngineError::message)?;
        Ok(text_receipt_json(receipt))
    }

    pub fn update_formulas(&self, updates_json: &str) -> EngineResult<u32> {
        #[derive(serde::Deserialize)]
        #[serde(rename_all = "camelCase")]
        struct Update {
            story: String,
            para_id: String,
            offset: u32,
            instruction: String,
            result: String,
        }
        let doc = self.engine.doc();
        let updates: Vec<Update> =
            serde_json::from_str(updates_json).map_err(EngineError::message)?;
        let updates = updates
            .into_iter()
            .map(|update| {
                writable_story(doc, &update.story)?;
                let index = loc_index(doc, &update.story, &update.para_id, update.offset)?;
                Ok(FormulaUpdate {
                    at: Position::new(update.story, index),
                    instruction: update.instruction,
                    result: update.result,
                })
            })
            .collect::<EngineResult<Vec<_>>>()?;
        let count = doc
            .update_formulas(&updates)
            .map_err(EngineError::message)?;
        Ok(count as u32)
    }

    pub fn set_table_width(&self, table_json: &str, width_twips: f64) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let receipt = self
            .engine
            .doc()
            .set_table_width(&EditCtx::local("", ""), &table, width_twips)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn fitted_column_widths(&self, table_json: &str) -> EngineResult<Option<Vec<f64>>> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let _fonts = self.fonts.enter();
        let widths = self
            .engine
            .fitted_column_widths(&table)
            .map_err(EngineError::message)?;
        *self.fitted_table.borrow_mut() = match widths.as_deref() {
            None | Some([]) => None,
            Some(_) => {
                let story = self.table_story(&table)?;
                Some((table, story))
            }
        };
        Ok(widths)
    }

    fn table_story(&self, table: &TableLocator) -> EngineResult<Option<String>> {
        self.engine
            .doc()
            .first_cell_story(table)
            .map_err(EngineError::message)
    }

    pub fn fit_table_columns(&self, table_json: &str, widths: &[f64]) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        if let Some((read, story)) = self.fitted_table.take()
            && read == table
            && story != self.table_story(&table)?
        {
            return Err(EngineError::message(
                "another table took this place since its fitted widths were read",
            ));
        }
        let receipt = self
            .engine
            .doc()
            .fit_table_columns(&EditCtx::local("", ""), &table, widths)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }

    pub fn set_table_properties(&self, table_json: &str, patch_json: &str) -> EngineResult<String> {
        let table: TableLocator = serde_json::from_str(table_json).map_err(EngineError::message)?;
        let patch = parse_any_object(patch_json, "table properties patch")?;
        let receipt = self
            .engine
            .doc()
            .set_table_properties(&EditCtx::local("", ""), &table, &patch)
            .map_err(EngineError::message)?;
        serde_json::to_string(&receipt).map_err(EngineError::message)
    }
}
