use betteroffice_xlsx::SheetEntry;
use serde::{Deserialize, Serialize};

use super::XlsxAgentWorkbook;
use crate::Result;
use crate::reading::{bounded, next_offset};

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Overview {
    pub format: String,
    pub version: String,
    pub sheets: usize,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct ListOptions {
    /// A sheet, by its ID or name.
    pub story: Option<String>,
    pub offset: usize,
    pub limit: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetList {
    pub version: String,
    pub items: Vec<SheetEntry>,
    pub total: usize,
    pub next_offset: Option<usize>,
}

impl XlsxAgentWorkbook {
    pub fn overview(&self) -> Overview {
        Overview {
            format: "xlsx".to_owned(),
            version: self.workbook.version().to_string(),
            sheets: self.workbook.model().sheets.len(),
        }
    }

    /// The sheets as the workbook shows them. [`Self::outline`] says what they hold.
    pub fn list(&self, options: &ListOptions) -> Result<SheetList> {
        let limit = bounded(options.limit, 30, 100, "limit")?;
        let catalog = self.catalog();
        let asked = options.story.as_deref().map(|name| catalog.resolve(name));
        let asked = asked.transpose()?.map(|(sheet, _)| sheet.0 as usize);
        let mut sheets = self.entries()?;
        for (entry, (_, id)) in sheets.iter_mut().zip(&catalog.entries) {
            entry.sheet_id.clone_from(id);
        }
        if let Some(asked) = asked {
            sheets = vec![sheets.swap_remove(asked)];
        }
        let total = sheets.len();
        Ok(SheetList {
            version: self.workbook.version().to_string(),
            items: sheets
                .into_iter()
                .skip(options.offset)
                .take(limit)
                .collect(),
            total,
            next_offset: next_offset(options.offset, limit, total),
        })
    }
}
