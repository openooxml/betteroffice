use betteroffice_fonts::FontNeed;
use xlsx_model::SheetId;

use crate::Workbook;

impl Workbook {
    /// Every family the workbook's cells, rich-text runs and styles reference,
    /// with the scripts of the text set in each, so a host can register faces
    /// before rendering.
    pub fn fonts_used(&self) -> Vec<FontNeed> {
        let model = self.model();
        let styles = &model.styles;
        let default_family = styles
            .fonts
            .first()
            .and_then(|font| font.name.as_deref())
            .unwrap_or("Calibri");
        let mut entries: Vec<(String, Vec<String>)> = styles
            .fonts
            .iter()
            .filter_map(|font| font.name.clone())
            .map(|family| (family, Vec::new()))
            .collect();
        entries.push((default_family.to_owned(), Vec::new()));
        let scripts = |text: &str| ooxml_text::paragraph_scripts_with_han_fallback([text], false);
        for (index, sheet) in model.sheets.iter().enumerate() {
            let id = SheetId(index as u32);
            for (at, cell) in sheet.iter_cells() {
                let family = cell
                    .style
                    .and_then(|style| styles.font_for(style))
                    .and_then(|font| font.name.as_deref())
                    .unwrap_or(default_family);
                let text = match &cell.value {
                    xlsx_model::CellValue::Text { value } => Some(value.as_str()),
                    _ => None,
                };
                entries.push((family.to_owned(), text.map(scripts).unwrap_or_default()));
                let Some(text) = text else { continue };
                for run in self.cell_text_runs(id, at).unwrap_or_default() {
                    let Some(name) = run.style.name.as_deref() else {
                        continue;
                    };
                    let part = text.get(run.start as usize..run.end as usize);
                    entries.push((name.to_owned(), part.map(scripts).unwrap_or_default()));
                }
            }
        }
        FontNeed::merge(entries)
    }
}
