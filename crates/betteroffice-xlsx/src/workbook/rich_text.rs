use std::cell::OnceCell;
use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use ooxml_drawingml::SymbolFont;
use xlsx_model::numfmt::FormattedValue;
use xlsx_model::styles::DifferentialFormat;
use xlsx_model::{Cell, CellRange, CellRef, CellValue, ErrorValue, RichRun, SheetId};
use xlsx_render::{CellFormats, CellTextRuns};

use super::{SourceCell, Workbook};

#[cfg(test)]
thread_local! {
    static TEXT_RUN_LOOKUPS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

pub(crate) struct ExportText<'a> {
    workbook: &'a Workbook,
    fonts: OnceCell<HashMap<u32, SymbolFont>>,
    /// `None` when the source package cannot be read.
    has_runs: OnceCell<Option<bool>>,
    rich_texts: OnceCell<HashSet<String>>,
}

impl ExportText<'_> {
    pub(crate) fn symbol_text(
        &self,
        sheet: SheetId,
        at: CellRef,
        cell: &Cell,
        formatted: &FormattedValue,
    ) -> Option<String> {
        let CellValue::Text { value } = &cell.value else {
            return None;
        };
        let has_runs = || {
            *self.has_runs.get_or_init(|| {
                let source = self.workbook.source_package.as_ref();
                source.map_or(Some(false), |source| {
                    Some(source.materialize().ok()?.holds_text_runs())
                })
            })
        };
        let check_runs = cell.formula.is_none() && has_runs()?;
        let styles = &self.workbook.model.styles;
        let fonts = self.fonts.get_or_init(|| {
            styles
                .fonts
                .iter()
                .enumerate()
                .filter_map(|(id, font)| {
                    Some((id as u32, SymbolFont::named(font.name.as_deref()?)?))
                })
                .collect()
        });
        let face = if fonts.is_empty() {
            None
        } else {
            styles
                .xf(cell.style.unwrap_or(0))
                .and_then(|xf| fonts.get(&xf.font?).copied())
        };
        if (face.is_none() && !check_runs)
            || !formatted.layout.is_empty()
            || formatted.text != *value
        {
            return None;
        }
        if !check_runs
            || self.workbook.is_new_plain_text(sheet, at)
            || !self
                .workbook
                .source_text_may_be_rich(sheet, at, cell, &self.rich_texts)
        {
            return Some(face?.export_text(value)?.text);
        }
        let runs = self.workbook.matching_text_runs(sheet, at, true)?;
        let mut shown = String::new();
        let mut from = 0;
        for run in runs.iter().filter(|run| run.start < run.end) {
            let font = run.style.name.as_deref().map_or(face, SymbolFont::named);
            let (start, end) = (run.start as usize, run.end as usize);
            if let Some(symbol) = font.and_then(|font| font.export_text(&value[start..end])) {
                shown.push_str(&value[from..start]);
                shown.push_str(&symbol.text);
                from = end;
            }
        }
        if from == 0 {
            return None;
        }
        shown.push_str(&value[from..]);
        Some(shown)
    }
}

impl Workbook {
    pub(crate) fn export_text(&self) -> ExportText<'_> {
        ExportText {
            workbook: self,
            fonts: OnceCell::new(),
            has_runs: OnceCell::new(),
            rich_texts: OnceCell::new(),
        }
    }

    /// Whether [`Self::painted_text_runs`] can find runs in any cell: the
    /// session keeps source runs and the parsed source holds a string with
    /// runs. A display list built without it takes no runs lookup at all.
    pub(crate) fn paints_text_runs(&self) -> bool {
        !self.is_collaborative()
            && self.invalidated_text_sources.is_some()
            && self
                .source_package
                .as_ref()
                .and_then(|source| source.materialized())
                .is_some_and(|package| package.holds_text_runs())
    }

    /// `lookup` as a display list build's runs lookup, or none when
    /// [`Self::paints_text_runs`] says no cell has runs.
    pub(crate) fn text_runs_lookup<'l, 'r>(
        &self,
        lookup: &'l CellTextRuns<'r>,
    ) -> Option<&'l CellTextRuns<'r>> {
        self.paints_text_runs().then_some(lookup)
    }

    /// [`Self::cell_text_runs`] for painting: `None` while a deferred source
    /// package is unparsed, so building a display list never parses it.
    pub(crate) fn painted_text_runs(&self, sheet: SheetId, cell: CellRef) -> Option<&[RichRun]> {
        #[cfg(test)]
        TEXT_RUN_LOOKUPS.set(TEXT_RUN_LOOKUPS.get() + 1);
        self.source_package.as_ref()?.materialized()?;
        self.cell_text_runs(sheet, cell)
    }

    /// Leaves each cell of `formats` that has rich text runs only the fill of
    /// its conditional format, and returns how many lost a font color, bold or
    /// italic. How those combine with the runs' own is not settled, so such a
    /// cell keeps the font it is painted with.
    pub(crate) fn keep_rich_text_fonts(&self, sheet: SheetId, formats: &mut CellFormats) -> u32 {
        self.keep_fonts_under_runs(formats, &|at| self.painted_text_runs(sheet, at))
    }

    /// [`Self::keep_rich_text_fonts`] with the cells' runs found by `runs`.
    pub(crate) fn keep_fonts_under_runs(
        &self,
        formats: &mut CellFormats,
        runs: &CellTextRuns<'_>,
    ) -> u32 {
        if !self.paints_text_runs() {
            return 0;
        }
        let mut kept = 0;
        for (&(row, col), format) in formats.iter_mut() {
            let sets_font =
                format.font_color.is_some() || format.bold.is_some() || format.italic.is_some();
            if sets_font && runs(CellRef::new(row, col)).is_some_and(|runs| !runs.is_empty()) {
                *format = Arc::new(DifferentialFormat {
                    fill: format.fill.clone(),
                    ..DifferentialFormat::default()
                });
                kept += 1;
            }
        }
        kept
    }

    /// Source runs in UTF-8 bytes; unavailable while the content is written over, back once that is
    /// undone. No-op inputs retain runs. Collaborative sessions return `None`.
    pub fn cell_text_runs(&self, sheet: SheetId, cell: CellRef) -> Option<&[RichRun]> {
        self.matching_text_runs(sheet, cell, false)
    }

    fn matching_text_runs(
        &self,
        sheet: SheetId,
        cell: CellRef,
        include_rewritten: bool,
    ) -> Option<&[RichRun]> {
        if self.is_collaborative() {
            return None;
        }
        let invalidated = self.invalidated_text_sources.as_ref()?;
        let (source_sheet, source_cell) = self.text_source_cell(sheet, cell)?;
        if !include_rewritten
            && invalidated.contains(&(source_sheet, source_cell.row, source_cell.col))
        {
            return None;
        }
        let current = self.model.sheets.get(sheet.0 as usize)?.cell(cell)?;
        if current.formula.is_some() {
            return None;
        }
        let CellValue::Text { value } = &current.value else {
            return None;
        };
        let source = self.source_package.as_ref()?;
        if let Some(&index) = self
            .preserved
            .shared_string_cells
            .get(sheet.0 as usize)?
            .get(&(cell.row, cell.col))
        {
            if self.model.shared_strings.get(index)? != value {
                return None;
            }
            source.materialize().ok()?.shared_string_text_runs(index)
        } else {
            let package = source.materialize().ok()?;
            let original = package
                .source_cell_facts(source_sheet)?
                .rich_inline
                .get(&(source_cell.row, source_cell.col))?;
            if original != value {
                return None;
            }
            package.inline_string_text_runs(source_sheet, source_cell)
        }
    }

    /// Whether a rewrite of `cell` could flatten source runs: `false` only when its text is
    /// known to be plain, in every session kind.
    pub(super) fn cell_text_may_be_rich(
        &self,
        sheet: SheetId,
        cell: CellRef,
        current: &Cell,
        rich_texts: &OnceCell<HashSet<String>>,
    ) -> bool {
        let rewritten = self
            .text_source_cell(sheet, cell)
            .is_some_and(|(source, at)| {
                self.invalidated_text_sources
                    .as_ref()
                    .is_some_and(|invalidated| invalidated.contains(&(source, at.row, at.col)))
            });
        (!rewritten || self.is_collaborative())
            && self.source_text_may_be_rich(sheet, cell, current, rich_texts)
    }

    fn source_text_may_be_rich(
        &self,
        sheet: SheetId,
        cell: CellRef,
        current: &Cell,
        rich_texts: &OnceCell<HashSet<String>>,
    ) -> bool {
        let CellValue::Text { value } = &current.value else {
            return false;
        };
        if current.formula.is_some() {
            return false;
        }
        let Some(&Some(source_sheet)) = self.preserved.origins.get(sheet.0 as usize) else {
            return false;
        };
        let source_cell = self.text_source_cell(sheet, cell).map(|(_, at)| at);
        let Some(source) = self.source_package.as_ref() else {
            return false;
        };
        let Ok(package) = source.materialize() else {
            return true;
        };
        match self
            .preserved
            .shared_string_cells
            .get(sheet.0 as usize)
            .and_then(|cells| cells.get(&(cell.row, cell.col)))
        {
            Some(&index) => {
                self.model.shared_strings.get(index) == Some(value)
                    && package.shared_string_is_rich(index)
            }
            None => {
                let Some(facts) = package.source_cell_facts(source_sheet) else {
                    return true;
                };
                match source_cell {
                    Some(at) => facts.rich_inline.get(&(at.row, at.col)) == Some(value),
                    None => rich_texts
                        .get_or_init(|| {
                            let shared = &package.original_workbook().shared_strings;
                            (0..package.source_sheet_count())
                                .filter_map(|index| package.source_cell_facts(index))
                                .flat_map(|facts| facts.rich_inline.values().cloned())
                                .chain(
                                    shared
                                        .iter()
                                        .enumerate()
                                        .filter(|(index, _)| package.shared_string_is_rich(*index))
                                        .map(|(_, text)| text.clone()),
                                )
                                .collect()
                        })
                        .contains(value),
                }
            }
        }
    }

    /// Counts the source cell now at `cell` as written, and returns it if it was not before.
    pub(super) fn invalidate_text_source(
        &mut self,
        sheet: SheetId,
        cell: CellRef,
    ) -> Option<SourceCell> {
        let (source_sheet, source_cell) = self.text_source_cell(sheet, cell)?;
        let source = (source_sheet, source_cell.row, source_cell.col);
        let first = self.invalidated_text_sources.as_mut()?.insert(source);
        first.then_some(source)
    }

    /// Takes back that `cells` were written, with the step that did it.
    pub(super) fn forget_written(&mut self, cells: &[SourceCell]) {
        if let Some(written) = &mut self.invalidated_text_sources {
            for cell in cells {
                written.remove(cell);
            }
        }
    }

    /// Keeps in `cells` those that no write outside the history has added since.
    pub(super) fn remember_written(&mut self, cells: &mut Vec<SourceCell>) {
        if let Some(written) = &mut self.invalidated_text_sources {
            cells.retain(|cell| written.insert(*cell));
        }
    }

    /// Ends the pictures in the cells of `range`, but for those in `kept`, after an edit that wrote
    /// them. All such cells hold the same value, so no op tells of one put over another. `undoable`
    /// where the last step of the history is that edit, which then takes them back.
    pub(super) fn end_overwritten_pictures(
        &mut self,
        sheet: SheetId,
        range: CellRange,
        kept: Option<CellRange>,
        undoable: bool,
    ) {
        let shown = CellValue::Error {
            value: ErrorValue::Value,
        };
        let Some(cells) = self.model.sheet(sheet) else {
            return;
        };
        let written: Vec<CellRef> = cells
            .cells_in_range(range)
            .filter(|(at, cell)| {
                cell.value == shown
                    && cell.formula.is_none()
                    && kept.is_none_or(|kept| !kept.contains(*at))
            })
            .map(|(at, _)| at)
            .collect();
        for at in written {
            let first = self.invalidate_text_source(sheet, at);
            if undoable && let Some(step) = self.preserved_undo.last_mut() {
                step.written.extend(first);
            }
        }
    }

    /// Whether this session knows that no write reached source cell `cell`.
    pub(super) fn keeps_source_content(&self, source_sheet: usize, cell: CellRef) -> bool {
        !self.is_collaborative()
            && self
                .invalidated_text_sources
                .as_ref()
                .is_some_and(|written| !written.contains(&(source_sheet, cell.row, cell.col)))
    }

    /// Whether `cell` was added to a source sheet without one of its strings.
    fn is_new_plain_text(&self, sheet: SheetId, cell: CellRef) -> bool {
        let index = sheet.0 as usize;
        let strings = self.preserved.shared_string_cells.get(index);
        matches!(self.preserved.axes.get(index), Some(Some(_)))
            && self.text_source_cell(sheet, cell).is_none()
            && strings.is_none_or(|cells| !cells.contains_key(&(cell.row, cell.col)))
    }

    fn text_source_cell(&self, sheet: SheetId, cell: CellRef) -> Option<(usize, CellRef)> {
        let index = sheet.0 as usize;
        let source_sheet = (*self.preserved.origins.get(index)?)?;
        let axes = self.preserved.axes.get(index)?.as_ref()?;
        Some((
            source_sheet,
            CellRef::new(axes.rows.source(cell.row)?, axes.cols.source(cell.col)?),
        ))
    }
}

#[cfg(test)]
mod paint_tests {
    use super::{TEXT_RUN_LOOKUPS, Workbook};
    use crate::workbook::edit_tests::workbook_bytes;
    use crate::{CellRange, PrintMetrics, RenderOptions, SheetId, Viewport};

    /// The test workbook with every shared string plain.
    fn plain_bytes() -> Vec<u8> {
        let mut parts = ooxml_opc::unzip_parts(&workbook_bytes()).unwrap();
        let (_, strings) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/sharedStrings.xml")
            .unwrap();
        *strings = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3"><si><t>Alpha</t></si><si><t>Alpha rich</t></si><si><t>Beta</t></si></sst>"#.as_bytes().to_vec();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    /// Sheet 1 whose first row is `row`, with a bold run in shared string 0.
    /// Model-only regeneration of that sheet writes every run as plain text.
    pub(super) fn rich_bytes(row: &str) -> Vec<u8> {
        let mut parts = ooxml_opc::unzip_parts(&workbook_bytes()).unwrap();
        let (_, sheet) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        let xml = String::from_utf8(std::mem::take(sheet)).unwrap();
        let start = xml.find("<sheetData>").unwrap() + "<sheetData>".len();
        let end = xml.find("</sheetData>").unwrap();
        *sheet = format!("{}{row}{}", &xml[..start], &xml[end..]).into_bytes();
        let (_, strings) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/sharedStrings.xml")
            .unwrap();
        *strings = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3"><si><r><rPr><b/></rPr><t>Alpha</t></r><r><t xml:space="preserve"> rich</t></r></si><si><t>Alpha rich</t></si><si><t>Beta</t></si></sst>"#.as_bytes().to_vec();
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn lookups(build: impl FnOnce()) -> usize {
        let before = TEXT_RUN_LOOKUPS.get();
        build();
        TEXT_RUN_LOOKUPS.get() - before
    }

    /// The runs lookups a screen frame, a PNG display list and a printed page
    /// of the first sheet make.
    fn frame_lookups(bytes: &[u8]) -> [usize; 3] {
        let workbook = Workbook::open(bytes).unwrap();
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 400.0,
            height: 200.0,
        };
        let range = CellRange::parse_a1("A1:D5").unwrap();
        let options = RenderOptions {
            range: Some(range),
            ..RenderOptions::default()
        };
        let metrics = PrintMetrics {
            dpi: 96.0,
            max_digit_width: 7.0,
            default_row_height_pt: 15.0,
            default_column_width: None,
            font_size_pt: 11.0,
            font_family: "Calibri".into(),
            font_ascent: 10.0,
            font_descent: 3.0,
        };
        [
            lookups(|| {
                workbook.display_list_for(SheetId(0), &viewport).unwrap();
            }),
            lookups(|| {
                workbook
                    .range_png_display_list_for(SheetId(0), &options)
                    .unwrap();
            }),
            lookups(|| {
                workbook
                    .print_display_list(SheetId(0), range, &metrics, false)
                    .unwrap();
            }),
        ]
    }

    #[test]
    fn frames_of_a_workbook_without_rich_text_never_look_up_runs() {
        assert_eq!(frame_lookups(&plain_bytes()), [0, 0, 0]);
        let rich = frame_lookups(&workbook_bytes());
        assert!(rich.iter().all(|&count| count > 0), "{rich:?}");
    }

    #[test]
    fn a_guard_accepts_exported_symbols_while_the_source_is_unparsed() {
        let row = r#"<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><rFont val="Symbol"/></rPr><t>a</t></r></is></c></row>"#;
        let mut workbook = Workbook::open(&rich_bytes(row)).unwrap();
        for (text, accepted) in [("a", true), ("b", false), ("α", true)] {
            workbook.defer_source_package_for_test().unwrap();
            let request = serde_json::from_value(serde_json::json!({
                "expectVersion": workbook.version(),
                "steps": [{
                    "op": "setCellInputs",
                    "target": {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": "A1"}},
                    "inputs": [["new"]],
                    "expect": {"cells": [[{"displayText": text}]]}
                }]
            }))
            .unwrap();
            let outcome = workbook.validate_edits(&request).unwrap();
            assert_eq!(outcome.is_ok(), accepted, "{text}");
        }
    }
}

#[cfg(all(test, feature = "unstable-track-moves"))]
mod tests {
    use super::paint_tests::rich_bytes;
    use super::*;
    use crate::Error;
    use crate::workbook::edit_tests::{options, r};
    use xlsx_ops::Op;

    /// A1 is shared string 0, D1 an inline italic run: a move of B before D
    /// leaves D1 where it is.
    const ROW_WITH_INLINE_RUN: &str = r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c><c r="D1" t="inlineStr"><is><r><rPr><i/></rPr><t>Italic</t></r></is></c></row>"#;

    /// The same row without inline text: its only runs live in the shared table.
    const ROW_WITH_SHARED_RUN: &str = r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>"#;

    fn sheet_markup(bytes: &[u8]) -> String {
        let parts = ooxml_opc::unzip_parts(bytes).unwrap();
        let (_, sheet) = parts
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        String::from_utf8(sheet.clone()).unwrap()
    }

    #[test]
    fn a_track_move_refuses_rather_than_drop_inline_runs_on_untouched_cells() {
        // B before D and row 2 before row 4: D1 keeps its address either way.
        for op in [
            Op::MoveCols {
                sheet: SheetId(0),
                col: 1,
                count: 1,
                before: 3,
            },
            Op::MoveRows {
                sheet: SheetId(0),
                row: 1,
                count: 1,
                before: 3,
            },
        ] {
            let bytes = rich_bytes(ROW_WITH_INLINE_RUN);
            let mut workbook = Workbook::open(&bytes).unwrap();
            let runs = workbook.cell_text_runs(SheetId(0), r("D1"));
            assert!(runs.is_some_and(|runs| runs[0].style.italic == Some(true)));
            let before = workbook.model().clone();
            let saved_before = workbook.save().unwrap();

            // The save cannot patch a permutation, and regenerating the sheet
            // writes D1 as plain text.
            let result = workbook.apply_ops(vec![op], options());
            assert!(
                matches!(
                    result,
                    Err(Error::Operation(xlsx_ops::OpError::MoveNotSupported { .. }))
                ),
                "{result:?}"
            );
            assert_eq!(workbook.model(), &before);
            assert!(!workbook.can_undo());
            let runs = workbook.cell_text_runs(SheetId(0), r("D1"));
            assert!(runs.is_some_and(|runs| runs[0].style.italic == Some(true)));
            let saved = workbook.save().unwrap();
            assert_eq!(saved, saved_before);
            let markup = sheet_markup(&saved);
            assert!(
                markup.contains("<rPr><i/></rPr>"),
                "saved sheet dropped the italic run: {markup}"
            );
        }
    }

    #[test]
    fn a_noop_column_move_in_a_batch_keeps_source_markup() {
        let bytes = rich_bytes(ROW_WITH_INLINE_RUN);
        let mut workbook = Workbook::open(&bytes).unwrap();
        // The move leaves every track where it was: the source coordinates hold,
        // so the save patches the sheet instead of regenerating it.
        workbook
            .apply_ops(
                vec![
                    Op::SetCell {
                        sheet: SheetId(0),
                        at: r("A1"),
                        cell: xlsx_ops::CellState {
                            value: CellValue::Number { value: 5.0 },
                            ..Default::default()
                        },
                    },
                    Op::MoveCols {
                        sheet: SheetId(0),
                        col: 1,
                        count: 1,
                        before: 1,
                    },
                ],
                options(),
            )
            .unwrap();
        let saved = workbook.save().unwrap();
        let markup = sheet_markup(&saved);
        assert!(
            markup.contains("<rPr><i/></rPr>"),
            "saved sheet dropped the italic run: {markup}"
        );
    }

    #[test]
    fn a_column_move_keeps_shared_string_runs() {
        let mut workbook = Workbook::open(&rich_bytes(ROW_WITH_SHARED_RUN)).unwrap();
        assert!(
            workbook
                .cell_text_runs(SheetId(0), r("A1"))
                .is_some_and(|runs| runs[0].style.bold == Some(true))
        );
        // A before C: the cell moves to B1, whose run comes from the shared table.
        workbook
            .apply_ops(
                vec![Op::MoveCols {
                    sheet: SheetId(0),
                    col: 0,
                    count: 1,
                    before: 2,
                }],
                options(),
            )
            .unwrap();
        // The run stays in the shared table: only the query's source binding is
        // dropped with the sheet's source coordinates.
        assert_eq!(
            workbook.model().sheets[0].cell(r("B1")).unwrap().value,
            CellValue::Text {
                value: "Alpha rich".into()
            }
        );
        let saved = workbook.save().unwrap();
        let sheet = sheet_markup(&saved);
        assert!(
            sheet.contains(r#"<c r="B1" t="s"><v>0</v></c>"#),
            "saved sheet lost the shared-string cell: {sheet}"
        );
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let (_, strings) = parts
            .iter()
            .find(|(path, _)| path == "xl/sharedStrings.xml")
            .unwrap();
        let strings = String::from_utf8(strings.clone()).unwrap();
        assert!(
            strings.contains("<rPr><b/></rPr>"),
            "saved shared strings dropped the run: {strings}"
        );
    }
}
