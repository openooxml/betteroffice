use std::collections::BTreeMap;
use std::hash::{Hash, Hasher};

use ooxml_edit::{CheckBaseline, CheckOptions, ProblemKind, Rect, Severity};
use xlsx_model::{CellRange, CellRef, CellValue, SheetId};

use super::{Budget, Workbook};
use crate::structured::XlsxSheetIdentity;
use crate::{CheckScope, Problem, Result, XlsxAnchor};

/// Tallest used range, in px, a check lays out per sheet.
const MAX_CHECK_HEIGHT_PX: f32 = 200_000.0;
/// Free columns laid out past the used range so text can spill into them.
const SPILL_PX: f32 = 4_096.0;
const BAND_PX: f32 = 2_000.0;
const PX_TO_PT: f32 = 0.75;

fn unit_of(anchor: &XlsxAnchor) -> String {
    match anchor {
        XlsxAnchor::Sheet { sheet }
        | XlsxAnchor::Cell { sheet, .. }
        | XlsxAnchor::Range { sheet, .. } => sheet.sheet_id.clone(),
        XlsxAnchor::DefinedName { name, .. } => name.clone(),
        XlsxAnchor::SourcePart { part, .. } => part.clone(),
    }
}

/// Two anchors name one place when sheet identity and address agree, whatever the sheet is called.
fn same_place(left: &XlsxAnchor, right: &XlsxAnchor) -> bool {
    match (left, right) {
        (
            XlsxAnchor::Cell { sheet, a1 },
            XlsxAnchor::Cell {
                sheet: other,
                a1: other_a1,
            },
        )
        | (
            XlsxAnchor::Range { sheet, a1 },
            XlsxAnchor::Range {
                sheet: other,
                a1: other_a1,
            },
        ) => sheet.sheet_id == other.sheet_id && a1 == other_a1,
        (XlsxAnchor::Sheet { sheet }, XlsxAnchor::Sheet { sheet: other }) => {
            sheet.sheet_id == other.sheet_id
        }
        _ => left == right,
    }
}

fn names(anchor: &XlsxAnchor, sheet_id: &str, cell: CellRef) -> bool {
    match anchor {
        XlsxAnchor::Sheet { sheet } => sheet.sheet_id == sheet_id,
        XlsxAnchor::Cell { sheet, a1 } => {
            sheet.sheet_id == sheet_id && CellRef::parse_a1(a1).is_ok_and(|at| at == cell)
        }
        XlsxAnchor::Range { sheet, a1 } => {
            sheet.sheet_id == sheet_id
                && CellRange::parse_a1(a1).is_ok_and(|range| range.contains(cell))
        }
        _ => false,
    }
}

impl Workbook {
    /// Layout problems on worksheets: numbers that render as `####`, text cut off by the next
    /// cell, and formulas that evaluate to errors. The first two need the `raster` feature and
    /// cover the first [`MAX_CHECK_HEIGHT_PX`] px of each sheet's used range. Read-only.
    ///
    /// `ChangedSince` compares against the problems a `check(All)` of this handle recorded at
    /// that version. A formula error the baseline lacks is reported as `NewFormulaError`, one it
    /// had as a `preexisting` `FormulaError`. Unknown versions are refused with
    /// [`CheckError::UnknownVersion`](crate::CheckError).
    pub fn check(&self, scope: CheckScope) -> Result<Vec<Problem>> {
        self.check_with(scope, &CheckOptions::default())
    }

    pub fn check_with(&self, scope: CheckScope, options: &CheckOptions) -> Result<Vec<Problem>> {
        let baseline = match &scope {
            CheckScope::ChangedSince(since) => Some(self.check_history.get(since)?),
            _ => None,
        };
        let keys = self.sheet_keys();
        let mut problems = Vec::new();
        let mut units = BTreeMap::new();
        for (index, sheet) in self.model.sheets.iter().enumerate() {
            let identity = XlsxSheetIdentity {
                sheet_id: keys[index].clone(),
                index: index as u32,
                name: sheet.name.clone(),
            };
            if let CheckScope::Anchors(anchors) = &scope
                && !anchors.iter().any(|anchor| match anchor {
                    XlsxAnchor::Sheet { sheet }
                    | XlsxAnchor::Cell { sheet, .. }
                    | XlsxAnchor::Range { sheet, .. } => sheet.sheet_id == identity.sheet_id,
                    _ => false,
                })
            {
                continue;
            }
            let mut hasher = std::collections::hash_map::DefaultHasher::new();
            format!(
                "{}{:?}",
                sheet.name,
                (
                    &sheet.col_widths,
                    &sheet.row_heights,
                    &sheet.hidden_col_widths,
                    &sheet.hidden_row_heights,
                    &sheet.format,
                    &sheet.col_styles,
                    &sheet.row_styles,
                    &sheet.merges,
                )
            )
            .hash(&mut hasher);
            self.hash_used_styles(sheet, &mut hasher);
            for (at, cell) in sheet.iter_cells() {
                (at.row, at.col).hash(&mut hasher);
                format!("{:?}{:?}{:?}", cell.value, cell.formula, cell.style).hash(&mut hasher);
                if let CellValue::Error { value } = &cell.value {
                    let code = value.as_str().to_owned();
                    problems.push(
                        Problem::new(
                            ProblemKind::FormulaError { code: code.clone() },
                            XlsxAnchor::Cell {
                                sheet: identity.clone(),
                                a1: at.to_a1(),
                            },
                            Severity::Error,
                            format!("formula evaluates to {code}"),
                        )
                        .page(index as u32 + 1),
                    );
                }
            }
            units.insert(identity.sheet_id.clone(), hasher.finish());
            self.layout_problems(SheetId(index as u32), &identity, options, &mut problems)?;
        }
        if let CheckScope::Anchors(anchors) = &scope {
            problems.retain(|problem| match &problem.anchor {
                XlsxAnchor::Cell { sheet, a1 } => CellRef::parse_a1(a1).is_ok_and(|cell| {
                    anchors
                        .iter()
                        .any(|anchor| names(anchor, &sheet.sheet_id, cell))
                }),
                _ => true,
            });
        }
        match baseline {
            Some(baseline) => {
                let mut found =
                    ooxml_edit::changed_since_by(&problems, &units, &baseline, unit_of, same_place);
                for problem in &mut found {
                    if let ProblemKind::FormulaError { code } = &problem.kind
                        && !problem.preexisting
                    {
                        problem.kind = ProblemKind::NewFormulaError { code: code.clone() };
                    }
                }
                Ok(found)
            }
            None => {
                if matches!(scope, CheckScope::All) {
                    self.check_history.record(CheckBaseline {
                        version: self.version(),
                        problems: problems.clone(),
                        units,
                        pages: None,
                    });
                }
                Ok(problems)
            }
        }
    }

    /// Hashes what the formats a sheet uses say, not the workbook's shared tables, which grow
    /// when another sheet is formatted.
    fn hash_used_styles(&self, sheet: &xlsx_model::Sheet, hasher: &mut impl Hasher) {
        let styles = &self.model.styles;
        let mut used: std::collections::BTreeSet<u32> = sheet
            .iter_cells()
            .filter_map(|(_, cell)| cell.style)
            .collect();
        used.extend(sheet.col_styles.iter().map(|run| run.xf));
        used.extend(sheet.row_styles.values().copied());
        for index in used {
            index.hash(hasher);
            let Some(xf) = styles.cell_xfs.get(index as usize) else {
                continue;
            };
            format!(
                "{xf:?}{:?}{:?}{:?}{:?}",
                xf.font.and_then(|font| styles.fonts.get(font as usize)),
                xf.fill.and_then(|fill| styles.fills.get(fill as usize)),
                xf.border
                    .and_then(|border| styles.borders.get(border as usize)),
                xf.num_fmt_id
                    .and_then(|id| styles.num_fmts.iter().find(|(declared, _)| *declared == id)),
            )
            .hash(hasher);
        }
    }

    #[cfg(not(feature = "raster"))]
    fn layout_problems(
        &self,
        _sheet: SheetId,
        _identity: &XlsxSheetIdentity,
        _options: &CheckOptions,
        _out: &mut Vec<Problem>,
    ) -> Result<()> {
        Ok(())
    }

    #[cfg(feature = "raster")]
    fn layout_problems(
        &self,
        sheet: SheetId,
        identity: &XlsxSheetIdentity,
        options: &CheckOptions,
        out: &mut Vec<Problem>,
    ) -> Result<()> {
        use xlsx_render::{DrawCmd, Viewport};

        let sheet_ref = self.sheet(sheet)?;
        if sheet_ref.used_range().is_none() {
            return Ok(());
        }
        let geometry = self.sheet_geometry(sheet)?;
        let used = xlsx_render::region::viewport_for_used_range_with_geometry(
            sheet_ref,
            &geometry,
            |_| false,
        );
        let end = (used.y + used.height).min(used.y + MAX_CHECK_HEIGHT_PX);
        let mut y = used.y;
        while y < end {
            let height = BAND_PX.min(end - y);
            let viewport = Viewport {
                x: used.x,
                y,
                width: used.width + SPILL_PX,
                height,
            };
            let (display, _) =
                self.display_list_within(sheet, &viewport, Budget::Complete, false, false)?;
            #[cfg(feature = "fonts")]
            let fonts = self.raster_fonts(&display)?;
            let measure = |family: &str, bold: bool, italic: bool, text: &str, size: f32| {
                #[cfg(feature = "fonts")]
                {
                    fonts.measure(family, bold, italic, text, size)
                }
                #[cfg(not(feature = "fonts"))]
                {
                    let _ = (family, bold, italic);
                    xlsx_raster::measure_text(text, size)
                }
            };
            for command in &display.commands {
                let DrawCmd::Text {
                    text,
                    font_size,
                    x,
                    clip,
                    align,
                    bold,
                    italic,
                    font_family,
                    number_format,
                    ghost,
                    chart,
                    rotation_deg,
                    stacked,
                    wrap,
                    ..
                } = command
                else {
                    continue;
                };
                if *ghost || *chart || rotation_deg.is_some() || *stacked || text.is_empty() {
                    continue;
                }
                let row = geometry.row_at_y(viewport.y + clip.y + 0.5);
                let anchored = |x: f32| geometry.col_at_x(viewport.x + x);
                let col = match align {
                    xlsx_render::Align::Left => anchored(*x + 0.5),
                    xlsx_render::Align::Right => anchored(*x - 0.5),
                    xlsx_render::Align::Center => anchored(*x),
                };
                let at = if sheet_ref
                    .cell(CellRef::new(row, col))
                    .is_some_and(|cell| !matches!(cell.value, CellValue::Empty))
                {
                    CellRef::new(row, col)
                } else {
                    let first = geometry.col_at_x(viewport.x + clip.x + 0.5);
                    let last = geometry.col_at_x(viewport.x + clip.x + clip.w - 0.5);
                    (first..=last)
                        .map(|col| CellRef::new(row, col))
                        .find(|at| {
                            sheet_ref
                                .cell(*at)
                                .is_some_and(|cell| !matches!(cell.value, CellValue::Empty))
                        })
                        .unwrap_or(CellRef::new(row, col))
                };
                let anchor = XlsxAnchor::Cell {
                    sheet: identity.clone(),
                    a1: at.to_a1(),
                };
                let family = font_family.as_deref().unwrap_or("Calibri");
                let measure_run = |run: &str| measure(family, *bold, *italic, run, *font_size);
                let bounds = Rect {
                    x: (viewport.x + clip.x) * PX_TO_PT,
                    y: (viewport.y + clip.y) * PX_TO_PT,
                    w: clip.w * PX_TO_PT,
                    h: clip.h * PX_TO_PT,
                };
                if let Some(layout) = number_format {
                    if !layout.overflow {
                        continue;
                    }
                    let mut painted = String::new();
                    xlsx_render::paint_number_format(
                        text,
                        layout,
                        *align,
                        measure_run,
                        |run, _| painted.push_str(run),
                    );
                    if !painted.is_empty()
                        && painted.chars().all(|c| c == '#')
                        && !text.starts_with('#')
                    {
                        out.push(
                            Problem::new(
                                ProblemKind::CellShowsHashes,
                                anchor,
                                Severity::Error,
                                format!(
                                    "{text} needs {:.0} pt, the cell is {:.0} pt wide",
                                    measure_run(text) * PX_TO_PT,
                                    clip.w * PX_TO_PT
                                ),
                            )
                            .page(identity.index + 1)
                            .bounds(bounds),
                        );
                    }
                } else if wrap.is_none() {
                    let needs = xlsx_render::run_pieces(command).map_or_else(
                        || measure_run(text),
                        |pieces| {
                            pieces
                                .iter()
                                .map(|piece| {
                                    measure(
                                        piece.font_family.as_deref().unwrap_or("Calibri"),
                                        piece.bold,
                                        piece.italic,
                                        &text[piece.range.clone()],
                                        piece.font_size,
                                    )
                                })
                                .sum()
                        },
                    );
                    let left = match align {
                        xlsx_render::Align::Left => *x,
                        xlsx_render::Align::Center => *x - needs / 2.0,
                        xlsx_render::Align::Right => *x - needs,
                    };
                    let slack = options.bounds_tolerance_pt / PX_TO_PT;
                    if left < clip.x - slack || left + needs > clip.x + clip.w + slack {
                        out.push(
                            Problem::new(
                                ProblemKind::TextCutOff,
                                anchor,
                                Severity::Warning,
                                format!(
                                    "text needs {:.0} pt, the cell and its free neighbours are {:.0} pt wide",
                                    needs * PX_TO_PT,
                                    clip.w * PX_TO_PT
                                ),
                            )
                            .page(identity.index + 1)
                            .bounds(bounds),
                        );
                    }
                }
            }
            y = display
                .grid
                .row_offsets
                .last()
                .map(|drawn| viewport.y + drawn)
                .filter(|next| *next > y)
                .unwrap_or(y + height);
        }
        Ok(())
    }
}
