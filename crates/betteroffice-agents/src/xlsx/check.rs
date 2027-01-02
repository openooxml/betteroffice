use std::collections::HashMap;

use betteroffice_xlsx::{
    Align, CellRange, CellRef, CellValue, DefinedName, DrawCmd, GridGeometry, Hyperlink, MAX_COLS,
    Sheet, SheetId, Viewport, WorkbookModel,
};
use xlsx_render::{NumberFormatLayout, TextPiece, paint_number_format, run_pieces};

use super::{Anchor, XlsxAgentWorkbook, corners};
use crate::check::{
    CheckRequest, CheckResult, Findings, Problem, ProblemKind, Severity, State, pt,
};
use crate::{Rect, Result};

/// Grid cells laid out at a time.
const BAND_CELLS: u64 = 100_000;
/// Grid cells one check lays out.
const MAX_CELLS: u64 = 10_000_000;
/// Free columns past the last used one that text can run into.
const SPILL_COLS: u32 = 16;
const DEFAULT_FAMILY: &str = "Calibri";
/// What a date format shows for a number that is no date.
const NO_DATE: &str = "#######";

type Measure<'a> = &'a dyn Fn(&str, bool, bool, &str, f32) -> f32;

impl XlsxAgentWorkbook {
    /// Lists what looks wrong on the sheets: numbers shown as `####`, one-line text cut off at the
    /// next cell, formulas that end in an error, links to places that are gone, and substituted
    /// fonts. Text boxes and shapes on a sheet are not looked at. Bounds are pixels from the top
    /// left of the sheet. All problems of a sheet that was renamed since an earlier check count as
    /// new.
    pub fn check(&self, request: &CheckRequest<Anchor>) -> Result<CheckResult<Anchor>> {
        let mut found = Findings::new(request)?;
        let catalog = self.catalog();
        let model = self.workbook.model();
        let mut anchors = Vec::new();
        for anchor in request.anchors.iter().flatten() {
            anchors.push((catalog.resolve(&anchor.sheet)?.0, corners(&anchor.range)?));
        }
        let mut left = MAX_CELLS;
        for (index, sheet) in model.sheets.iter().enumerate() {
            let id = SheetId(index as u32);
            let wanted = request.anchors.is_some().then(|| {
                let ranges = anchors.iter().filter(|(sheet, _)| *sheet == id);
                with_merge_starts(sheet, ranges.map(|(_, range)| *range).collect())
            });
            if wanted.as_ref().is_some_and(Vec::is_empty) {
                continue;
            }
            let check = Check {
                model,
                sheet,
                id,
                name: catalog.id(id)?,
                wanted,
                tolerance: request.options.tolerance_px(),
            };
            check.formulas(&mut found);
            check.links(&mut found);
            if check.wanted.is_none() && !self.workbook.sheet_pictures(id).is_empty() {
                found.skip(
                    "whether pictures can be drawn",
                    format!("sheet {:?}", sheet.name),
                );
            }
            if check.wanted.is_none() && !sheet.charts.is_empty() {
                found.skip(
                    "whether charts can be drawn",
                    format!("sheet {:?}", sheet.name),
                );
            }
            for band in check.bands() {
                let rows = format!("rows {} to {}", band.first + 1, band.last + 1);
                let Some(rest) = left.checked_sub(check.cost(&band)) else {
                    found.incomplete(format!(
                        "The workbook is too large to measure to its end: sheet {:?} stops before \
                         {rows}.",
                        sheet.name
                    ));
                    break;
                };
                left = rest;
                if let Err(error) = self.measure(&check, &band, &mut found) {
                    let name = &sheet.name;
                    found.incomplete(format!("Sheet {name:?}, {rows}, was not measured: {error}"));
                }
            }
        }
        let version = self.workbook.version().as_str().to_owned();
        Ok(found.finish(version, None))
    }

    /// Finds the texts and numbers of a band that the painter has no room for.
    fn measure(
        &self,
        check: &Check<'_>,
        band: &Band,
        found: &mut Findings<'_, Anchor>,
    ) -> betteroffice_xlsx::Result<()> {
        let frozen = check.sheet.freeze_pane.map_or(0, |pane| pane.rows);
        let mut scroll = 0.0;
        let plan = |geometry: &GridGeometry| {
            scroll = (geometry.row_y(band.first) - geometry.row_y(frozen)).max(0.0);
            let viewport = Viewport {
                x: 0.0,
                y: scroll,
                width: geometry.col_x(band.columns),
                height: geometry.row_y(band.last + 1) - scroll,
            };
            (viewport.width > 0.0 && viewport.height > 0.0).then_some(viewport)
        };
        let mut problems = Vec::new();
        let mut unread = Vec::new();
        let fonts =
            self.workbook
                .with_committed_display(check.id, plan, |list, measure, fonts| {
                    let grid = &list.grid;
                    let rows = match &grid.row_indices {
                        Some(rows) => rows.clone(),
                        None => (grid.start_row..).take(grid.row_offsets.len()).collect(),
                    };
                    // The merges on each row of the frame, which can end a row after the band.
                    let mut merges = HashMap::<u32, Vec<CellRange>>::new();
                    for merge in &check.sheet.merges {
                        let first = rows.partition_point(|row| *row < merge.start.row);
                        for row in rows[first..]
                            .iter()
                            .take_while(|row| **row <= merge.end.row)
                        {
                            merges.entry(*row).or_default().push(*merge);
                        }
                    }
                    let place = |clip: &betteroffice_xlsx::Rect, align: &Align, x: f32| {
                        let row = track(
                            &list.grid.row_offsets,
                            list.grid.row_indices.as_deref(),
                            list.grid.start_row,
                            clip.y + clip.h / 2.0,
                        );
                        let col = track(
                            &list.grid.col_offsets,
                            list.grid.col_indices.as_deref(),
                            list.grid.start_col,
                            match align {
                                Align::Left => clip.x + 0.5,
                                Align::Center => x,
                                Align::Right => clip.x + clip.w - 0.5,
                            },
                        );
                        let shown = CellRef::new(row, col);
                        let mut merges = merges.get(&row).into_iter().flatten();
                        let merge = merges.find(|merge| merge.contains(shown));
                        merge.map_or(shown, |merge| merge.start)
                    };
                    let edge = match band.columns {
                        MAX_COLS => f32::INFINITY,
                        _ => list.grid.col_offsets.last().copied().unwrap_or(0.0),
                    };
                    for command in &list.commands {
                        if let DrawCmd::Text {
                            clip,
                            align,
                            x,
                            chart: false,
                            wrap,
                            rotation_deg,
                            stacked,
                            ..
                        } = command
                            && (wrap.is_some() || rotation_deg.is_some() || *stacked)
                        {
                            unread.push(place(clip, align, *x));
                        }
                        problems.extend(check.command(command, measure, &place, edge));
                    }
                    (fonts, list.truncated)
                })?;
        for at in unread {
            if check.covers(&CellRange { start: at, end: at }) {
                let cell = format!("{}!{}", check.name, at.to_a1());
                found.skip("the height of wrapped, rotated, and stacked text", cell);
            }
        }
        if fonts.as_ref().is_some_and(|(_, truncated)| *truncated) {
            found.incomplete(format!(
                "Sheet {:?}, rows {} to {}, was not measured to its end.",
                check.sheet.name,
                band.first + 1,
                band.last + 1
            ));
        }
        for (at, mut problem, state) in problems {
            if let Some(bounds) = problem.bounds.as_mut().filter(|_| at.row >= frozen) {
                bounds.y += f64::from(scroll);
            }
            check.report(found, CellRange { start: at, end: at }, problem, state);
        }
        for font in fonts.into_iter().flat_map(|(fonts, _)| fonts) {
            found.font(&font.requested, &font.used, None);
        }
        Ok(())
    }
}

/// `ranges` and the first cells of the merges they touch, which hold what the merges show.
fn with_merge_starts(sheet: &Sheet, mut ranges: Vec<CellRange>) -> Vec<CellRange> {
    let merges = sheet.merges.iter();
    let touched = merges.filter(|merge| ranges.iter().any(|range| range.overlaps(merge)));
    let starts: Vec<_> = touched.map(|merge| merge.start).collect();
    ranges.extend(
        starts
            .into_iter()
            .map(|start| CellRange { start, end: start }),
    );
    ranges
}

/// The row or column that a frame shows at `at`.
fn track(offsets: &[f32], indices: Option<&[u32]>, start: u32, at: f32) -> u32 {
    let position = offsets.partition_point(|offset| *offset <= at);
    let position = position
        .saturating_sub(1)
        .min(offsets.len().saturating_sub(2));
    match indices {
        Some(indices) => indices.get(position).copied().unwrap_or(start),
        None => start + position as u32,
    }
}

/// Rows laid out together, and one past their last column.
struct Band {
    first: u32,
    last: u32,
    columns: u32,
}

struct Check<'a> {
    model: &'a WorkbookModel,
    sheet: &'a Sheet,
    id: SheetId,
    name: String,
    wanted: Option<Vec<CellRange>>,
    tolerance: f64,
}

impl Check<'_> {
    fn covers(&self, range: &CellRange) -> bool {
        let wanted = self.wanted.as_ref();
        wanted.is_none_or(|ranges| ranges.iter().any(|wanted| wanted.overlaps(range)))
    }

    fn report(
        &self,
        found: &mut Findings<'_, Anchor>,
        range: CellRange,
        problem: Problem<Anchor>,
        state: State,
    ) {
        if self.covers(&range) {
            let anchor = Anchor {
                sheet: self.name.clone(),
                range: range.to_a1(),
            };
            let reference = format!("{}!{}", anchor.sheet, anchor.range);
            // A sheet that is opened again can have the id of another one.
            let place = (&self.sheet.name, range);
            found.push_at(problem.at(reference, anchor), &place, state);
        }
    }

    fn formulas(&self, found: &mut Findings<'_, Anchor>) {
        for (at, cell) in self.sheet.iter_cells() {
            let range = CellRange { start: at, end: at };
            let makes_link = |formula: &String| formula.to_uppercase().contains("HYPERLINK(");
            if cell.formula.as_ref().is_some_and(makes_link) && self.covers(&range) {
                let cell = format!("{}!{}", self.name, at.to_a1());
                found.skip("links made by formulas", cell);
            }
            if let (CellValue::Error { value }, Some(formula)) = (&cell.value, &cell.formula) {
                let code = value.as_str();
                let kind = ProblemKind::FormulaError { code: code.into() };
                let detail = format!("the formula ends in {code}");
                let problem = Problem::new(kind, Severity::Error, detail);
                let mut state = State::new();
                state.add(formula);
                self.report(found, range, problem, state);
            }
        }
    }

    fn links(&self, found: &mut Findings<'_, Anchor>) {
        for link in &self.sheet.hyperlinks {
            let cell = format!("{}!{}", self.name, link.range.start.to_a1());
            if let Some(place) = self.gone(link) {
                let detail = format!("the link leads to {place}, which does not exist");
                let problem = Problem::new(ProblemKind::BrokenLink, Severity::Warning, detail);
                self.report(found, link.range, problem, State::new());
            } else if link.external_target.is_none()
                && let Some(place) = link.location.as_deref()
                && self.covers(&link.range)
            {
                let part = place.rsplit_once('!');
                if part.is_some_and(|it| CellRange::parse_a1(&it.1.to_uppercase()).is_err()) {
                    found.skip(
                        "links to a name or to whole rows and columns of a sheet",
                        cell,
                    );
                } else if self
                    .defined(place)
                    .is_some_and(|it| it.formula.contains("#REF!"))
                {
                    found.skip("links to names whose formula may have lost its cells", cell);
                }
            }
        }
    }

    /// The name a link leads to. One of this sheet hides one of the workbook; one of another
    /// sheet is unknown.
    fn defined(&self, place: &str) -> Option<&DefinedName> {
        let name = place.trim_start_matches('#').to_lowercase();
        let names = self.model.defined_names.iter().filter(|it| {
            it.name.to_lowercase() == name && it.local_sheet.is_none_or(|sheet| sheet == self.id)
        });
        names.max_by_key(|it| it.local_sheet.is_some())
    }

    /// The place in this workbook that a link names, when there is no such place.
    fn gone<'l>(&self, link: &'l Hyperlink) -> Option<&'l str> {
        let place = link.location.as_deref()?.trim_start_matches('#');
        if link.external_target.is_some() || place.is_empty() || place.starts_with('[') {
            return None;
        }
        let known = match place.rsplit_once('!') {
            Some((sheet, cell)) => {
                let quoted = sheet
                    .strip_prefix('\'')
                    .and_then(|it| it.strip_suffix('\''));
                let sheet = quoted.map_or(sheet.to_owned(), |it| it.replace("''", "'"));
                !cell.starts_with('#') && self.model.sheet_by_name(&sheet).is_some()
            }
            None => {
                let table = place.split('[').next().unwrap_or(place).to_lowercase();
                // Elsewhere in a formula the same letters can belong to a text or a name.
                let lost = |it: &str| it.starts_with("#REF!") || it.ends_with("#REF!");
                let mut tables = self.model.tables.iter();
                CellRange::parse_a1(&place.to_uppercase()).is_ok()
                    || self.defined(place).is_some_and(|it| !lost(&it.formula))
                    || tables.any(|it| it.name.to_lowercase() == table)
            }
        };
        (!known).then_some(place)
    }

    /// The rows with content, in groups small enough to lay out at once.
    fn bands(&self) -> Vec<Band> {
        let merges = self.sheet.merges.iter();
        let merges: HashMap<_, _> = merges
            .map(|merge| ((merge.start.row, merge.start.col), merge.end))
            .collect();
        let filled = self.sheet.iter_cells();
        let filled = filled.filter(|(_, cell)| !matches!(cell.value, CellValue::Empty));
        // An empty cell shows the label of its link.
        let links = self.sheet.hyperlinks.iter();
        let labels = links.filter(|link| link.display.as_ref().is_some_and(|it| !it.is_empty()));
        let cells = filled.map(|(at, _)| at);
        let mut cells: Vec<_> = cells
            .chain(labels.map(|link| link.range.start))
            .filter(|at| {
                self.wanted.as_ref().is_none_or(|ranges| {
                    let mut ranges = ranges.iter();
                    ranges.any(|range| (range.start.row..=range.end.row).contains(&at.row))
                })
            })
            .collect();
        cells.sort_unstable_by_key(|at| (at.row, at.col));
        let mut bands: Vec<Band> = Vec::new();
        for at in cells {
            let (mut last, mut column) = (at.row, at.col);
            if let Some(end) = merges.get(&(at.row, at.col)) {
                column = end.col;
                // A merge whose first rows are hidden shows its text on the first row that is not.
                let mut hidden = self.sheet.hidden_row_spans(at.row..=end.row);
                if let Some((first, past)) = hidden.next()
                    && first == at.row
                {
                    last = end.row.min(past + 1);
                }
            }
            let columns = (column + 1 + SPILL_COLS).min(MAX_COLS);
            if let Some(band) = bands.last_mut() {
                let grown = Band {
                    first: band.first,
                    last: band.last.max(last),
                    columns: band.columns.max(columns),
                };
                if band.last >= last || self.cost(&grown) <= BAND_CELLS {
                    *band = grown;
                    continue;
                }
            }
            bands.push(Band {
                first: at.row,
                last,
                columns,
            });
        }
        bands
    }

    fn cost(&self, band: &Band) -> u64 {
        let frozen = self.sheet.freeze_pane;
        let (rows, columns) = frozen.map_or((0, 0), |pane| (pane.rows, pane.cols));
        u64::from(band.last - band.first + 1 + rows) * u64::from(band.columns + columns)
    }

    /// The problem of one painted text and the cell it comes from.
    fn command(
        &self,
        command: &DrawCmd,
        measure: Measure<'_>,
        place: &dyn Fn(&betteroffice_xlsx::Rect, &Align, f32) -> CellRef,
        edge: f32,
    ) -> Option<(CellRef, Problem<Anchor>, State)> {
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
            chart: false,
            rotation_deg: None,
            stacked: false,
            wrap: None,
            ..
        } = command
        else {
            return None;
        };
        let family = font_family.as_deref().unwrap_or(DEFAULT_FAMILY);
        let width = |run: &str| measure(family, *bold, *italic, run, *font_size);
        let number = number_format.as_ref().filter(|layout| layout.overflow);
        let (kind, severity, detail) = if let Some(layout) = number {
            let painted = |overflow| {
                let mut painted = String::new();
                let layout = NumberFormatLayout {
                    overflow,
                    ..layout.clone()
                };
                paint_number_format(text, &layout, *align, width, |run, _| painted.push_str(run));
                painted
            };
            let (shown, whole) = (painted(true), painted(false));
            let detail = if whole == NO_DATE {
                "the number is too small or too large for a date".to_owned()
            } else if shown == whole || !shown.chars().all(|c| c == '#') {
                return None;
            } else {
                let (needs, room) = (width(text), layout.width.max(0.0));
                let leaves = format!("the cell leaves {}", pt(room.into()));
                if needs > room {
                    format!("{text} needs {}, {leaves}", pt(needs.into()))
                } else {
                    format!("{leaves}, too little for the number format")
                }
            };
            (ProblemKind::CellShowsHashes, Severity::Error, detail)
        } else {
            let (start, needs) = if let Some(layout) = number_format {
                let (mut start, mut end) = (f32::INFINITY, f32::NEG_INFINITY);
                paint_number_format(text, layout, *align, width, |run, x| {
                    start = start.min(x);
                    end = end.max(x + width(run));
                });
                if start > end {
                    return None;
                }
                (start, end - start)
            } else {
                let needs = match run_pieces(command) {
                    // Letters that join across a change of color are as wide as in one piece.
                    Some(pieces) => pieces
                        .chunk_by(|a, b| {
                            let face = |piece: &TextPiece| {
                                let size = piece.font_size.to_bits();
                                (piece.font_family.clone(), piece.bold, piece.italic, size)
                            };
                            a.is_rtl() && a.bidi_level == b.bidi_level && face(a) == face(b)
                        })
                        .map(|joined| {
                            let (piece, last) = (&joined[0], &joined[joined.len() - 1]);
                            let family = piece.font_family.as_deref().unwrap_or(DEFAULT_FAMILY);
                            let run = &text[piece.range.start..last.range.end];
                            measure(family, piece.bold, piece.italic, run, piece.font_size)
                        })
                        .sum(),
                    None => width(text),
                };
                let start = match align {
                    Align::Left => *x,
                    Align::Center => x - needs / 2.0,
                    Align::Right => x - needs,
                };
                (start, needs)
            };
            let end = clip.x + clip.w;
            let cut = (clip.x - start).max(if end < edge { start + needs - end } else { 0.0 });
            if f64::from(cut) <= self.tolerance {
                return None;
            }
            let (needs, room) = (pt(needs.into()), pt(clip.w.into()));
            let detail = format!("the text needs {needs}, there is room for {room}");
            (ProblemKind::TextCutOff, Severity::Warning, detail)
        };
        let at = place(clip, align, *x);
        let cell = self.sheet.cell(at);
        // Excel shrinks this text until it fits.
        let format = cell
            .and_then(|cell| self.model.styles.cell_xfs.get(cell.style? as usize))
            .and_then(|format| format.alignment.as_ref());
        if format.is_some_and(|alignment| alignment.shrink_to_fit) {
            return None;
        }
        let mut state = State::new();
        state.add(&(text, cell.map(|cell| &cell.formula)));
        let bounds = Rect {
            x: clip.x.into(),
            y: clip.y.into(),
            width: clip.w.into(),
            height: clip.h.into(),
        };
        Some((
            at,
            Problem::new(kind, severity, detail).bounds(bounds),
            state,
        ))
    }
}
