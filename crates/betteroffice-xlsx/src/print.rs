use std::ops::Range;

use betteroffice_fonts::{FontPolicy, resolve_digit_advance};
use ooxml_text::{FontStore, shape};
use xlsx_parse::{
    SheetPageSetup, SheetPrintRanges, SheetVisibility, SourceSheetKind, parse_header_footer,
};
use xlsx_pdf::PdfFonts;
use xlsx_render::geometry::print_metrics_for_sheet;
use xlsx_render::print_spill::{self, Spill};
use xlsx_render::{
    Align, DrawCmd, FieldContext, Margins, PaginateError, PaperSize, PrintHeadings, PrintPage,
    PrintPageBands, PrintPageHeaderFooter, compose_print_page_with_settings, paper_size_pixels,
    render_print_header_footer, track_sizes_pt, visit_print_drawings, visit_printed_cells,
    visit_styled_tracks, with_print_layout_input, worksheet_print_ranges_from_a1,
};

use super::PrintSheet;
use crate::font::FontRegistry;
use crate::{
    CellRange, CellRef, DisplayList, Error, PdfOptions, PrintMetrics, Rect, Result,
    SheetHeaderFooter, SheetId, Workbook,
};

const MAX_BAND_CELLS: u64 = 50_000;
const MAX_BAND_TEXT_BYTES: usize = 2_000_000;

#[cfg(test)]
thread_local! {
    static SPILL_MEASUREMENTS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

pub(crate) struct PrintFrame {
    pub sheet: SheetId,
    pub index: usize,
    pub paper: PaperSize,
    pub frame: DisplayList,
    pub(crate) links: Vec<Option<Rect>>,
    pub(crate) header_footer: usize,
    pub(crate) spill_edges: print_spill::Cuts,
    pub(crate) headings_omitted: bool,
}

type Page = (PrintPage, (f64, f64));

struct Plan {
    sheet: SheetId,
    prepared: PrintSheet,
    metrics: PrintMetrics,
    setup: SheetPageSetup,
    header_footer: Option<SheetHeaderFooter>,
    headings: Option<(f64, f64)>,
    margins: Margins,
    pages: Vec<Page>,
    ranges: SheetPrintRanges,
    alternate: Option<(u32, Content)>,
    spills: Vec<Spill>,
}

#[derive(Default)]
struct Content {
    last_rows: Vec<Option<u32>>,
}

impl Content {
    fn include(&mut self, at: CellRef) {
        let col = at.col as usize;
        if self.last_rows.len() <= col {
            self.last_rows.resize(col + 1, None);
        }
        self.last_rows[col] = self.last_rows[col].max(Some(at.row));
    }

    fn is_empty(&self) -> bool {
        self.last_rows.is_empty()
    }

    fn extent(&self) -> CellRange {
        let row = self.last_rows.iter().flatten().copied().max().unwrap_or(0);
        let col = self.last_rows.len().saturating_sub(1) as u32;
        CellRange::new(CellRef::new(0, 0), CellRef::new(row, col))
    }

    fn page_count(&self, pages: &[PrintPage], order: xlsx_render::PageOrder) -> usize {
        let last_col = pages.last().unwrap().cols.1;
        self.last_rows
            .iter()
            .take(last_col as usize + 1)
            .enumerate()
            .filter_map(|(col, &row)| Some((col as u32, row?)))
            .map(|(col, row)| {
                pages.partition_point(|page| match order {
                    xlsx_render::PageOrder::DownThenOver => {
                        page.cols.1 < col || (page.cols.0 <= col && page.rows.1 < row)
                    }
                    xlsx_render::PageOrder::OverThenDown => {
                        page.rows.1 < row || (page.rows.0 <= row && page.cols.1 < col)
                    }
                }) + 1
            })
            .max()
            .unwrap_or(1)
    }
}

/// Segment tree over page edges. Each node keeps its spills in sheet row order.
struct Continuations<'a> {
    edges: Vec<u32>,
    nodes: Vec<Vec<&'a Spill>>,
    last_cols: std::collections::BTreeMap<(usize, u32), u32>,
}

impl<'a> Continuations<'a> {
    fn new(pages: &[Page], spills: &'a [Spill], title_cols: Option<(u32, u32)>) -> Self {
        let mut edges = Vec::new();
        let mut last_cols = std::collections::BTreeMap::new();
        if !spills.is_empty() {
            for (page, _) in pages {
                edges.extend([page.cols.0, page.cols.1 + 1]);
                last_cols.insert((page.area_index, page.rows.0), page.cols.1);
            }
            edges.sort_unstable();
            edges.dedup();
        }
        let mut nodes = vec![Vec::new(); 2 * edges.len()];
        for spill in spills {
            if title_cols.is_some_and(|(a, b)| (a..=b).contains(&spill.at.col)) {
                continue;
            }
            let mut first = edges.len() + edges.partition_point(|&col| col <= spill.first);
            let mut past = edges.len() + edges.partition_point(|&col| col <= spill.last);
            while first < past {
                if first % 2 == 1 {
                    nodes[first].push(spill);
                    first += 1;
                }
                if past % 2 == 1 {
                    past -= 1;
                    nodes[past].push(spill);
                }
                first /= 2;
                past /= 2;
            }
        }
        Self {
            edges,
            nodes,
            last_cols,
        }
    }

    fn band(
        &self,
        range: CellRange,
        page: &PrintPage,
        area: CellRange,
        geometry: &xlsx_render::GridGeometry,
    ) -> print_spill::Band<'a> {
        let mut band = print_spill::Band::default();
        if self.edges.is_empty() || (range.start.col, range.end.col) != page.cols {
            return band;
        }
        let last_col = self.last_cols[&(page.area_index, page.rows.0)];
        let mut edges = std::collections::HashMap::new();
        for (side, edge) in [page.cols.0, page.cols.1 + 1].into_iter().enumerate() {
            if edge <= area.start.col || edge > last_col {
                continue;
            }
            let mut node = self.edges.len() + self.edges.partition_point(|&col| col < edge);
            while node > 0 {
                let entries = &self.nodes[node];
                let first = entries.partition_point(|s| s.at.row < range.start.row);
                let past = entries.partition_point(|s| s.at.row <= range.end.row);
                for &spill in &entries[first..past] {
                    if !(area.start.col..=last_col).contains(&spill.at.col) {
                        continue;
                    }
                    let cuts = edges.entry(spill.at).or_insert_with(|| {
                        if !(page.cols.0..=page.cols.1).contains(&spill.at.col) {
                            band.continuations.push(spill);
                        }
                        [f32::NEG_INFINITY, f32::INFINITY]
                    });
                    cuts[side] = spill.boundary(geometry, edge);
                }
                node /= 2;
            }
        }
        band.edges = edges.into_iter().collect();
        band.edges.sort_unstable_by_key(|(at, _)| (at.row, at.col));
        band.continuations
            .sort_unstable_by_key(|s| (s.at.row, s.at.col));
        band
    }
}

impl Workbook {
    pub(crate) fn print_images<'a>(
        &'a self,
        frame: &'a DisplayList,
    ) -> Result<xlsx_pdf::ImageMap<'a>> {
        let mut images = xlsx_pdf::ImageMap::new();
        if let Some(slot) = &self.source_package {
            let package = slot.materialize()?;
            for cmd in &frame.commands {
                if let crate::DrawCmd::Image { asset_id, .. } = cmd
                    && !images.contains_key(asset_id.as_ref())
                    && let Some(bytes) = package.part_bytes(asset_id)
                {
                    images.insert(asset_id.as_ref(), bytes);
                }
            }
        }
        Ok(images)
    }

    pub(crate) fn print_frames(
        &self,
        dpi: u32,
        options: &PdfOptions,
        mut paint: impl FnMut(PrintFrame, &FontRegistry, &SheetPageSetup) -> Result<()>,
    ) -> Result<()> {
        if let Some(sheets) = &options.sheets {
            let Some(&id) = sheets.last() else {
                return Err(Error::InvalidRequest("empty PDF sheet selection".into()));
            };
            self.sheet(id)?;
            if let Some(slot) = &self.source_package {
                let facts = slot.facts();
                for id in sheets {
                    if let Some(Some(index)) = self.preserved.origins.get(id.0 as usize)
                        && facts.source_sheet_kind(*index) != Some(SourceSheetKind::Worksheet)
                    {
                        return Err(Error::InvalidRequest(
                            "selected sheet is not a worksheet".into(),
                        ));
                    }
                }
            }
        }
        let mut fonts = self.print_fonts()?;
        let mut plans = Vec::new();
        let mut extended = Vec::new();
        let limit = options.page_limit();
        let mut count = 0;
        for i in 0..self.model.sheets.len() {
            let id = SheetId(i as u32);
            if options.sheets.as_ref().is_some_and(|s| !s.contains(&id)) {
                continue;
            }
            let Some(plan) = self.print_plan(id, options, &mut fonts)? else {
                continue;
            };
            if plan.alternate.is_some() {
                extended.push(plans.len());
            }
            count += plan.pages.len();
            plans.push(plan);
            while count > limit {
                let Some(index) = extended.pop() else {
                    return Err(Error::InvalidOperation(format!(
                        "print layout requires {count} pages (workbook limit {limit} pages)"
                    )));
                };
                let plan = &mut plans[index];
                let reserved = count - plan.pages.len();
                plan.try_alternate_width(plan.pages.len() - 1)?;
                count = reserved + plan.pages.len();
            }
        }
        if count == 0 {
            return Err(Error::InvalidOperation("no printable pages".into()));
        }
        for plan in &mut plans {
            if let Some((col, _)) = &plan.alternate
                && *col > plan.ranges.print_area[0].end.col
                && count < limit
            {
                let reserved = count - plan.pages.len();
                plan.try_alternate_width(limit - reserved)?;
                count = reserved + plan.pages.len();
            }
            plan.alternate = None;
        }
        let mut fields = FieldContext {
            page_number: 1,
            page_count: u32::try_from(count).map_err(|_| page_overflow())?,
            date: options.date.clone(),
            time: options.time.clone(),
            file_name: options.file_name.clone(),
            file_path: String::new(),
            sheet_name: String::new(),
        };
        let mut next = Some(1);
        for plan in plans {
            let sheet = self.sheet(plan.sheet)?;
            fields.sheet_name.clone_from(&sheet.name);
            if let Some(source) = &plan.header_footer {
                check_fields(source, &fields)?;
            }
            if plan.setup.use_first_page_number {
                next = Some(plan.setup.first_page_number.unwrap_or(1));
            }
            let geometry = &plan.prepared.geometry;
            let continuations =
                Continuations::new(&plan.pages, &plan.spills, plan.ranges.title_cols);
            let render_band = |page: &PrintPage, rows, cols, cuts: &mut print_spill::Cuts| {
                let (Some((top, bottom)), Some((left, right))) = (rows, cols) else {
                    return Ok(None);
                };
                if geometry.row_y(top) == geometry.row_y(bottom + 1)
                    || geometry.col_x(left) == geometry.col_x(right + 1)
                {
                    return Ok(None);
                }
                let range = CellRange::new(CellRef::new(top, left), CellRef::new(bottom, right));
                check_band(sheet, range)?;
                let area = plan.ranges.print_area[page.area_index];
                let mut band = continuations.band(range, page, area, geometry);
                let list = self.print_range(
                    plan.sheet,
                    range,
                    &plan.metrics,
                    plan.setup.grid_lines,
                    Some((&plan.prepared, &plan.setup)),
                    &mut band,
                )?;
                *cuts = band.cuts;
                Ok::<_, Error>(Some(list))
            };
            for (index, (page, repeated_size_pt)) in plan.pages.into_iter().enumerate() {
                fields.page_number = next.ok_or_else(page_overflow)?;
                next = fields.page_number.checked_add(1);
                let paper = page.paper;
                let pixels = paper_size_pixels(paper, dpi);
                if pixels.0.max(pixels.1) > crate::MAX_PIXMAP_DIM {
                    return Err(Error::InvalidOperation(
                        "PDF paper size exceeds limit".into(),
                    ));
                }
                let header_footer = plan.header_footer.as_ref().map_or_else(Vec::new, |source| {
                    render_print_header_footer(
                        &page,
                        pixels,
                        dpi,
                        plan.margins,
                        PrintPageHeaderFooter {
                            source,
                            page_index: index,
                            fields: &fields,
                            theme: &self.model.styles.theme,
                            metrics: &plan.metrics,
                        },
                    )
                    .0
                });
                let header_footer_count = header_footer.len();
                let mut cuts: [print_spill::Cuts; 4] = Default::default();
                let [corner, rows, cols, body] = &mut cuts;
                let bands = PrintPageBands {
                    corner: render_band(&page, page.repeated_rows, page.repeated_cols, corner)?,
                    title_rows: render_band(&page, page.repeated_rows, Some(page.cols), rows)?,
                    title_cols: render_band(&page, Some(page.rows), page.repeated_cols, cols)?,
                    body: render_band(&page, Some(page.rows), Some(page.cols), body)?,
                    repeated_size_pt,
                    header_footer,
                };
                xlsx_pdf::check_bands(&bands).map_err(Error::Raster)?;
                let headings = plan.headings.map(|size_pt| PrintHeadings {
                    size_pt,
                    metrics: &plan.metrics,
                    styles: &self.model.styles,
                });
                let (frame, links, edges) = compose_print_page_with_settings(
                    &page,
                    pixels,
                    dpi,
                    plan.margins,
                    bands,
                    plan.setup.black_and_white,
                    headings,
                    cuts,
                );
                self.resolve_frame_fonts(&mut fonts, &frame, FontPolicy::Fallback)?;
                paint(
                    PrintFrame {
                        sheet: plan.sheet,
                        index,
                        paper,
                        frame,
                        links,
                        header_footer: header_footer_count,
                        spill_edges: edges,
                        headings_omitted: plan.setup.headings && plan.headings.is_none(),
                    },
                    &fonts,
                    &plan.setup,
                )?;
            }
        }
        Ok(())
    }

    fn print_plan(
        &self,
        id: SheetId,
        options: &PdfOptions,
        fonts: &mut FontRegistry,
    ) -> Result<Option<Plan>> {
        let sheet = self.sheet(id)?;
        let origin = self.preserved.origins.get(id.0 as usize).copied().flatten();
        let source = match (origin, &self.source_package) {
            (Some(index), Some(slot)) => {
                let package = slot.materialize()?;
                if package.source_sheet_kind(index) != Some(SourceSheetKind::Worksheet) {
                    if options.sheets.is_none() {
                        return Ok(None);
                    }
                    return Err(Error::InvalidRequest(
                        "selected sheet is not a worksheet".into(),
                    ));
                }
                if !options.include_hidden
                    && package.source_sheet_visibility(index) != Some(SheetVisibility::Visible)
                {
                    return Ok(None);
                }
                Some((package, index))
            }
            _ => None,
        };
        let mut ranges = xlsx_parse::parse_print_ranges(&self.model.defined_names, id, &sheet.name);
        let automatic = ranges.print_area.is_empty();
        let mut shown = Content::default();
        if automatic
            || ranges.print_area.iter().any(|area| {
                area.end.row == crate::MAX_ROWS - 1 || area.end.col == crate::MAX_COLS - 1
            })
        {
            let formats = |rows: &[Range<u32>], cols: &[Range<u32>]| {
                self.print_formats(id, sheet, rows, cols, &[], true)
            };
            visit_printed_cells(&self.model, id, formats, |at| shown.include(at));
        }
        let pictures = self.sheet_pictures(id);
        let blank = options.sheets.is_none() && automatic && shown.is_empty();
        if blank && sheet.charts.is_empty() && pictures.is_empty() {
            return Ok(None);
        }
        let (setup, header_footer) = match source {
            Some((package, index)) => {
                let setup = package.source_sheet_page_setup(index).ok_or_else(|| {
                    Error::InvalidOperation("unreadable worksheet print setup".into())
                })?;
                let raw = package.source_sheet_header_footer(index).flatten();
                if raw.is_some_and(|bytes| bytes.len() > 65_536) {
                    return Err(Error::InvalidOperation(
                        "PDF header or footer too long".into(),
                    ));
                }
                (setup, raw.and_then(parse_header_footer))
            }
            None => (SheetPageSetup::default(), None),
        };
        if blank && setup.draft {
            return Ok(None);
        }
        let metrics = print_metrics_for_sheet(
            sheet,
            &self.model.styles,
            72.0,
            |family, size, bold, italic| {
                self.resolve_font_run(
                    fonts,
                    (family, bold, italic, "0123456789"),
                    FontPolicy::Fallback,
                    false,
                )?;
                measure(fonts.pdf_fonts(), family, size, bold, italic)
            },
        )?;
        if !metrics.is_valid() {
            return Err(Error::InvalidViewport);
        }
        let prepared = self.prepare_print_sheet(id, sheet, &metrics, pictures);
        let geometry = &prepared.geometry;
        let mut content = None;
        if automatic {
            if !setup.draft {
                let pictures = &prepared.pictures;
                visit_print_drawings(source, sheet, geometry, pictures, |at| shown.include(at))
                    .map_err(Error::InvalidOperation)?;
            }
            ranges.print_area.push(shown.extent());
            content = Some(shown);
        } else {
            let used = (!shown.is_empty()).then(|| shown.extent());
            let pictures = (!setup.draft).then(|| prepared.pictures.as_slice());
            ranges =
                worksheet_print_ranges_from_a1(source, sheet, geometry, used, ranges, pictures)
                    .map_err(Error::InvalidOperation)?;
        }
        let limit = options.page_limit();
        let layout = |ranges: &SheetPrintRanges, shown: Option<&Content>| {
            Layout::new(&prepared, &metrics, &setup, ranges, shown, limit)
        };
        let layout_error = |error| {
            Error::InvalidOperation(format!(
                "{error} (sheet {}, workbook limit {limit} pages)",
                sheet.name
            ))
        };
        if let Some(shown) = &mut content {
            visit_styled_tracks(sheet, &self.model.styles, ranges.print_area[0], |at| {
                shown.include(at);
            });
        }
        let base = layout(&ranges, content.as_ref()).map_err(layout_error)?;
        let mut measuring = None;
        let custom_fonts = fonts.has_application_fonts();
        let mut across_pages = SheetPrintRanges {
            title_rows: ranges.title_rows,
            ..Default::default()
        };
        if content.is_none() {
            for (page, _) in &base.pages {
                let area = ranges.print_area[page.area_index];
                if page.rows.0 == area.start.row
                    && page.cols.0 == area.start.col
                    && page.cols.1 < area.end.col
                {
                    across_pages.print_area.push(area);
                }
            }
        }
        let spills = print_spill::collect(
            &self.model,
            id,
            geometry,
            &metrics,
            content.is_none().then_some(&across_pages),
            ranges.title_cols,
            self.text_runs_lookup(&|at| self.painted_text_runs(id, at)),
            |at| {
                self.print_formats(
                    id,
                    sheet,
                    std::slice::from_ref(&(at.row..at.row + 1)),
                    std::slice::from_ref(&(at.col..at.col + 1)),
                    &[],
                    true,
                )
                .remove(&(at.row, at.col))
            },
            |command, width| self.spill_bounds(&mut measuring, custom_fonts, command, width),
        )?;
        let base_col = ranges.print_area[0].end.col;
        let layout = if let Some(shown) = &mut content
            && (spills.iter().any(|spill| spill.last > base_col)
                || (!spills.is_empty() && base.pages.iter().any(|(page, _)| page.cols.0 > 0)))
        {
            for spill in &spills {
                if spill.last > base_col {
                    shown.include(CellRef::new(spill.at.row, base_col));
                }
                shown.include(CellRef::new(spill.at.row, spill.last));
            }
            ranges.print_area[0] = shown.extent();
            let wider = ranges.print_area[0].end.col > base_col;
            if wider {
                visit_styled_tracks(sheet, &self.model.styles, ranges.print_area[0], |at| {
                    shown.include(at);
                });
            }
            match layout(&ranges, Some(shown)) {
                Err(PaginateError::TooManyPages { .. }) if wider => {
                    ranges.print_area[0].end.col = base_col;
                    layout(&ranges, Some(shown))
                }
                result => result,
            }
            .map_err(layout_error)?
        } else {
            base
        };
        let alternate = content
            .filter(|_| ranges.print_area[0].end.col > base_col && layout.pages.len() > 1)
            .map(|shown| (base_col, shown));
        Ok(Some(Plan {
            sheet: id,
            prepared,
            metrics,
            setup,
            header_footer,
            headings: layout.headings,
            margins: layout.margins,
            pages: layout.pages,
            ranges,
            alternate,
            spills,
        }))
    }

    fn spill_bounds(
        &self,
        registry: &mut Option<FontRegistry>,
        custom_fonts: bool,
        command: &DrawCmd,
        max_width: f32,
    ) -> Result<(f32, f32)> {
        #[cfg(test)]
        SPILL_MEASUREMENTS.set(SPILL_MEASUREMENTS.get() + 1);
        let DrawCmd::Text {
            x,
            align,
            text,
            clip,
            font_family,
            font_size,
            bold,
            italic,
            number_format,
            runs,
            ..
        } = command
        else {
            unreachable!()
        };
        let bounds = |width: f32| match align {
            Align::Left => (*x, x + width),
            Align::Center => (x - width / 2.0, x + width / 2.0),
            Align::Right => (x - width, *x),
        };
        let largest = runs
            .iter()
            .filter_map(|run| run.font_size)
            .fold(*font_size, f32::max);
        let (left, right) = bounds(text.len() as f32 * largest * (2.0 * 96.0 / 72.0));
        if !custom_fonts && number_format.is_none() && left >= 0.0 && right <= clip.w {
            return Ok((left, right));
        }
        let fonts = match registry {
            Some(fonts) => fonts,
            None => registry.insert(self.print_fonts()?),
        };
        let mut resolve = |family: &str, bold, italic, text: &str| {
            self.resolve_font_run(
                fonts,
                (family, bold, italic, text),
                FontPolicy::Fallback,
                false,
            )
        };
        if let Some(pieces) = xlsx_render::run_pieces(command) {
            for piece in &pieces {
                resolve(
                    piece.font_family.as_deref().unwrap_or("Calibri"),
                    piece.bold,
                    piece.italic,
                    &text[piece.range.clone()],
                )?;
            }
            let mut width = 0.0;
            for piece in &pieces {
                #[cfg(feature = "raster")]
                let start = piece.range.start;
                width += print_spill::bounded_width(
                    &text[piece.range.clone()],
                    max_width - width,
                    piece.font_size,
                    |prefix| {
                        #[cfg(feature = "raster")]
                        {
                            let part = xlsx_render::TextPiece {
                                range: start..start + prefix.len(),
                                ..piece.clone()
                            };
                            fonts.fonts().measure_in_line(text, &pieces, &part)
                        }
                        #[cfg(not(feature = "raster"))]
                        {
                            fonts.pdf_fonts().measure(
                                piece.font_family.as_deref().unwrap_or("Calibri"),
                                piece.bold,
                                piece.italic,
                                prefix,
                                piece.font_size,
                            )
                        }
                    },
                );
                if width >= max_width {
                    break;
                }
            }
            return Ok(bounds(width));
        }
        let family = font_family.as_deref().unwrap_or("Calibri");
        resolve(family, *bold, *italic, text)?;
        let width = |part: &str| {
            print_spill::bounded_width(part, max_width, *font_size, |prefix| {
                fonts
                    .pdf_fonts()
                    .measure(family, *bold, *italic, prefix, *font_size)
            })
        };
        if let Some(layout) = number_format {
            let mut start = clip.w;
            let mut end = 0.0_f32;
            xlsx_render::number_format::paint_number_format_with_limit(
                text,
                layout,
                *align,
                None,
                32_767,
                width,
                |part, x| {
                    start = start.min(x);
                    end = end.max(x + width(part));
                },
            );
            return Ok((start, end));
        }
        Ok(bounds(width(text)))
    }
}

impl Plan {
    fn try_alternate_width(&mut self, limit: usize) -> Result<()> {
        let Some((col, content)) = self.alternate.take() else {
            return Ok(());
        };
        let mut ranges = self.ranges.clone();
        ranges.print_area[0].end.col = col;
        match Layout::new(
            &self.prepared,
            &self.metrics,
            &self.setup,
            &ranges,
            Some(&content),
            limit,
        ) {
            Ok(layout) => {
                self.alternate = Some((self.ranges.print_area[0].end.col, content));
                self.pages = layout.pages;
                self.headings = layout.headings;
                self.ranges = ranges;
            }
            Err(PaginateError::TooManyPages { .. }) => {}
            Err(error) => return Err(Error::InvalidOperation(error.to_string())),
        }
        Ok(())
    }
}

struct Layout {
    pages: Vec<Page>,
    headings: Option<(f64, f64)>,
    margins: Margins,
}

impl Layout {
    fn new(
        prepared: &PrintSheet,
        metrics: &PrintMetrics,
        setup: &SheetPageSetup,
        ranges: &SheetPrintRanges,
        content: Option<&Content>,
        limit: usize,
    ) -> std::result::Result<Self, PaginateError> {
        let geometry = &prepared.geometry;
        let last_row = ranges
            .print_area
            .iter()
            .map(|area| area.end.row)
            .chain(ranges.title_rows.map(|(_, last)| last))
            .max()
            .unwrap_or(0);
        let last_col = ranges
            .print_area
            .iter()
            .map(|area| area.end.col)
            .chain(ranges.title_cols.map(|(_, last)| last))
            .max()
            .unwrap_or(0);
        if super::validate_cell_ref(CellRef::new(last_row, last_col)).is_err() {
            return Err(PaginateError::TracksTooShort);
        }
        let rows = track_sizes_pt((0..=last_row + 1).map(|row| geometry.row_y(row)));
        let cols = track_sizes_pt((0..=last_col + 1).map(|col| geometry.col_x(col)));
        // Content reaches both axes' last bands, so fewer than half the pages can trail it.
        let bound = if content.is_some() { 2 * limit } else { limit };
        let (pages, margins, headings, order) =
            with_print_layout_input(setup, ranges, &rows, &cols, bound, |mut input| {
                if let Some((width, height)) = &mut input.headings {
                    let digits = (last_row + 1).ilog10() + 1;
                    let label = f64::from(metrics.max_digit_width) * f64::from(digits);
                    let line = f64::from(metrics.font_ascent + metrics.font_descent);
                    *width = width.max(label + 5.0);
                    *height = height.max(line + 2.0);
                }
                (
                    input.paginate_for_pdf(),
                    input.margins,
                    input.headings,
                    input.page_order,
                )
            });
        let limit = limit as u64;
        let mut pages = pages.map_err(|error| match error {
            PaginateError::TooManyPages { pages, .. } => {
                PaginateError::TooManyPages { pages, limit }
            }
            error => error,
        })?;
        if let Some(content) = content {
            pages.truncate(content.page_count(&pages, order));
            let count = pages.len() as u64;
            if count > limit {
                return Err(PaginateError::TooManyPages {
                    pages: count,
                    limit,
                });
            }
        }
        let pages = pages
            .into_iter()
            .map(|page| {
                let repeated = (
                    repeated_size(&cols, page.repeated_cols),
                    repeated_size(&rows, page.repeated_rows),
                );
                (page, repeated)
            })
            .collect();
        Ok(Self {
            headings,
            margins,
            pages,
        })
    }
}

fn check_band(sheet: &crate::Sheet, range: CellRange) -> Result<()> {
    let rows = super::visible_count(range.start.row..range.end.row + 1, |r| {
        sheet.hidden_row_spans(r)
    });
    let cols = super::visible_count(range.start.col..range.end.col + 1, |c| {
        sheet.hidden_col_spans(c)
    });
    let cells = rows.saturating_mul(cols);
    if cells > MAX_BAND_CELLS {
        return Err(Error::DisplayTooLarge {
            cells,
            max: MAX_BAND_CELLS,
        });
    }
    let mut text = 0usize;
    for (at, cell) in sheet.cells_in_range(range) {
        if let crate::CellValue::Text { value } = &cell.value
            && !sheet.row_hidden(at.row)
            && !sheet.col_hidden(at.col)
        {
            text = text.saturating_add(value.len());
            if text > MAX_BAND_TEXT_BYTES {
                return Err(Error::InvalidOperation(
                    "PDF band text limit exceeded".into(),
                ));
            }
        }
    }
    Ok(())
}

fn check_fields(source: &SheetHeaderFooter, fields: &FieldContext) -> Result<()> {
    let field_size = [
        fields.file_name.len(),
        fields.sheet_name.len(),
        fields.date.len(),
        fields.time.len(),
        20,
    ]
    .into_iter()
    .max()
    .unwrap_or_default();
    for pair in [
        Some(&source.odd),
        source.even.as_ref(),
        source.first.as_ref(),
    ]
    .into_iter()
    .flatten()
    {
        for text in [&pair.header, &pair.footer].into_iter().flatten() {
            let extra = text.raw.matches('&').count().saturating_mul(field_size);
            if text.raw.len().saturating_add(extra) > 65_536 {
                return Err(Error::InvalidOperation(
                    "PDF header or footer too long".into(),
                ));
            }
        }
    }
    Ok(())
}

fn page_overflow() -> Error {
    Error::InvalidOperation("printed page number exceeds u32".into())
}

fn repeated_size(tracks: &[f64], band: Option<(u32, u32)>) -> f64 {
    band.map_or(0.0, |(first, last)| {
        tracks[first as usize..=last as usize].iter().sum()
    })
}

fn measure(
    fonts: &PdfFonts,
    family: &str,
    size: f32,
    bold: bool,
    italic: bool,
) -> Result<(f32, f32, f32)> {
    let font_error = |error: ooxml_text::FontError| Error::Raster(error.to_string());
    let mut store = FontStore::new();
    let id = store
        .register_slice(fonts.print_font_data(family, bold, italic))
        .map_err(font_error)?;
    let metrics = store.metrics(id).map_err(font_error)?;
    let scale = size / f32::from(metrics.units_per_em);
    let width = if let Some(advance) = resolve_digit_advance(family, bold, italic) {
        advance as f32 * size
    } else {
        let mut width = 0.0_f32;
        for digit in "0123456789".chars() {
            let glyphs =
                shape(&store, id, digit.encode_utf8(&mut [0; 4]), size, &[]).map_err(font_error)?;
            width = width.max(glyphs.iter().map(|glyph| glyph.x_advance).sum());
        }
        width
    };
    Ok((
        width,
        f32::from(metrics.hhea_ascender).max(0.0) * scale,
        -f32::from(metrics.hhea_descender).min(0.0) * scale,
    ))
}

#[test]
fn large_print_band_is_rejected_before_rendering() {
    let sheet = crate::Sheet::new("Data");
    let range = CellRange::parse_a1("A1:Z2000").unwrap();
    assert!(matches!(
        check_band(&sheet, range),
        Err(Error::DisplayTooLarge { .. })
    ));
}

#[cfg(test)]
fn plan_for(model: crate::WorkbookModel) -> Plan {
    let book = Workbook::from_model(model).unwrap();
    let mut fonts = book.print_fonts().unwrap();
    book.print_plan(SheetId(0), &PdfOptions::default().max_pages(10), &mut fonts)
        .unwrap()
        .unwrap()
}

#[test]
fn styled_table_prints_its_empty_body_through_the_last_visible_track() {
    let mut sheet = crate::Sheet::new("Data");
    sheet.row_heights.insert(60, 0.0);
    sheet.col_widths.insert(4, 0.0);
    let mut model = crate::WorkbookModel::default();
    let style =
        xlsx_model::table_style::created_table_style("TableStyleMedium2", &model.styles).unwrap();
    model.tables.push(xlsx_model::Table {
        name: "Table1".into(),
        sheet: SheetId(0),
        range: CellRange::parse_a1("A1:E61").unwrap(),
        header_rows: 1,
        totals_rows: 0,
        columns: ["A", "B", "C", "D", "E"].map(String::from).to_vec(),
        style,
        filtered: false,
        created: None,
    });
    model.sheets.push(sheet);
    let plan = plan_for(model);
    assert_eq!(plan.pages.len(), 2);
    assert_eq!(plan.pages[1].0.rows.1, 59);
    assert_eq!(plan.pages[1].0.cols, (0, 3));
}

#[cfg(test)]
fn conditional_plan(sqref: &str, formula: &str, stored: bool) -> Plan {
    let mut model = crate::WorkbookModel::default();
    let mut sheet = crate::Sheet::new("Data");
    if stored {
        sheet.set_cell(
            CellRef::new(2, 1),
            crate::Cell {
                value: crate::CellValue::Number { value: 1.0 },
                ..Default::default()
            },
        );
        let mut format = model.styles.cell_format(None);
        format.font.bold = true;
        sheet.set_cell(
            CellRef::new(99, 5),
            crate::Cell {
                style: model.styles.intern_cell_format(&format).unwrap(),
                ..Default::default()
            },
        );
    }
    sheet
        .conditional_formats
        .push(crate::ConditionalFormatting {
            sqref: sqref.into(),
            rules: vec![crate::ConditionalFormatRule {
                id: "rule1".into(),
                rule_type: "expression".into(),
                operator: None,
                formulas: vec![formula.into()],
                priority: 1,
                dxf_id: None,
                format: crate::DifferentialFormat {
                    fill: Some("#00ff00".into()),
                    ..Default::default()
                },
                raw_xml: None,
            }],
        });
    model.sheets.push(sheet);
    plan_for(model)
}

#[test]
fn alternate_empty_rows_print_up_to_the_last_matching_row() {
    let plan = conditional_plan("A1:F61", "MOD(ROW(),2)=0", false);
    assert_eq!(plan.pages.len(), 2);
    assert_eq!(plan.pages[1].0.rows.1, 59);
    assert_eq!(plan.pages[1].0.cols, (0, 5));
}

#[test]
fn broad_rules_and_unmatched_stored_blanks_do_not_extend_the_page() {
    for sqref in ["A:F", "A1:F1048576", "A1:XFD100", "A1:F10000"] {
        let plan = conditional_plan(sqref, "MOD(ROW(),2)=0", true);
        assert_eq!(plan.pages.len(), 1);
        assert_eq!(plan.pages[0].0.rows, (0, 2));
        assert_eq!(plan.pages[0].0.cols, (0, 1));
    }
    let plan = conditional_plan("A1:F100", "1=0", true);
    assert_eq!(plan.pages.len(), 1);
    assert_eq!(plan.pages[0].0.rows, (0, 2));
}

#[test]
fn a_new_sheet_clamps_whole_columns_and_rows_to_its_content() {
    let mut sheet = crate::Sheet::new("Data");
    sheet.set_cell(
        CellRef::new(6, 1),
        crate::Cell {
            value: crate::CellValue::Number { value: 1.0 },
            ..Default::default()
        },
    );
    let mut model = crate::WorkbookModel::default();
    model.sheets.push(sheet);
    model.defined_names.push(crate::DefinedName {
        name: "_xlnm.Print_Area".into(),
        local_sheet: Some(SheetId(0)),
        formula: "Data!$A:$B,Data!$3:$4".into(),
        hidden: false,
    });
    let plan = plan_for(model);
    assert_eq!(plan.pages.len(), 2);
    assert_eq!(plan.pages[0].0.rows, (0, 6));
    assert_eq!(plan.pages[0].0.cols, (0, 1));
    assert_eq!(plan.pages[1].0.rows, (2, 3));
    assert_eq!(plan.pages[1].0.cols, (0, 1));
}

#[test]
fn shared_print_geometry_matches_standalone_ranges_with_titles_and_merges() {
    use xlsx_render::compose_print_page_with_links;
    use xlsx_render::geometry::{geometry_counters, reset_geometry_counters};

    let parts = [
        (
            "xl/workbook.xml".into(),
            br#"<workbook><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
                <definedNames>
                  <definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1,Data!$A:$A</definedName>
                </definedNames></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            br#"<Relationships><Relationship Id="rId1"
                Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
                Target="worksheets/sheet1.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".into(),
            br#"<worksheet><sheetData>
                  <row r="1" ht="24" customHeight="1"><c r="A1"><v>1</v></c><c r="C1"><v>2</v></c></row>
                  <row r="2"><c r="B2"><v>3</v></c></row>
                  <row r="3"><c r="A3"><v>4</v></c></row>
                  <row r="4"><c r="D4"><v>5</v></c></row>
                  <row r="5" hidden="1"></row>
                </sheetData>
                <mergeCells><mergeCell ref="C1:D1"/><mergeCell ref="A3:A4"/></mergeCells>
                <hyperlinks><hyperlink ref="A1" location="Data!D4"/></hyperlinks>
                <printOptions gridLines="1"/>
                <rowBreaks><brk id="2" man="1"/></rowBreaks>
                <colBreaks><brk id="2" man="1"/></colBreaks></worksheet>"#.to_vec(),
        ),
    ];
    let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let sheet = SheetId(0);
    let dpi = 144;
    assert_eq!(workbook.sheet(sheet).unwrap().merges.len(), 2);
    reset_geometry_counters();
    let mut frames = Vec::new();
    let options = PdfOptions::default().sheets([sheet]);
    workbook
        .print_frames(dpi, &options, |page, _, _| {
            frames.push(page);
            Ok(())
        })
        .unwrap();
    assert_eq!(geometry_counters().0, 1);
    assert_eq!(frames.len(), 4);

    let mut fonts = workbook.print_fonts().unwrap();
    let plan = workbook
        .print_plan(sheet, &options, &mut fonts)
        .unwrap()
        .unwrap();
    assert_eq!(plan.pages.len(), frames.len());
    assert_eq!(plan.pages[3].0.repeated_rows, Some((0, 0)));
    assert_eq!(plan.pages[3].0.repeated_cols, Some((0, 0)));
    let band = |rows: Option<(u32, u32)>, cols: Option<(u32, u32)>| {
        let (top, bottom) = rows?;
        let (left, right) = cols?;
        let range = CellRange::new(CellRef::new(top, left), CellRef::new(bottom, right));
        let frame = workbook
            .print_display_list(sheet, range, &plan.metrics, plan.setup.grid_lines)
            .unwrap();
        assert_eq!(frame.grid.hidden_row_spans, [(4, 4)]);
        Some(frame)
    };
    for (actual, (page, repeated_size_pt)) in frames.iter().zip(&plan.pages) {
        let bands = PrintPageBands {
            corner: band(page.repeated_rows, page.repeated_cols),
            title_rows: band(page.repeated_rows, Some(page.cols)),
            title_cols: band(Some(page.rows), page.repeated_cols),
            body: band(Some(page.rows), Some(page.cols)),
            repeated_size_pt: *repeated_size_pt,
            ..Default::default()
        };
        let pixels = paper_size_pixels(page.paper, dpi);
        let (expected, links) =
            compose_print_page_with_links(page, pixels, dpi, plan.margins, bands);
        assert!(links.iter().any(Option::is_some));
        assert_eq!(actual.frame, expected);
        assert_eq!(actual.links, links);
    }
}

#[cfg(test)]
mod settings {
    use super::*;

    fn book(sheet: &str, names: &str) -> Workbook {
        book_with_parts(sheet, names, Vec::new())
    }

    fn book_with_parts(sheet: &str, names: &str, mut parts: Vec<(String, Vec<u8>)>) -> Workbook {
        parts.extend([
            (
                "xl/workbook.xml".into(),
                format!(
                    r#"<workbook><sheets><sheet name="Data" sheetId="1" r:id="r1"/></sheets>
                        <definedNames>{names}</definedNames></workbook>"#
                )
                .into_bytes(),
            ),
            (
                "xl/_rels/workbook.xml.rels".into(),
                br#"<Relationships>
                    <Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                    <Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                </Relationships>"#.to_vec(),
            ),
            (
                "xl/styles.xml".into(),
                br#"<styleSheet>
                    <numFmts count="1"><numFmt numFmtId="164" formatCode=";;;"/></numFmts>
                    <fonts count="2"><font><name val="Arial"/><sz val="10"/></font>
                        <font><color rgb="FFFF0000"/></font></fonts>
                    <fills count="2"><fill><patternFill patternType="none"/></fill>
                        <fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill></fills>
                    <borders count="2"><border/><border><bottom style="thin"><color rgb="FF0000FF"/></bottom></border></borders>
                    <cellXfs count="11"><xf fontId="0"/><xf fontId="1" fillId="1" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/>
                        <xf fontId="0" applyAlignment="1"><alignment horizontal="center"/></xf>
                        <xf fontId="0" applyAlignment="1"><alignment horizontal="right"/></xf>
                        <xf fontId="0" applyAlignment="1"><alignment wrapText="1"/></xf>
                        <xf fontId="0" applyAlignment="1"><alignment shrinkToFit="1"/></xf>
                        <xf fontId="0" applyAlignment="1"><alignment textRotation="45"/></xf>
                        <xf fontId="0" applyAlignment="1"><alignment textRotation="255"/></xf>
                        <xf numFmtId="164" applyNumberFormat="1"/>
                        <xf borderId="1" applyBorder="1"/>
                        <xf fillId="1" applyFill="1"/>
                    </cellXfs>
                    <dxfs count="2"><dxf><font><b/><color rgb="FFFF0000"/></font></dxf><dxf>
                        <font><b/><i/><color rgb="FFFF0000"/></font>
                        <fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill>
                    </dxf></dxfs>
                </styleSheet>"#.to_vec(),
            ),
            (
                "xl/worksheets/sheet1.xml".into(),
                format!("<worksheet>{sheet}</worksheet>").into_bytes(),
            ),
        ]);
        Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
    }

    fn frames(book: &Workbook) -> Vec<DisplayList> {
        let mut frames = Vec::new();
        book.print_frames(72, &PdfOptions::default(), |page, _, _| {
            frames.push(page.frame);
            Ok(())
        })
        .unwrap();
        frames
    }

    fn texts(frame: &DisplayList) -> Vec<&str> {
        frame
            .commands
            .iter()
            .filter_map(|cmd| match cmd {
                DrawCmd::Text { text, .. } => Some(text.as_ref()),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn trailing_pages_follow_print_order_and_ignore_titles_headings_and_gridlines() {
        let names = r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1,Data!$A:$A</definedName>"#;
        for (order, count, last) in [("downThenOver", 4, "77"), ("overThenDown", 5, "33")] {
            let workbook = book(
                &format!(
                    r#"<sheetData>
                        <row r="1"><c r="A1"><v>11</v></c><c r="G1"><v>77</v></c></row>
                        <row r="2"><c r="A2"><v>22</v></c></row>
                        <row r="3"><c r="A3"><v>33</v></c></row>
                    </sheetData>
                    <printOptions headings="1" gridLines="1"/>
                    <pageSetup pageOrder="{order}"/>
                    <rowBreaks><brk id="1" man="1"/><brk id="2" man="1"/></rowBreaks>
                    <colBreaks><brk id="6" man="1"/></colBreaks>"#
                ),
                names,
            );
            let pages = frames(&workbook);
            assert_eq!(pages.len(), count);
            assert!(texts(pages.last().unwrap()).contains(&last));
            let options = PdfOptions::default().max_pages(count);
            assert_eq!(
                workbook.export_pdf(&options).unwrap().page_sources.len(),
                count
            );
            assert!(workbook.export_pdf(&options.max_pages(count - 1)).is_err());
        }
    }

    #[test]
    fn over_limit_sheet_never_measures_its_shared_long_label() {
        let mut workbook = book("<sheetData/>", "");
        workbook.model.styles.num_fmts = vec![(164, format!(";;;\"{}\"", "W".repeat(32_767)))];
        let cell = xlsx_model::Cell {
            value: crate::CellValue::Text { value: "x".into() },
            style: Some(8),
            ..Default::default()
        };
        assert_eq!(
            xlsx_render::display_text(&workbook.model.styles, workbook.model.date_system, &cell)
                .len(),
            32_767
        );
        for row in 0..50_000 {
            workbook.model.sheets[0].set_cell(CellRef::new(row, 0), cell.clone());
        }
        SPILL_MEASUREMENTS.set(0);
        assert!(matches!(
            workbook.export_pdf(&PdfOptions::default().max_pages(1)),
            Err(Error::InvalidOperation(message)) if message.starts_with("print layout requires")
        ));
        assert_eq!(SPILL_MEASUREMENTS.get(), 0);
    }

    #[test]
    fn a_single_cell_area_never_measures_neighbouring_text() {
        let long = "W".repeat(32_767);
        let workbook = book(
            &format!(
                r#"<sheetData>
                    <row r="1"><c r="A1"><v>7</v></c><c r="B1" t="inlineStr"><is><t>{long}</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>{long}</t></is></c></row>
                </sheetData>"#
            ),
            r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$A$1</definedName>"#,
        );
        SPILL_MEASUREMENTS.set(0);
        assert_eq!(frames(&workbook).len(), 1);
        assert_eq!(SPILL_MEASUREMENTS.get(), 0);
    }

    #[test]
    fn narrow_layout_ignores_styled_columns_outside_its_width() {
        let workbook = book(
            &format!(
                r#"<cols><col min="10" max="10" width="9" style="9"/></cols>
                <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>{}</t></is></c></row>
                    <row r="2"><c r="B2"><v>7</v></c></row>
                    <row r="6"><c r="A6"><v>9</v></c></row>
                </sheetData>
                <rowBreaks><brk id="2" man="1"/><brk id="3" man="1"/>
                    <brk id="4" man="1"/><brk id="5" man="1"/></rowBreaks>
                <colBreaks><brk id="1" man="1"/><brk id="2" man="1"/></colBreaks>"#,
                "W".repeat(160)
            ),
            "",
        );
        let pdf = workbook
            .export_pdf(&PdfOptions::default().max_pages(6))
            .unwrap();
        assert_eq!(pdf.page_sources.len(), 6);
    }

    #[test]
    fn a_hidden_value_at_m85_keeps_all_four_pages() {
        let pages = frames(&book(
            r#"<sheetFormatPr defaultRowHeight="12"/>
                <cols><col min="1" max="13" width="6" customWidth="1"/></cols>
                <sheetData>
                    <row r="1"><c r="A1"><v>1</v></c></row>
                    <row r="85"><c r="M85" s="8"><v>5</v></c></row>
                </sheetData>
                <rowBreaks><brk id="42" man="1"/></rowBreaks>
                <colBreaks><brk id="7" man="1"/></colBreaks>"#,
            "",
        ));
        assert_eq!(pages.len(), 4);
        assert_eq!(texts(&pages[0]), ["1"]);
        assert!(pages[1..].iter().all(|page| texts(page).is_empty()));
    }

    #[test]
    fn explicitly_selected_empty_sheet_keeps_one_page() {
        let workbook = book(
            r#"<sheetData/><rowBreaks><brk id="1" man="1"/></rowBreaks>"#,
            "",
        );
        let options = PdfOptions::default().sheets([SheetId(0)]).max_pages(1);
        assert_eq!(
            workbook.export_pdf(&options).unwrap().page_sources,
            [(SheetId(0), 0)]
        );
    }

    #[test]
    fn explicit_area_keeps_blank_pages_at_the_end() {
        let pages = frames(&book(
            r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
                <rowBreaks><brk id="1" man="1"/></rowBreaks>
                <colBreaks><brk id="1" man="1"/></colBreaks>"#,
            r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$2</definedName>"#,
        ));
        assert_eq!(pages.len(), 4);
        assert!(pages[1..].iter().all(|page| texts(page).is_empty()));
    }

    #[test]
    fn formatted_cells_merges_and_links_can_end_the_printout() {
        for (cell, extra, count) in [
            (r#"<c r="C2" s="9"/>"#, "", 5),
            (r#"<c r="C2" s="10"/>"#, "", 5),
            // The first rule changes only the font, which an empty cell does not show.
            (
                r#"<c r="C2" s="2"/>"#,
                r#"<conditionalFormatting sqref="C2"><cfRule type="expression" dxfId="0" priority="1"><formula>1=1</formula></cfRule></conditionalFormatting>"#,
                4,
            ),
            (
                r#"<c r="C2" s="2"/>"#,
                r#"<conditionalFormatting sqref="C2"><cfRule type="expression" dxfId="1" priority="1"><formula>1=1</formula></cfRule></conditionalFormatting>"#,
                5,
            ),
            (
                r#"<c r="B2"><v>5</v></c>"#,
                r#"<mergeCells><mergeCell ref="B2:C2"/></mergeCells>"#,
                5,
            ),
            (
                "",
                r#"<hyperlinks><hyperlink ref="C2" location="Data!A1"/></hyperlinks>"#,
                5,
            ),
        ] {
            let pages = frames(&book(
                &format!(
                    r#"<sheetData>
                        <row r="1"><c r="C1"><v>1</v></c></row>
                        <row r="2">{cell}</row>
                        <row r="3"><c r="A3"><v>3</v></c><c r="C3" s="2"/></row>
                    </sheetData>{extra}
                    <rowBreaks><brk id="1" man="1"/><brk id="2" man="1"/></rowBreaks>
                    <colBreaks><brk id="2" man="1"/></colBreaks>"#
                ),
                "",
            ));
            assert_eq!(pages.len(), count, "{cell} {extra}");
        }
    }

    #[test]
    fn a_formatted_column_or_row_keeps_the_pages_it_shows_on() {
        for (cols, row, count) in [
            ("", "", 4),
            (
                r#"<cols><col min="3" max="3" width="9" style="9"/></cols>"#,
                "",
                6,
            ),
            (
                r#"<cols><col min="3" max="3" width="9" style="2"/></cols>"#,
                "",
                4,
            ),
            (
                r#"<cols><col min="4" max="9" width="9" style="9"/></cols>"#,
                "",
                4,
            ),
            (
                r#"<cols><col min="3" max="3" width="9" style="9"/>
                    <col min="3" max="3" width="9" style="2"/></cols>"#,
                "",
                4,
            ),
            ("", r#" s="10" customFormat="1""#, 5),
        ] {
            let pages = frames(&book(
                &format!(
                    r#"{cols}<sheetData>
                        <row r="1"><c r="A1"><v>1</v></c><c r="C1"><v>3</v></c></row>
                        <row r="2"{row}/>
                        <row r="3"><c r="A3"><v>5</v></c></row>
                    </sheetData>
                    <rowBreaks><brk id="1" man="1"/><brk id="2" man="1"/></rowBreaks>
                    <colBreaks><brk id="2" man="1"/></colBreaks>"#
                ),
                "",
            ));
            assert_eq!(pages.len(), count, "{cols}{row}");
        }
    }

    #[test]
    fn drawings_keep_the_last_page_they_overlap() {
        for object in [
            r#"<xdr:pic><xdr:blipFill><a:blip r:embed="img"/></xdr:blipFill></xdr:pic>"#,
            r#"<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="chart"/></a:graphicData></a:graphic></xdr:graphicFrame>"#,
            "<xdr:sp/>",
        ] {
            let drawing = format!(
                r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                    <xdr:twoCellAnchor>
                        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                        <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                        {object}<xdr:clientData/>
                    </xdr:twoCellAnchor>
                </xdr:wsDr>"#
            );
            let workbook = book_with_parts(
                r#"<sheetData><row r="3"><c r="A3"><v>3</v></c></row></sheetData>
                    <rowBreaks><brk id="1" man="1"/><brk id="2" man="1"/></rowBreaks>
                    <colBreaks><brk id="2" man="1"/></colBreaks>
                    <drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="draw"/>"#,
                "",
                vec![
                    (
                        "xl/worksheets/_rels/sheet1.xml.rels".into(),
                        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                            <Relationship Id="draw" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                        </Relationships>"#.to_vec(),
                    ),
                    ("xl/drawings/drawing1.xml".into(), drawing.into_bytes()),
                    (
                        "xl/drawings/_rels/drawing1.xml.rels".into(),
                        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                            <Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                            <Relationship Id="chart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
                        </Relationships>"#.to_vec(),
                    ),
                    (
                        "xl/charts/chart1.xml".into(),
                        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#.to_vec(),
                    ),
                ],
            );
            let mut fonts = workbook.print_fonts().unwrap();
            let plan = workbook
                .print_plan(SheetId(0), &PdfOptions::default().max_pages(6), &mut fonts)
                .unwrap()
                .unwrap();
            assert_eq!(plan.pages.len(), 5, "{object}");
            assert_eq!(plan.pages[4].0.rows, (1, 1));
            assert_eq!(plan.pages[4].0.cols, (2, 2));
        }
    }

    #[test]
    fn spills_extend_the_last_column_and_cross_breaks_in_both_directions() {
        let pages = frames(&book(
            r#"<cols><col min="1" max="4" width="2" customWidth="1"/></cols>
                <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>LEFTWWWWWWWW</t></is></c></row>
                    <row r="2"><c r="B2" s="2" t="inlineStr"><is><t>CENTREWWWWWWWW</t></is></c></row>
                    <row r="3"><c r="C3" s="3" t="inlineStr"><is><t>RIGHTWWWWWWWW</t></is></c></row>
                </sheetData>
                <colBreaks><brk id="1" man="1"/><brk id="2" man="1"/><brk id="3" man="1"/></colBreaks>"#,
            "",
        ));
        assert_eq!(pages.len(), 4);
        for (page, frame) in pages.iter().enumerate() {
            let mut labels = texts(frame);
            labels.sort_unstable();
            let mut expected = vec!["CENTREWWWWWWWW", "LEFTWWWWWWWW"];
            if page < 3 {
                expected.push("RIGHTWWWWWWWW");
            }
            assert_eq!(labels, expected);
            for command in &frame.commands {
                if let DrawCmd::Text { x, clip, align, .. } = command {
                    match align {
                        Align::Left if page > 0 => assert!(*x < clip.x),
                        Align::Right if page < 2 => assert!(*x > clip.x + clip.w),
                        Align::Center if page == 0 => assert!(*x > clip.x + clip.w),
                        Align::Center if page > 1 => assert!(*x < clip.x),
                        _ => {}
                    }
                }
            }
        }
    }

    #[test]
    fn spills_cross_hidden_columns_but_stop_before_labels_values_and_merges() {
        let pages = frames(&book(
            r#"<cols><col min="1" max="1" width="2" customWidth="1"/>
                <col min="2" max="2" hidden="1"/><col min="3" max="5" width="2" customWidth="1"/></cols>
                <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>VALUEWWWW</t></is></c><c r="D1"><v>7</v></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>LINKWWWW</t></is></c></row>
                    <row r="3"><c r="A3" t="inlineStr"><is><t>MERGEWWWW</t></is></c></row>
                    <row r="4"><c r="A4" t="inlineStr"><is><t>OPENWWWW</t></is></c></row>
                    <row r="5"><c r="A5" s="4" t="inlineStr"><is><t>WRAPPED</t></is></c></row>
                    <row r="6"><c r="A6" s="5" t="inlineStr"><is><t>SHRINK</t></is></c></row>
                    <row r="7"><c r="A7" s="6" t="inlineStr"><is><t>ROTATE</t></is></c></row>
                    <row r="8"><c r="A8" s="7" t="inlineStr"><is><t>STACKED</t></is></c></row>
                    <row r="9"><c r="A9"><v>123456789</v></c></row>
                    <row r="10"><c r="A10" t="e"><v>#DIV/0!</v></c></row>
                </sheetData>
                <mergeCells><mergeCell ref="D3:E3"/></mergeCells>
                <hyperlinks><hyperlink ref="D2" location="Data!A1" display="X"/></hyperlinks>
                <colBreaks><brk id="2" man="1"/><brk id="3" man="1"/></colBreaks>"#,
            "",
        ));
        assert_eq!(pages.len(), 3);
        assert_eq!(
            texts(&pages[1]),
            ["VALUEWWWW", "LINKWWWW", "MERGEWWWW", "OPENWWWW"]
        );
        let mut last = texts(&pages[2]);
        last.sort_unstable();
        assert_eq!(last, ["7", "OPENWWWW", "X"]);
    }

    #[test]
    fn a_long_title_in_a_repeated_column_adds_no_page() {
        let pages = |names| {
            let book = book(
                r#"<cols><col min="1" max="4" width="2" customWidth="1"/></cols>
                    <sheetData>
                        <row r="1"><c r="A1" t="inlineStr"><is><t>TITLEWWWWWWWW</t></is></c></row>
                        <row r="2"><c r="A2"><v>1</v></c></row>
                    </sheetData>
                    <colBreaks><brk id="1" man="1"/><brk id="2" man="1"/></colBreaks>"#,
                names,
            );
            frames(&book).len()
        };
        assert_eq!(pages(""), 3);
        let titles =
            r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A</definedName>"#;
        assert_eq!(pages(titles), 1);
    }

    #[test]
    fn explicit_area_contains_spills_and_repeated_columns_keep_their_own_text() {
        let pages = frames(&book(
            r#"<cols><col min="1" max="5" width="2" customWidth="1"/></cols>
                <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>TITLEWWWW</t></is></c></row>
                    <row r="2"><c r="C2" t="inlineStr"><is><t>BODYWWWW</t></is></c></row>
                    <row r="3"><c r="E3" s="3" t="inlineStr"><is><t>OUTSIDE</t></is></c></row>
                </sheetData>
                <conditionalFormatting sqref="C2">
                    <cfRule type="expression" dxfId="0" priority="1"><formula>1=1</formula></cfRule>
                </conditionalFormatting>
                <hyperlinks><hyperlink ref="C2" location="Data!A1"/></hyperlinks>
                <colBreaks><brk id="3" man="1"/><brk id="4" man="1"/></colBreaks>"#,
            r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$D$3</definedName>
               <definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A</definedName>"#,
        ));
        assert_eq!(pages.len(), 2);
        assert_eq!(texts(&pages[1]), ["TITLEWWWW", "BODYWWWW"]);
        assert_eq!(pages[0].hyperlinks.len(), 1);
        assert!(pages[1].hyperlinks.is_empty());
        for page in &pages {
            assert!(page.commands.iter().any(|cmd| matches!(
                cmd, DrawCmd::Text { text, bold: true, color, .. }
                    if &**text == "BODYWWWW" && color.eq_ignore_ascii_case("#ff0000")
            )));
        }
    }

    #[test]
    fn rich_text_uses_the_run_size_for_its_printed_width() {
        let pages = frames(&book(
            r#"<cols><col min="1" max="1" width="6" customWidth="1"/></cols>
                <sheetData><row r="1" ht="60" customHeight="1">
                    <c r="A1" t="inlineStr"><is><r><rPr><sz val="30"/><u/></rPr><t>WW</t></r><r><t>i</t></r></is></c>
                </row></sheetData>
                <colBreaks><brk id="1" man="1"/></colBreaks>"#,
            "",
        ));
        assert_eq!(pages.len(), 2);
        for page in &pages {
            assert!(page.commands.iter().any(|command| matches!(
                command, DrawCmd::Text { text, runs, .. }
                    if &**text == "WWi" && runs.iter().any(|run| run.underline == Some(true))
            )));
        }
    }

    #[test]
    fn heading_space_counts_towards_page_breaks_and_fit() {
        let pages = |headings, fit, scale| {
            frames(&book(
                &format!(
                    r#"<sheetPr><pageSetUpPr fitToPage="{fit}"/></sheetPr>
                    <cols><col min="1" max="2" width="2" customWidth="1"/></cols>
                    <sheetData>
                        <row r="1" ht="30" customHeight="1"><c r="A1"><v>11</v></c></row>
                        <row r="2" ht="30" customHeight="1"><c r="B2"><v>22</v></c></row>
                    </sheetData>
                    <printOptions headings="{headings}"/>
                    <pageMargins left="0" right="0" top="0" bottom="0" header="0" footer="0"/>
                    <pageSetup paperWidth="0.66in" paperHeight="1in" scale="{scale}" fitToWidth="1" fitToHeight="1"/>"#
                ),
                "",
            ))
        };
        assert_eq!(pages(0, 0, 100).len(), 1);
        let actual = pages(1, 0, 100);
        assert_eq!(actual.len(), 4);
        assert_eq!(texts(&actual[0]), ["A", "1", "11"]);
        assert_eq!(texts(&actual[1]), ["A", "2"]);
        assert_eq!(texts(&actual[2]), ["B", "1"]);
        assert_eq!(texts(&actual[3]), ["B", "2", "22"]);
        assert_eq!(pages(1, 0, 50).len(), 1);
        let fitted = pages(1, 1, 100);
        assert_eq!(fitted.len(), 1);
        assert!(fitted[0].commands.iter().any(|cmd| matches!(
            cmd,
            DrawCmd::Text { text, font_size, .. } if &**text == "A" && *font_size < 7.5
        )));
    }

    #[test]
    fn headings_follow_visible_titles_and_body() {
        let names = r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1,Data!$A:$A</definedName>"#;
        let actual = frames(&book(
            r#"<cols><col min="2" max="25" hidden="1"/></cols>
                <sheetData>
                    <row r="1"><c r="A1"><v>11</v></c></row>
                    <row r="2" hidden="1"/>
                    <row r="4"><c r="AA4"><v>44</v></c></row>
                </sheetData>
                <printOptions headings="1"/>
                <rowBreaks><brk id="3" man="1"/></rowBreaks>
                <colBreaks><brk id="26" man="1"/></colBreaks>"#,
            names,
        ));
        assert_eq!(actual.len(), 4);
        assert_eq!(texts(&actual[0]), ["A", "Z", "1", "3", "11"]);
        assert_eq!(texts(&actual[3]), ["A", "AA", "1", "4", "11", "44"]);
        let mut labels = Vec::new();
        for cmd in &actual[3].commands {
            if let DrawCmd::Text {
                x,
                clip,
                align: Align::Center,
                font_family,
                ..
            } = cmd
            {
                assert_eq!(font_family.as_deref(), Some("Arial"));
                assert_eq!(*x, clip.x + clip.w / 2.0);
                labels.push(*clip);
            }
        }
        let [a, aa, one, four]: [Rect; 4] = labels.try_into().unwrap();
        assert!(a.x < aa.x && one.y < four.y);
        assert!(one.x < a.x && four.x < a.x);
    }

    #[test]
    fn headings_leave_space_for_cells_before_applying_the_page_limit() {
        let workbook = book(
            r#"<sheetData>
                <row r="1" ht="7" customHeight="1"><c r="A1"><v>11</v></c></row>
                <row r="2" ht="7" customHeight="1"><c r="A2"><v>22</v></c></row>
            </sheetData><printOptions headings="1"/><pageSetup paperHeight="1.74in"/>"#,
            "",
        );
        workbook
            .print_frames(72, &PdfOptions::default().max_pages(1), |page, _, _| {
                assert!(page.headings_omitted);
                assert_eq!(texts(&page.frame), ["11", "22"]);
                Ok(())
            })
            .unwrap();
    }

    #[test]
    fn hidden_print_area_has_no_empty_heading_frame() {
        let workbook = book(
            r#"<cols><col min="2" max="3" hidden="1"/></cols>
                <sheetData/><printOptions headings="1"/>"#,
            r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$B$1:$C$2</definedName>"#,
        );
        assert!(
            frames(&workbook)[0]
                .commands
                .iter()
                .all(|cmd| matches!(cmd, DrawCmd::FillRect { .. }))
        );
    }

    #[test]
    fn pdf_keeps_conditional_fonts_in_draft_and_monochrome() {
        for (setup, expected, filled) in [
            (r#"draft="1""#, "#ff0000", true),
            (r#"blackAndWhite="1""#, "#000000", false),
        ] {
            let workbook = book(
                &format!(
                    r#"<sheetData><row r="1"><c r="A1"><v>9</v></c></row></sheetData>
                    <conditionalFormatting sqref="A1">
                        <cfRule type="cellIs" dxfId="1" priority="1" operator="greaterThan"><formula>5</formula></cfRule>
                    </conditionalFormatting><pageSetup {setup}/>"#
                ),
                "",
            );
            let frame = &frames(&workbook)[0];
            assert!(frame.commands.iter().any(|cmd| matches!(
                cmd, DrawCmd::Text {
                    text, color, bold: true, italic: true, ..
                } if &**text == "9" && &**color == expected
            )));
            assert_eq!(
                frame.commands.iter().any(|cmd| matches!(
                    cmd, DrawCmd::FillRect { color, .. } if &**color == "#00ff00"
                )),
                filled
            );
            assert_eq!(&frames(&workbook)[0], frame);
            let mut fonts = workbook.print_fonts().unwrap();
            let plan = workbook
                .print_plan(SheetId(0), &PdfOptions::default().max_pages(1), &mut fonts)
                .unwrap()
                .unwrap();
            let range = CellRange::parse_a1("A1").unwrap();
            let standalone = workbook
                .print_display_list(SheetId(0), range, &plan.metrics, false)
                .unwrap();
            assert!(standalone.commands.iter().any(|cmd| matches!(
                cmd,
                DrawCmd::Text {
                    bold: false,
                    italic: false,
                    ..
                }
            )));
        }
    }

    #[test]
    fn only_typed_errors_change_in_pdf_bands() {
        for (mode, expected) in [
            ("displayed", vec!["#DIV/0!", "#DIV/0!"]),
            ("blank", vec!["#DIV/0!"]),
            ("dash", vec!["--", "#DIV/0!"]),
            ("NA", vec!["#N/A", "#DIV/0!"]),
        ] {
            let workbook = book(
                &format!(
                    r#"<sheetData><row r="1">
                        <c r="A1" t="e"><v>#DIV/0!</v></c>
                        <c r="B1" t="inlineStr"><is><t>#DIV/0!</t></is></c>
                    </row></sheetData><pageSetup errors="{mode}"/>"#
                ),
                "",
            );
            assert_eq!(texts(&frames(&workbook)[0]), expected);
        }
    }

    #[test]
    fn monochrome_removes_fills_and_draft_omits_borders_only_in_pdf() {
        let workbook = |options| {
            book(
                &format!(
                    r#"<sheetData><row r="1"><c r="A1" s="1"><v>42</v></c></row></sheetData>
                        <pageSetup {options}/><headerFooter><oddHeader>&amp;C&amp;KFF0000Test</oddHeader></headerFooter>"#
                ),
                "",
            )
        };
        let plain = workbook("");
        let mono = workbook(r#"blackAndWhite="1""#);
        let draft = workbook(r#"draft="1""#);
        let normal = &frames(&plain)[0];
        assert!(normal.commands.iter().any(|cmd| matches!(
            cmd, DrawCmd::FillRect { color, .. } if color.eq_ignore_ascii_case("#00ff00")
        )));
        assert!(normal.commands.iter().any(|cmd| matches!(
            cmd, DrawCmd::Line { color, .. } if color.eq_ignore_ascii_case("#0000ff")
        )));
        let black = &frames(&mono)[0];
        assert_eq!(texts(black), ["42", "Test"]);
        let has_line = |frame: &DisplayList| {
            frame
                .commands
                .iter()
                .any(|cmd| matches!(cmd, DrawCmd::Line { .. }))
        };
        assert!(has_line(black));
        for cmd in &black.commands {
            match cmd {
                DrawCmd::Text { color, runs, .. } => {
                    assert_eq!(&**color, "#000000");
                    assert!(runs.iter().all(|run| run.color.is_none()));
                }
                DrawCmd::Line { color, .. } => assert_eq!(&**color, "#000000"),
                _ => panic!("unexpected monochrome command {cmd:?}"),
            }
        }
        let rough = &frames(&draft)[0];
        assert_eq!(texts(rough), texts(normal));
        assert!(!has_line(rough));
        let mut fonts = plain.print_fonts().unwrap();
        let plan = plain
            .print_plan(SheetId(0), &PdfOptions::default().max_pages(1), &mut fonts)
            .unwrap()
            .unwrap();
        let standalone = |workbook: &Workbook| {
            let range = CellRange::parse_a1("A1:A1").unwrap();
            workbook
                .print_display_list(SheetId(0), range, &plan.metrics, false)
                .unwrap()
        };
        let png = |workbook: &Workbook| {
            workbook
                .render_sheet(SheetId(0), &crate::RenderOptions::default())
                .unwrap()
                .bytes
        };
        let original = png(&plain);
        for configured in [&mono, &draft] {
            assert_eq!(standalone(configured), standalone(&plain));
            assert_eq!(png(configured), original);
        }
    }
}
