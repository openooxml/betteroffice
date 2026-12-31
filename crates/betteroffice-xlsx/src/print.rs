use betteroffice_fonts::{FontPolicy, resolve_digit_advance};
use ooxml_text::{FontStore, shape};
use xlsx_parse::{SheetPageSetup, SheetVisibility, SourceSheetKind, parse_header_footer};
use xlsx_raster::RasterFonts;
use xlsx_render::geometry::print_metrics_for_sheet;
use xlsx_render::{
    FieldContext, Margins, PaperSize, PrintPage, PrintPageBands, PrintPageHeaderFooter,
    compose_print_page_with_links, paginate, paper_size_pixels, printed_range,
    render_print_header_footer, track_sizes_pt, with_print_layout_input,
    worksheet_print_ranges_from_a1,
};

use super::PrintSheet;
use crate::font::FontRegistry;
use crate::{
    CellRange, CellRef, DisplayList, Error, PdfOptions, PrintMetrics, Rect, Result,
    SheetHeaderFooter, SheetId, Workbook,
};

const MAX_BAND_CELLS: u64 = 50_000;
const MAX_BAND_TEXT_BYTES: usize = 2_000_000;

pub(crate) struct PrintFrame {
    pub sheet: SheetId,
    pub index: usize,
    pub paper: PaperSize,
    pub frame: DisplayList,
    pub(crate) links: Vec<Option<Rect>>,
    pub(crate) header_footer: usize,
}

struct Plan {
    sheet: SheetId,
    prepared: PrintSheet,
    metrics: PrintMetrics,
    setup: SheetPageSetup,
    header_footer: Option<SheetHeaderFooter>,
    margins: Margins,
    pages: Vec<(PrintPage, (f64, f64))>,
}

impl Workbook {
    pub(crate) fn print_images<'a>(
        &'a self,
        frame: &'a DisplayList,
    ) -> Result<xlsx_raster::ImageMap<'a>> {
        let mut images = xlsx_raster::ImageMap::new();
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
        }
        let mut fonts = self.print_fonts()?;
        let mut plans = Vec::new();
        let mut count = 0;
        for i in 0..self.model.sheets.len() {
            let id = SheetId(i as u32);
            if options.sheets.as_ref().is_some_and(|s| !s.contains(&id)) {
                continue;
            }
            let limit = options.page_limit() - count;
            let Some(plan) = self.print_plan(id, options, limit, &mut fonts)? else {
                continue;
            };
            count += plan.pages.len();
            plans.push(plan);
        }
        if count == 0 {
            return Err(Error::InvalidOperation("no printable pages".into()));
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
            let render_band = |rows, cols| -> Result<Option<DisplayList>> {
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
                self.print_range(
                    plan.sheet,
                    range,
                    &plan.metrics,
                    plan.setup.grid_lines,
                    Some(&plan.prepared),
                )
                .map(Some)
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
                let bands = PrintPageBands {
                    corner: render_band(page.repeated_rows, page.repeated_cols)?,
                    title_rows: render_band(page.repeated_rows, Some(page.cols))?,
                    title_cols: render_band(Some(page.rows), page.repeated_cols)?,
                    body: render_band(Some(page.rows), Some(page.cols))?,
                    repeated_size_pt,
                    header_footer,
                };
                xlsx_raster::pdf::check_bands(&bands).map_err(Error::Raster)?;
                let (frame, links) =
                    compose_print_page_with_links(&page, pixels, dpi, plan.margins, bands);
                self.resolve_frame_fonts(&mut fonts, &frame, FontPolicy::Fallback)?;
                paint(
                    PrintFrame {
                        sheet: plan.sheet,
                        index,
                        paper,
                        frame,
                        links,
                        header_footer: header_footer_count,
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
        limit: usize,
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
        let ranges = xlsx_parse::parse_print_ranges(&self.model.defined_names, id, &sheet.name);
        let shown = if ranges.print_area.is_empty()
            || ranges.print_area.iter().any(|area| {
                area.end.row == crate::MAX_ROWS - 1 || area.end.col == crate::MAX_COLS - 1
            }) {
            printed_range(&self.model, id, |range| {
                let rows = range.start.row..range.end.row + 1;
                let cols = range.start.col..range.end.col + 1;
                self.print_formats(
                    id,
                    sheet,
                    std::slice::from_ref(&rows),
                    std::slice::from_ref(&cols),
                )
            })
        } else {
            None
        };
        let pictures = self.sheet_pictures(id);
        if options.sheets.is_none()
            && shown.is_none()
            && ranges.print_area.is_empty()
            && sheet.charts.is_empty()
            && pictures.is_empty()
        {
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
                measure(fonts.fonts(), family, size, bold, italic)
            },
        )?;
        if !metrics.is_valid() {
            return Err(Error::InvalidViewport);
        }
        let prepared = self.prepare_print_sheet(id, sheet, &metrics, pictures);
        let geometry = &prepared.geometry;
        let pictures = &prepared.pictures;
        let ranges =
            worksheet_print_ranges_from_a1(source, sheet, geometry, shown, ranges, pictures)
                .map_err(Error::InvalidOperation)?;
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
        super::validate_cell_ref(CellRef::new(last_row, last_col))?;
        let rows = track_sizes_pt((0..=last_row + 1).map(|row| geometry.row_y(row)));
        let cols = track_sizes_pt((0..=last_col + 1).map(|col| geometry.col_x(col)));
        let (pages, margins, headings) =
            with_print_layout_input(&setup, &ranges, &rows, &cols, limit, |input| {
                (paginate(&input), input.margins, input.headings)
            });
        let pages = pages.map_err(|error| {
            Error::InvalidOperation(format!(
                "{error} (sheet {}, workbook limit {} pages)",
                sheet.name,
                options.page_limit()
            ))
        })?;
        let pages = pages
            .into_iter()
            .map(|mut page| {
                if let Some((width, height)) = headings {
                    page.content_origin_pt.0 += width * page.scale;
                    page.content_origin_pt.1 += height * page.scale;
                    page.content_size_pt.0 -= width * page.scale;
                    page.content_size_pt.1 -= height * page.scale;
                }
                let repeated = (
                    repeated_size(&cols, page.repeated_cols),
                    repeated_size(&rows, page.repeated_rows),
                );
                (page, repeated)
            })
            .collect();
        Ok(Some(Plan {
            sheet: id,
            prepared,
            metrics,
            setup,
            header_footer,
            margins,
            pages,
        }))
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
    fonts: &RasterFonts,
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
    book.print_plan(SheetId(0), &PdfOptions::default(), 10, &mut fonts)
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
        .print_plan(sheet, &options, 10, &mut fonts)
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
