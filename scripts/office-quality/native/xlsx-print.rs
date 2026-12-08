use std::collections::HashSet;
use std::fs;
use std::path::{MAIN_SEPARATOR, PathBuf};

use betteroffice_fonts::{FontManager, LastResortOffice, OpenOptions, resolve_digit_advance};
use betteroffice_xlsx::{CellRange, CellRef, MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, SheetId, Workbook};
use ooxml_text::{FontStore, paragraph_scripts_with_han_fallback, shape};
use serde_json::json;
use sha2::{Digest, Sha256};
use xlsx_raster::RasterFonts;
use xlsx_render::geometry::print_metrics_for_sheet;
use xlsx_render::{
    DisplayList, DrawCmd, FieldContext, GridGeometry, PrintPageBands, PrintPageHeaderFooter,
    compose_print_page, paginate, paper_size_pixels, render_print_header_footer, run_pieces,
    select_print_worksheet, track_sizes_pt, with_print_layout_input, worksheet_print_ranges,
};

const USAGE: &str = "usage: xlsx-print-bench input.xlsx out_dir [--sheet <index>] [--dpi <n>]";

struct Args {
    input: PathBuf,
    output: PathBuf,
    sheet: Option<usize>,
    dpi: u32,
}

impl Args {
    fn parse() -> Result<Self, Box<dyn std::error::Error>> {
        let mut args = std::env::args_os().skip(1);
        let input = args.next().ok_or(USAGE)?.into();
        let output = args.next().ok_or(USAGE)?.into();
        let mut sheet = None;
        let mut dpi = 150;
        while let Some(flag) = args.next() {
            let value = args.next().ok_or(USAGE)?;
            let value = value.to_str().ok_or(USAGE)?;
            match flag.to_str() {
                Some("--sheet") => sheet = Some(value.parse()?),
                Some("--dpi") => dpi = value.parse()?,
                _ => return Err(USAGE.into()),
            }
        }
        if dpi == 0 {
            return Err("DPI must be positive".into());
        }
        Ok(Self {
            input,
            output,
            sheet,
            dpi,
        })
    }
}

fn main() {
    if let Err(error) = run() {
        eprintln!("{error}");
        std::process::exit(1);
    }
}

fn run() -> Result<(), Box<dyn std::error::Error>> {
    let args = Args::parse()?;
    let bytes = fs::read(&args.input)?;
    let workbook = Workbook::open_for_read(&bytes)?;
    let parts = ooxml_opc::unzip_parts(&bytes)?;
    let parsed = xlsx_parse::parse_workbook_with_owned_package(parts)?;
    let package = &parsed.package;
    let index = select_print_worksheet(package, args.sheet)?;
    let sheet_id = SheetId(u32::try_from(index)?);
    let sheet = workbook.sheet(sheet_id)?;
    let setup = package
        .source_sheet_page_setup(index)
        .ok_or("selected sheet has no readable worksheet print setup")?;
    let header_footer = package
        .source_sheet_header_footer(index)
        .flatten()
        .and_then(xlsx_parse::parse_header_footer);
    let styles = &workbook.model().styles;
    let options = OpenOptions::default();
    let manager = FontManager::new(&options.font_source, options.font_loading)?;
    let mut fonts = PageFonts {
        manager,
        raster: RasterFonts::default(),
        resolved: HashSet::new(),
    };
    let metrics = print_metrics_for_sheet(sheet, styles, 72.0, |family, size, bold, italic| {
        fonts.measure(family, size, bold, italic)
    })?;
    if !metrics.is_valid() {
        return Err("invalid print metrics for selected sheet".into());
    }
    let source_rows = package.source_print_custom_rows(index);
    let geometry = GridGeometry::for_print_with_custom_rows(
        sheet,
        styles,
        &metrics,
        source_rows
            .as_ref()
            .map(|(family, rows)| (*family, move |row| rows.contains(&row))),
    );
    let ranges = worksheet_print_ranges(package, index, sheet, &geometry)?;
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
    let row_heights_pt = track_sizes_pt((0..=last_row + 1).map(|row| geometry.row_y(row)));
    let col_widths_pt = track_sizes_pt((0..=last_col + 1).map(|col| geometry.col_x(col)));
    let (pages, margins, headings) = with_print_layout_input(
        &setup,
        &ranges,
        &row_heights_pt,
        &col_widths_pt,
        5_000,
        |input| (paginate(&input), input.margins, input.headings),
    );
    let pages = pages?;
    let timestamp = match std::env::var("BO_XLSX_PRINT_DATE") {
        Ok(value) => value,
        Err(std::env::VarError::NotPresent) => "1970-01-01T00:00:00Z".to_owned(),
        Err(error) => return Err(error.into()),
    };
    let (date, time) = print_date_time(&timestamp)
        .ok_or("BO_XLSX_PRINT_DATE must use ISO date or date-time format")?;
    let first_page_number = if setup.use_first_page_number {
        setup.first_page_number.unwrap_or(1).max(1)
    } else {
        1
    };
    let mut fields = FieldContext {
        page_number: first_page_number,
        page_count: u32::try_from(pages.len())?,
        date: date.to_owned(),
        time: time.to_owned(),
        file_name: args
            .input
            .file_name()
            .map_or_else(String::new, |name| name.to_string_lossy().into_owned()),
        file_path: args
            .input
            .parent()
            .filter(|path| !path.as_os_str().is_empty())
            .map_or_else(String::new, |path| {
                let path = path.to_string_lossy();
                format!("{}{MAIN_SEPARATOR}", path.trim_end_matches(MAIN_SEPARATOR))
            }),
        sheet_name: sheet.name.clone(),
    };

    let render_band = |rows, cols| -> Result<Option<DisplayList>, betteroffice_xlsx::Error> {
        let (Some((top, bottom)), Some((left, right))) = (rows, cols) else {
            return Ok(None);
        };
        if geometry.row_y(top) == geometry.row_y(bottom + 1)
            || geometry.col_x(left) == geometry.col_x(right + 1)
        {
            return Ok(None);
        }
        let range = CellRange::new(CellRef::new(top, left), CellRef::new(bottom, right));
        workbook
            .print_display_list(sheet_id, range, &metrics, setup.grid_lines)
            .map(Some)
    };

    fs::create_dir_all(&args.output)?;
    if fs::read_dir(&args.output)?.next().is_some() {
        return Err("output directory must be empty".into());
    }
    let mut page_details = Vec::with_capacity(pages.len());
    for (index, page) in pages.iter().enumerate() {
        let paper_px = paper_size_pixels(page.paper, args.dpi);
        let (w, h) = paper_px;
        if w == 0
            || h == 0
            || w > MAX_PIXMAP_DIM
            || h > MAX_PIXMAP_DIM
            || u64::from(w) * u64::from(h) > MAX_PIXMAP_PIXELS
        {
            return Err(format!(
                "page {} exceeds raster size limits at {} DPI",
                index + 1,
                args.dpi
            )
            .into());
        }
        fields.page_number = first_page_number.saturating_add(u32::try_from(index)?);
        let (header_footer_commands, [header, footer]) = header_footer
            .as_ref()
            .map(|source| {
                render_print_header_footer(
                    page,
                    paper_px,
                    args.dpi,
                    margins,
                    PrintPageHeaderFooter {
                        source,
                        page_index: index,
                        fields: &fields,
                        theme: &styles.theme,
                    },
                )
            })
            .unwrap_or_default();
        let bands = PrintPageBands {
            corner: render_band(page.repeated_rows, page.repeated_cols)?,
            title_rows: render_band(page.repeated_rows, Some(page.cols))?,
            title_cols: render_band(Some(page.rows), page.repeated_cols)?,
            body: render_band(Some(page.rows), Some(page.cols))?,
            repeated_size_pt: (
                repeated_size(&col_widths_pt, page.repeated_cols),
                repeated_size(&row_heights_pt, page.repeated_rows),
            ),
            header_footer: header_footer_commands,
        };
        let mut grid_page = page.clone();
        if let Some((width, height)) = headings {
            grid_page.content_origin_pt.0 += width * page.scale;
            grid_page.content_origin_pt.1 += height * page.scale;
            grid_page.content_size_pt.0 -= width * page.scale;
            grid_page.content_size_pt.1 -= height * page.scale;
        }
        let frame = compose_print_page(&grid_page, paper_px, args.dpi, margins, bands);
        let images = frame
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Image { asset_id, .. } => {
                    Some((asset_id.as_ref(), package.part_bytes(asset_id)?))
                }
                _ => None,
            })
            .collect();
        fonts.resolve_frame(&frame)?;
        let png = xlsx_raster::render_png_with_fonts_and_images(&frame, &fonts.raster, &images)?;
        fs::write(args.output.join(format!("page_{:04}.png", index + 1)), png)?;
        let sections = |[left, center, right]: [String; 3]| {
            json!({ "left": left, "center": center, "right": right })
        };
        page_details.push(json!({
            "area_index": page.area_index,
            "paper_pt": [page.paper.width_pt, page.paper.height_pt],
            "scale": page.scale,
            "rows": page.rows,
            "cols": page.cols,
            "repeated_rows": page.repeated_rows,
            "repeated_cols": page.repeated_cols,
            "header": sections(header),
            "footer": sections(footer),
        }));
    }
    let result = json!({
        "status": "ok",
        "sha256": format!("{:x}", Sha256::digest(&bytes)),
        "dpi": args.dpi,
        "sheet": sheet_id.0,
        "pages": pages.len(),
        "page_details": page_details,
    });
    fs::write(
        args.output.join("result.json"),
        serde_json::to_vec_pretty(&result)?,
    )?;
    Ok(())
}

fn print_date_time(timestamp: &str) -> Option<(&str, &str)> {
    let (date, time) = timestamp
        .split_once(['T', 't'])
        .unwrap_or((timestamp, "00:00:00"));
    let time = time.split(['Z', 'z', '+', '-', '.', ',']).next()?;
    let (year, month_day) = date.split_once('-')?;
    let (month, day) = month_day.split_once('-')?;
    let (hour, minute_second) = time.split_once(':')?;
    let (minute, second) = minute_second
        .split_once(':')
        .unwrap_or((minute_second, "00"));
    let digits = |part: &str, width| {
        (part.len() == width && part.bytes().all(|byte| byte.is_ascii_digit()))
            .then(|| part.parse::<u16>().ok())
            .flatten()
    };
    digits(year, 4)?;
    ((1..=12).contains(&digits(month, 2)?)
        && (1..=31).contains(&digits(day, 2)?)
        && digits(hour, 2)? < 24
        && digits(minute, 2)? < 60
        && digits(second, 2)? <= 60)
        .then_some((date, time))
}

fn repeated_size(tracks: &[f64], band: Option<(u32, u32)>) -> f64 {
    band.map_or(0.0, |(first, last)| tracks[first as usize..=last as usize].iter().sum())
}

struct PageFonts {
    manager: FontManager,
    raster: RasterFonts,
    resolved: HashSet<(String, bool, bool, Vec<String>)>,
}

impl PageFonts {
    fn resolve(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        text: &str,
    ) -> Result<(), Box<dyn std::error::Error>> {
        let scripts = paragraph_scripts_with_han_fallback([text], false);
        if self
            .resolved
            .insert((family.trim().to_lowercase(), bold, italic, scripts.clone()))
        {
            let primary = family
                .split(',')
                .next()
                .unwrap_or(family)
                .trim()
                .trim_matches(['\'', '"']);
            for face in self
                .manager
                .resolve(primary, bold, italic, &scripts, LastResortOffice::Word)
            {
                self.raster.register_font(
                    family,
                    bold,
                    italic,
                    face.load()?,
                    face.bold,
                    face.italic,
                )?;
            }
        }
        Ok(())
    }

    fn measure(
        &mut self,
        family: &str,
        size: f32,
        bold: bool,
        italic: bool,
    ) -> Result<(f32, f32, f32), Box<dyn std::error::Error>> {
        self.resolve(family, bold, italic, "0123456789")?;
        let face = self
            .raster
            .font_data(family, bold, italic)
            .unwrap_or(include_bytes!("Carlito-Regular.ttf"));
        let mut store = FontStore::new();
        let id = store.register_slice(face)?;
        let metrics = store.metrics(id)?;
        let scale = size / f32::from(metrics.units_per_em);
        let width = if let Some(advance) = resolve_digit_advance(family, bold, italic) {
            advance as f32 * size
        } else {
            let mut width = 0.0_f32;
            for digit in "0123456789".chars() {
                let glyphs = shape(&store, id, digit.encode_utf8(&mut [0; 4]), size, &[])?;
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

    fn resolve_frame(&mut self, frame: &DisplayList) -> Result<(), Box<dyn std::error::Error>> {
        for command in &frame.commands {
            if let DrawCmd::Text {
                font_family,
                bold,
                italic,
                text,
                ..
            } = command
            {
                self.resolve(
                    font_family.as_deref().unwrap_or("Calibri"),
                    *bold,
                    *italic,
                    text,
                )?;
                for piece in run_pieces(command).into_iter().flatten() {
                    self.resolve(
                        piece.font_family.as_deref().unwrap_or("Calibri"),
                        piece.bold,
                        piece.italic,
                        &text[piece.range],
                    )?;
                }
            }
        }
        Ok(())
    }
}
