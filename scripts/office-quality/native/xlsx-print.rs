use std::fs;
use std::path::PathBuf;

use betteroffice_xlsx::{
    CellRange, CellRef, MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, SheetId, Workbook,
};
use serde_json::json;
use sha2::{Digest, Sha256};
use xlsx_parse::{PageOrder as SourcePageOrder, PageOrientation, SheetPageSetup, SheetVisibility};
use xlsx_render::geometry::DEFAULT_ROW_HEIGHT_PT;
use xlsx_render::{
    DisplayList, DrawCmd, GridGeometry, Margins, PageOrder, PaperSize, PrintLayoutInput,
    PrintMetrics, PrintPageBands, PrintScaling, compose_print_page, paginate, paper_size_for_code,
    paper_size_pixels, parse_paper_dimension, track_sizes_pt,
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
    let index = match args.sheet {
        Some(index) => index,
        None => (0..package.source_sheet_count())
            .find(|&index| package.source_sheet_visibility(index) == Some(SheetVisibility::Visible))
            .ok_or("workbook has no visible sheet")?,
    };
    let sheet_id = SheetId(u32::try_from(index)?);
    let sheet = workbook.sheet(sheet_id)?;
    let setup = package
        .source_sheet_page_setup(index)
        .ok_or("selected sheet has no readable worksheet print setup")?;
    let mut ranges =
        xlsx_parse::parse_print_ranges(&parsed.workbook.defined_names, sheet_id, &sheet.name);
    if ranges.print_area.is_empty() {
        ranges.print_area.push(sheet.used_range().unwrap_or_else(|| {
            let first = CellRef::new(0, 0);
            CellRange::new(first, first)
        }));
    }

    let styles = &workbook.model().styles;
    let normal = styles.font_for(0).or_else(|| styles.fonts.first());
    let font_size_pt = normal.and_then(|font| font.size_pt).unwrap_or(11.0) as f32;
    let max_digit_width = (0..=9)
        .map(|digit| xlsx_raster::measure_text(&digit.to_string(), font_size_pt) * 72.0 / 96.0)
        .fold(1.0, f32::max)
        .round();
    let metrics = PrintMetrics {
        dpi: 72.0,
        max_digit_width,
        default_row_height_pt: sheet
            .format
            .default_row_height_pt
            .unwrap_or(DEFAULT_ROW_HEIGHT_PT) as f32,
        default_column_width: sheet.format.default_col_width,
        font_size_pt,
        font_family: normal
            .and_then(|font| font.name.clone())
            .unwrap_or_else(|| "Calibri".into()),
        font_ascent: font_size_pt * 0.9,
        font_descent: font_size_pt * 0.2,
    };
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
    let row_breaks: Vec<_> = setup
        .row_breaks
        .iter()
        .filter(|brk| brk.manual)
        .map(|brk| brk.id)
        .collect();
    let col_breaks: Vec<_> = setup
        .col_breaks
        .iter()
        .filter(|brk| brk.manual)
        .map(|brk| brk.id)
        .collect();
    let margins = setup
        .margins
        .as_ref()
        .map_or(Margins::EXCEL_NORMAL, |margins| Margins {
            left: margins.left * 72.0,
            right: margins.right * 72.0,
            top: margins.top * 72.0,
            bottom: margins.bottom * 72.0,
            header: margins.header * 72.0,
            footer: margins.footer * 72.0,
        });
    let pages = paginate(&PrintLayoutInput {
        paper: paper_size(&setup),
        orientation_landscape: setup.orientation == PageOrientation::Landscape,
        margins,
        scaling: if setup.fit_to_page {
            let (width_pages, height_pages) = setup.fit_dimensions();
            PrintScaling::FitTo {
                width_pages,
                height_pages,
            }
        } else {
            PrintScaling::Percent(setup.scale.unwrap_or(100))
        },
        row_heights_pt: &row_heights_pt,
        col_widths_pt: &col_widths_pt,
        areas: &ranges.print_area,
        title_rows: ranges.title_rows,
        title_cols: ranges.title_cols,
        row_breaks: &row_breaks,
        col_breaks: &col_breaks,
        page_order: match setup.page_order {
            SourcePageOrder::DownThenOver => PageOrder::DownThenOver,
            SourcePageOrder::OverThenDown => PageOrder::OverThenDown,
        },
        center_horizontally: setup.horizontal_centered,
        center_vertically: setup.vertical_centered,
        headings: None,
        max_pages: 5_000,
    })?;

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
        let bands = PrintPageBands {
            corner: render_band(page.repeated_rows, page.repeated_cols)?,
            title_rows: render_band(page.repeated_rows, Some(page.cols))?,
            title_cols: render_band(Some(page.rows), page.repeated_cols)?,
            body: render_band(Some(page.rows), Some(page.cols))?,
            repeated_size_pt: (
                repeated_size(&col_widths_pt, page.repeated_cols),
                repeated_size(&row_heights_pt, page.repeated_rows),
            ),
        };
        let frame = compose_print_page(page, paper_px, args.dpi, margins, bands);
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
        let png = xlsx_raster::render_png_with_images(&frame, &images)?;
        fs::write(args.output.join(format!("page_{:04}.png", index + 1)), png)?;
        page_details.push(json!({
            "area_index": page.area_index,
            "paper_pt": [page.paper.width_pt, page.paper.height_pt],
            "scale": page.scale,
            "rows": page.rows,
            "cols": page.cols,
            "repeated_rows": page.repeated_rows,
            "repeated_cols": page.repeated_cols,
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

fn paper_size(setup: &SheetPageSetup) -> PaperSize {
    let standard = setup
        .paper_size
        .and_then(paper_size_for_code)
        .unwrap_or(PaperSize::LETTER);
    PaperSize {
        width_pt: setup
            .paper_width
            .as_deref()
            .and_then(parse_paper_dimension)
            .unwrap_or(standard.width_pt),
        height_pt: setup
            .paper_height
            .as_deref()
            .and_then(parse_paper_dimension)
            .unwrap_or(standard.height_pt),
    }
}

fn repeated_size(tracks: &[f64], band: Option<(u32, u32)>) -> f64 {
    band.map_or(0.0, |(first, last)| tracks[first as usize..=last as usize].iter().sum())
}
