use std::ops::ControlFlow;

use hashbrown::{HashMap, HashSet};
use xlsx_model::{CellRange, CellRef, MAX_COLS, MAX_ROWS, Sheet};
use xlsx_parse::{
    InspectionBudget, PageOrder as SourcePageOrder, PageOrientation, PreservedPackage,
    SheetPageSetup, SheetPrintRanges, SheetVisibility, SourceObject, SourceSheetKind,
    parse_print_ranges,
};

use crate::region::{empty_sheet_range, grow_to_drawings};
use crate::{
    GridGeometry, Margins, PageOrder, PaperSize, PrintLayoutInput, PrintScaling,
    paper_size_for_code, parse_paper_dimension,
};

pub fn select_print_worksheet(
    package: &PreservedPackage,
    requested: Option<usize>,
) -> Result<usize, &'static str> {
    let worksheet = |index| package.source_sheet_kind(index) == Some(SourceSheetKind::Worksheet);
    match requested {
        Some(index) if index >= package.source_sheet_count() => Err("sheet index is out of range"),
        Some(index) if !worksheet(index) => Err("selected sheet is not a worksheet"),
        Some(index) => Ok(index),
        None => (0..package.source_sheet_count())
            .find(|&index| {
                worksheet(index)
                    && package.source_sheet_visibility(index) == Some(SheetVisibility::Visible)
            })
            .ok_or("workbook has no visible worksheet"),
    }
}

pub fn worksheet_print_ranges(
    package: &PreservedPackage,
    index: usize,
    sheet: &Sheet,
    geometry: &GridGeometry,
) -> Result<SheetPrintRanges, String> {
    let mut drawings = Vec::new();
    let mut hidden_anchors = HashMap::<String, HashSet<usize>>::new();
    let mut limit = None;
    let _ = package.visit_source_sheet_objects(
        index,
        &mut InspectionBudget {
            nodes: u64::MAX,
            bytes: u64::MAX,
        },
        |object| {
            match object {
                SourceObject::Object(object) if !object.hidden => drawings.extend(object.anchor),
                SourceObject::Object(object) => {
                    if let Some(index) = object.anchor_index {
                        hidden_anchors
                            .entry(object.drawing)
                            .or_default()
                            .insert(index);
                    }
                }
                SourceObject::Limited(part) => limit = Some(part),
                SourceObject::Unreadable(_) => {}
            }
            ControlFlow::Continue(())
        },
    );
    if let Some(part) = limit {
        return Err(format!("drawing inspection limit exceeded in {part}"));
    }
    let used = sheet.used_range();
    let mut viewport = None;
    let charts = sheet.charts.iter().filter(|chart| {
        !hidden_anchors
            .get(&chart.drawing)
            .is_some_and(|anchors| anchors.contains(&chart.anchor_index))
    });
    grow_to_drawings(
        &mut viewport,
        geometry,
        charts.map(|chart| chart.anchor).chain(drawings),
        (0, 0),
        |_| true,
    );
    let drawn = viewport.map(|viewport| {
        CellRange::new(
            CellRef::new(
                geometry.row_at_y(viewport.y).min(MAX_ROWS - 1),
                geometry.col_at_x(viewport.x).min(MAX_COLS - 1),
            ),
            CellRef::new(
                geometry
                    .row_at_y((viewport.y + viewport.height).next_down())
                    .min(MAX_ROWS - 1),
                geometry
                    .col_at_x((viewport.x + viewport.width).next_down())
                    .min(MAX_COLS - 1),
            ),
        )
    });
    let extent = match (used, drawn) {
        (Some(used), Some(drawn)) => CellRange::new(
            CellRef::new(
                used.start.row.min(drawn.start.row),
                used.start.col.min(drawn.start.col),
            ),
            CellRef::new(
                used.end.row.max(drawn.end.row),
                used.end.col.max(drawn.end.col),
            ),
        ),
        (used, drawn) => used.or(drawn).unwrap_or_else(empty_sheet_range),
    };
    let id = xlsx_model::SheetId(u32::try_from(index).map_err(|error| error.to_string())?);
    let mut ranges =
        parse_print_ranges(&package.original_workbook().defined_names, id, &sheet.name);
    if ranges.print_area.is_empty() {
        ranges.print_area.push(extent);
    } else {
        for area in &mut ranges.print_area {
            if area.start.row == 0 && area.end.row == MAX_ROWS - 1 {
                area.end.row = extent.end.row;
            }
            if area.start.col == 0 && area.end.col == MAX_COLS - 1 {
                area.end.col = extent.end.col;
            }
        }
    }
    Ok(ranges)
}

pub fn with_print_layout_input<T>(
    setup: &SheetPageSetup,
    ranges: &SheetPrintRanges,
    row_heights_pt: &[f64],
    col_widths_pt: &[f64],
    max_pages: usize,
    use_input: impl FnOnce(PrintLayoutInput<'_>) -> T,
) -> T {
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
    let standard = setup
        .paper_size
        .and_then(paper_size_for_code)
        .unwrap_or(PaperSize::LETTER);
    use_input(PrintLayoutInput {
        paper: PaperSize {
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
        },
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
        row_heights_pt,
        col_widths_pt,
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
        headings: setup.headings.then_some((33.0, 18.0)),
        max_pages,
    })
}
