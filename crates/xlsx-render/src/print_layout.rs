use std::ops::{ControlFlow, Range};

use hashbrown::{HashMap, HashSet};
use xlsx_model::{
    Cell, CellRange, CellRef, CellValue, Fill, MAX_COLS, MAX_ROWS, Sheet, SheetId, SheetPicture,
    Stylesheet, Workbook,
};
use xlsx_parse::{
    InspectionBudget, PageOrder as SourcePageOrder, PageOrientation, PreservedPackage,
    SheetPageSetup, SheetPrintRanges, SheetVisibility, SourceObject, SourceSheetKind,
    parse_print_ranges,
};

use crate::picture::{TurnedAnchor, resolve_reach, turned_anchor};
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
    let id = SheetId(u32::try_from(index).map_err(|error| error.to_string())?);
    let ranges = parse_print_ranges(&package.original_workbook().defined_names, id, &sheet.name);
    let drawn = drawing_range(Some((package, index)), sheet, geometry, None)?;
    Ok(print_ranges(sheet.used_range(), drawn, ranges, false))
}

/// The ranges Excel prints. Without a print area they go from A1 to the last cell, picture or
/// chart that shows something. `pictures` lie where the sheet shows them now, not where its file
/// left them; without these no drawing counts, as in draft quality.
#[doc(hidden)]
pub fn worksheet_print_ranges_from_a1(
    source: Option<(&PreservedPackage, usize)>,
    sheet: &Sheet,
    geometry: &GridGeometry,
    shown: Option<CellRange>,
    ranges: SheetPrintRanges,
    pictures: Option<&[SheetPicture]>,
) -> Result<SheetPrintRanges, String> {
    let drawn = match pictures {
        Some(_) => drawing_range(source, sheet, geometry, pictures)?,
        None => None,
    };
    Ok(print_ranges(shown, drawn, ranges, true))
}

fn visible_runs(hidden: &[(u32, u32)], tracks: Range<u32>) -> Vec<Range<u32>> {
    let mut next = tracks.start;
    let mut runs = Vec::new();
    for &(first, last) in hidden {
        runs.push(next..first);
        next = last + 1;
    }
    runs.push(next..tracks.end);
    runs.retain(|run| run.start < run.end);
    runs
}

fn colored(format: &xlsx_model::DifferentialFormat) -> bool {
    let color = format.fill.as_ref();
    color.is_some_and(|color| !color.eq_ignore_ascii_case("#ffffff"))
}

/// The ranges in which a condition can fill an empty cell. Excel splits them at every copy, so
/// neighbours come back as one. Whole axes and large rules paint inside the print area but never
/// extend it.
fn filling_ranges(sheet: &Sheet) -> Vec<CellRange> {
    let groups = sheet.conditional_formats.iter().filter(|group| {
        let mut rules = group.rules.iter();
        rules.any(|rule| rule.rule_type == "colorScale" || colored(&rule.format))
    });
    let bounded = |range: &CellRange| {
        let rows = range.end.row - range.start.row + 1;
        let cols = range.end.col - range.start.col + 1;
        rows <= 4096 && cols < MAX_COLS && rows * cols <= 50_000
    };
    // A large rule must not take a small one along, nor many small ones make a large one.
    let mut ranges: Vec<_> = groups
        .flat_map(|group| group.sqref.split_whitespace())
        .filter_map(|range| CellRange::parse_a1(range).ok())
        .filter(bounded)
        .collect();
    ranges.sort_unstable_by_key(|range| (range.start.col, range.end.col, range.start.row));
    ranges.dedup_by(|next, last| {
        let joined = (next.start.col, next.end.col) == (last.start.col, last.end.col)
            && next.start.row <= last.end.row + 1;
        if joined {
            last.end.row = last.end.row.max(next.end.row);
        }
        joined
    });
    ranges.retain(bounded);
    ranges
}

fn visible_end(sheet: &Sheet, range: CellRange) -> Option<CellRef> {
    let rows = range.start.row..=range.end.row;
    let cols = range.start.col..=range.end.col;
    let mut end = range.end;
    if let Some((first, last)) = sheet.hidden_row_spans(rows).last()
        && last == end.row
    {
        end.row = first.checked_sub(1)?;
    }
    if let Some((first, last)) = sheet.hidden_col_spans(cols).last()
        && last == end.col
    {
        end.col = first.checked_sub(1)?;
    }
    range.contains(end).then_some(end)
}

/// Whether an empty cell of a style shows a border or a fill that is not white.
fn shown_styles(styles: &Stylesheet) -> impl FnMut(Option<u32>) -> bool {
    let mut visible = HashMap::new();
    move |style| {
        style.is_some_and(|style| {
            *visible.entry(style).or_insert_with(|| {
                let filled = styles.fill_for(style).is_some_and(|fill| match fill {
                    Fill::None => false,
                    Fill::Solid(color) => styles
                        .resolve_color(color)
                        .is_some_and(|color| !color.eq_ignore_ascii_case("#ffffff")),
                    Fill::Pattern { .. } => true,
                });
                let edged = styles.border_for(style).is_some_and(|border| {
                    [&border.left, &border.right, &border.top, &border.bottom]
                        .into_iter()
                        .any(Option::is_some)
                });
                filled || edged
            })
        })
    }
}

/// Calls `visit` with the last cell in `range` of every column and row whose own style shows
/// there without a cell.
#[doc(hidden)]
pub fn visit_styled_tracks(
    sheet: &Sheet,
    styles: &Stylesheet,
    range: CellRange,
    mut visit: impl FnMut(CellRef),
) {
    let mut shows = shown_styles(styles);
    let CellRef { row, col, .. } = range.end;
    for run in sheet.col_style_runs() {
        if run.first <= col && shows(Some(run.xf)) {
            (run.first..=run.last.min(col))
                .filter(|&at| !sheet.col_hidden(at))
                .for_each(|at| visit(CellRef::new(row, at)));
        }
    }
    for (&at, &style) in sheet.row_styles.range(..=row) {
        if shows(Some(style)) && !sheet.row_hidden(at) {
            visit(CellRef::new(at, col));
        }
    }
}

/// Calls `visit` with the last cell of everything but drawings that shows something: values,
/// formulas, visible formats, links, tables with a fill and cells a condition fills.
#[doc(hidden)]
pub fn visit_printed_cells(
    model: &Workbook,
    id: SheetId,
    mut formats: impl FnMut(&[Range<u32>], &[Range<u32>]) -> crate::CellFormats,
    mut visit: impl FnMut(CellRef),
) {
    let Some(sheet) = model.sheet(id) else {
        return;
    };
    // One past the last row that each column or one to its right reaches.
    let mut reach = Vec::new();
    let mut include = |at: CellRef| {
        let col = at.col as usize;
        if reach.len() <= col {
            reach.resize(col + 1, 0);
        }
        reach[col] = reach[col].max(at.row + 1);
        visit(at);
    };
    let mut shows = shown_styles(&model.styles);
    let mut shown = |cell: &Cell| {
        !matches!(cell.value, CellValue::Empty) || cell.formula.is_some() || shows(cell.style)
    };
    for (at, cell) in sheet.iter_cells() {
        if shown(cell) && !sheet.row_hidden(at.row) && !sheet.col_hidden(at.col) {
            include(at);
        }
    }
    let links = sheet.hyperlinks.iter().map(|link| link.range);
    let merges = sheet.merges.iter().copied();
    let merges = merges.filter(|merge| sheet.cell(merge.start).is_some_and(&mut shown));
    let tables = model.tables.iter().filter_map(|table| {
        (table.sheet == id && table.style.iter().any(|element| colored(&element.format)))
            .then_some(table.range)
    });
    links
        .chain(merges)
        .chain(tables)
        .filter_map(|range| visible_end(sheet, range))
        .for_each(&mut include);
    for col in (1..reach.len()).rev() {
        reach[col - 1] = reach[col - 1].max(reach[col]);
    }
    let reached = |at: CellRef| {
        reach
            .get(at.col as usize)
            .is_some_and(|&past| past > at.row)
    };
    // A filled empty cell that anchors one of these shows beyond what is reached.
    let wide = sheet.merges.iter().filter(|merge| !reached(merge.end));
    let wide: Vec<_> = wide.map(|merge| merge.start).collect();
    let mut merge_index = None;
    for range in filling_ranges(sheet) {
        let mut open = range;
        let mut hidden = (Vec::new(), Vec::new());
        if !wide.iter().any(|&start| range.contains(start)) {
            // Cells above and left of what is reached cannot extend the print.
            let col = reach.partition_point(|&past| past > range.end.row) as u32;
            let row = reach.get(range.end.col as usize).copied().unwrap_or(0);
            open.start.col = open.start.col.max(col);
            open.start.row = open.start.row.max(row);
            if open.start.col > open.end.col || open.start.row > open.end.row {
                continue;
            }
            let (start, end) = (open.start, open.end);
            hidden.0.extend(sheet.hidden_row_spans(start.row..=end.row));
            hidden.1.extend(sheet.hidden_col_spans(start.col..=end.col));
        }
        let rows = visible_runs(&hidden.0, open.start.row..open.end.row + 1);
        let cols = visible_runs(&hidden.1, open.start.col..open.end.col + 1);
        if rows.is_empty() || cols.is_empty() {
            continue;
        }
        let effects = formats(&rows, &cols);
        if effects.is_empty() {
            continue;
        }
        for ((row, col), format) in effects {
            let at = CellRef::new(row, col);
            if !open.contains(at) || !colored(&format) {
                continue;
            }
            let merges = merge_index
                .get_or_insert_with(|| crate::MergeIndex::new(&sheet.merges, 0..=MAX_ROWS - 1));
            let last = match merges.covering(at) {
                Some(merge) if merge.start == at => visible_end(sheet, merge),
                Some(_) => None,
                None => (!sheet.row_hidden(row) && !sheet.col_hidden(col)).then_some(at),
            };
            if let Some(last) = last {
                visit(last);
            }
        }
    }
}

/// The places of the charts and of `pictures`, or without these of every drawing in the file.
fn print_drawings(
    source: Option<(&PreservedPackage, usize)>,
    sheet: &Sheet,
    pictures: Option<&[SheetPicture]>,
) -> Result<impl Iterator<Item = TurnedAnchor>, String> {
    let live = pictures.unwrap_or_default().iter();
    let mut drawings: Vec<_> = live.map(turned_anchor).collect();
    let mut hidden_anchors = HashMap::<String, HashSet<usize>>::new();
    let mut limit = None;
    let visit = |object: SourceObject| {
        match object {
            SourceObject::Object(object) if !object.hidden => {
                if pictures.is_none() {
                    drawings.extend(object.anchor.map(|anchor| (anchor, object.turn)));
                }
            }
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
    };
    if let Some((package, index)) = source {
        let mut budget = InspectionBudget {
            nodes: u64::MAX,
            bytes: u64::MAX,
        };
        let _ = package.visit_source_sheet_objects(index, &mut budget, visit);
    }
    if let Some(part) = limit {
        return Err(format!("drawing inspection limit exceeded in {part}"));
    }
    let charts = sheet.charts.iter().filter(move |chart| {
        !hidden_anchors
            .get(&chart.drawing)
            .is_some_and(|anchors| anchors.contains(&chart.anchor_index))
    });
    let charts = charts.map(|chart| (chart.anchor, Default::default()));
    Ok(charts.chain(drawings))
}

/// Calls `visit` with the last cell of every chart of a sheet and of `pictures`, which lie where the
/// sheet shows them now, not where its file left them.
#[doc(hidden)]
pub fn visit_print_drawings(
    source: Option<(&PreservedPackage, usize)>,
    sheet: &Sheet,
    geometry: &GridGeometry,
    pictures: &[SheetPicture],
    mut visit: impl FnMut(CellRef),
) -> Result<(), String> {
    let drawing = |anchor| {
        if let Ok(anchor) = resolve_reach(anchor, geometry, (0, 0)) {
            let rect = anchor.rect;
            let bottom = ((rect.y + rect.h) as f32).next_down();
            let right = ((rect.x + rect.w) as f32).next_down();
            visit(CellRef::new(
                geometry.row_at_y(bottom).min(MAX_ROWS - 1),
                geometry.col_at_x(right).min(MAX_COLS - 1),
            ));
        }
    };
    print_drawings(source, sheet, Some(pictures))?.for_each(drawing);
    Ok(())
}

fn drawing_range(
    source: Option<(&PreservedPackage, usize)>,
    sheet: &Sheet,
    geometry: &GridGeometry,
    pictures: Option<&[SheetPicture]>,
) -> Result<Option<CellRange>, String> {
    let mut viewport = None;
    grow_to_drawings(
        &mut viewport,
        geometry,
        print_drawings(source, sheet, pictures)?,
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
    Ok(drawn)
}

fn print_ranges(
    used: Option<CellRange>,
    drawn: Option<CellRange>,
    mut ranges: SheetPrintRanges,
    from_a1: bool,
) -> SheetPrintRanges {
    let mut extent = match (used, drawn) {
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
        (None, None) if from_a1 => CellRange::new(CellRef::new(0, 0), CellRef::new(0, 0)),
        (used, drawn) => used.or(drawn).unwrap_or_else(empty_sheet_range),
    };
    if from_a1 {
        extent.start = CellRef::new(0, 0);
    }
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
    ranges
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

#[cfg(test)]
mod tests {
    use xlsx_model::{Border, BorderEdge, BorderStyle, Color, ConditionalFormatting};

    use super::*;

    #[test]
    fn the_printed_range_ends_at_the_last_cell_that_shows_something() {
        let mut styles = Stylesheet::default();
        let mut format = styles.cell_format(None);
        format.font.bold = true;
        let bold = styles.intern_cell_format(&format).unwrap();
        format.border = Border {
            bottom: Some(BorderEdge {
                style: BorderStyle::Thin,
                color: None,
            }),
            ..Border::default()
        };
        let edged = styles.intern_cell_format(&format).unwrap();
        format.border = Border::default();
        let mut filled = |rgb: &str| {
            format.fill = Fill::Solid(Color::Rgb(rgb.into()));
            styles.intern_cell_format(&format).unwrap()
        };
        let (white, green) = (filled("#FFFFFF"), filled("#00FF00"));
        let empty = |style| Cell {
            style,
            ..Cell::default()
        };
        let mut sheet = Sheet::new("Data");
        let range = |sheet: &Sheet| {
            let model = Workbook {
                sheets: vec![sheet.clone()],
                styles: styles.clone(),
                ..Workbook::default()
            };
            let mut end: Option<CellRef> = None;
            visit_printed_cells(
                &model,
                SheetId(0),
                |_, _| crate::CellFormats::new(),
                |at| {
                    end = Some(end.map_or(at, |end| {
                        CellRef::new(end.row.max(at.row), end.col.max(at.col))
                    }));
                },
            );
            end.map(|end| CellRange::new(CellRef::new(0, 0), end).to_a1())
        };
        sheet.set_cell(CellRef::new(5_000, 40), empty(bold));
        assert_eq!(range(&sheet), None);
        sheet.set_cell(
            CellRef::new(4, 2),
            Cell {
                value: CellValue::Number { value: 1.0 },
                ..Cell::default()
            },
        );
        sheet.merges.push(CellRange::parse_a1("B900:D900").unwrap());
        assert_eq!(range(&sheet).as_deref(), Some("A1:C5"));
        sheet.set_cell(CellRef::new(6, 1), empty(edged));
        assert_eq!(range(&sheet).as_deref(), Some("A1:C7"));
        sheet.set_cell(CellRef::new(8, 0), empty(bold));
        sheet.conditional_formats.push(ConditionalFormatting {
            sqref: "A9:A9 F1".into(),
            rules: Vec::new(),
        });
        assert_eq!(range(&sheet).as_deref(), Some("A1:C7"));
        sheet.set_cell(CellRef::new(700, 0), empty(white));
        assert_eq!(range(&sheet).as_deref(), Some("A1:C7"));
        sheet.set_cell(CellRef::new(11, 0), empty(green));
        assert_eq!(range(&sheet).as_deref(), Some("A1:C12"));
    }

    #[test]
    fn split_ranges_are_asked_together_and_only_when_a_rule_can_fill() {
        let rule = |fill: Option<&str>| xlsx_model::ConditionalFormatRule {
            id: "r".into(),
            rule_type: "expression".into(),
            operator: None,
            formulas: vec!["TRUE".into()],
            priority: 1,
            dxf_id: None,
            format: xlsx_model::DifferentialFormat {
                bold: Some(true),
                fill: fill.map(Into::into),
                ..Default::default()
            },
            raw_xml: None,
        };
        let format = std::sync::Arc::new(rule(Some("#ff0000")).format);
        let fill = |rows: std::ops::Range<u32>, cols: std::ops::Range<u32>| -> crate::CellFormats {
            rows.flat_map(|row| cols.clone().map(move |col| (row, col)))
                .map(|at| (at, format.clone()))
                .collect()
        };
        let ask = |sheet: &Sheet| {
            let model = Workbook {
                sheets: vec![sheet.clone()],
                ..Workbook::default()
            };
            crate::MERGE_INDEXES.set(0);
            let mut asked = 0;
            let mut end = None;
            let formats = |rows: &[Range<u32>], cols: &[Range<u32>]| {
                asked += 1;
                fill(rows[0].clone(), cols[0].clone())
            };
            visit_printed_cells(&model, SheetId(0), formats, |at| {
                end = end.max(Some((at.row, at.col)));
            });
            let end = end.map(|(row, col)| CellRef::new(row, col));
            (asked, crate::MERGE_INDEXES.get(), end)
        };
        let mut sheet = Sheet::new("Data");
        sheet.merges = (0..3_000)
            .map(|row| CellRange::new(CellRef::new(row, 6), CellRef::new(row, 7)))
            .collect();
        let split = |fill| {
            (50..2_050).map(move |row| ConditionalFormatting {
                sqref: format!("A{0}:F{0}", row + 1),
                rules: vec![rule(fill)],
            })
        };
        sheet.conditional_formats = split(None).collect();
        assert_eq!(ask(&sheet), (0, 0, None));
        sheet.conditional_formats = split(Some("#ff0000")).collect();
        assert_eq!(ask(&sheet), (1, 1, Some(CellRef::new(2_049, 5))));
        let long = ["A1:F4000", "A4001:F8000"].map(|sqref| ConditionalFormatting {
            sqref: sqref.into(),
            rules: vec![rule(Some("#ff0000"))],
        });
        sheet.conditional_formats = long.into();
        assert_eq!(ask(&sheet), (0, 0, None));
        let beside_large = ["A1:F1048576 A62:F1048576", "A1:F61"];
        let beside_large = beside_large.map(|sqref| ConditionalFormatting {
            sqref: sqref.into(),
            rules: vec![rule(Some("#ff0000"))],
        });
        sheet.conditional_formats = beside_large.into();
        assert_eq!(ask(&sheet), (1, 1, Some(CellRef::new(60, 5))));
    }
}
