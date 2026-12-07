use xlsx_model::CellRange;

const PT_PER_IN: f64 = 72.0;
const MM_PER_IN: f64 = 25.4;

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct PaperSize {
    pub width_pt: f64,
    pub height_pt: f64,
}

impl PaperSize {
    /// Default paper size when no paper code is present.
    pub const LETTER: Self = Self::inches(8.5, 11.0);

    const fn inches(width: f64, height: f64) -> Self {
        Self {
            width_pt: width * PT_PER_IN,
            height_pt: height * PT_PER_IN,
        }
    }

    fn millimeters(width: f64, height: f64) -> Self {
        Self::inches(width / MM_PER_IN, height / MM_PER_IN)
    }
}

/// Looks up SpreadsheetML paper dimensions as listed, before applying page orientation.
pub fn paper_size_for_code(code: u32) -> Option<PaperSize> {
    Some(match code {
        1 | 2 | 18 => PaperSize::LETTER,
        3 | 17 => PaperSize::inches(11.0, 17.0),
        4 => PaperSize::inches(17.0, 11.0),
        5 => PaperSize::inches(8.5, 14.0),
        6 => PaperSize::inches(5.5, 8.5),
        7 => PaperSize::inches(7.25, 10.5),
        8 | 67 => PaperSize::millimeters(297.0, 420.0),
        9 | 10 | 55 => PaperSize::millimeters(210.0, 297.0),
        11 | 61 => PaperSize::millimeters(148.0, 210.0),
        12 | 33 | 42 => PaperSize::millimeters(250.0, 353.0),
        13 | 62 => PaperSize::millimeters(182.0, 257.0),
        14 | 41 => PaperSize::inches(8.5, 13.0),
        15 => PaperSize::millimeters(215.0, 275.0),
        16 => PaperSize::inches(10.0, 14.0),
        19 => PaperSize::inches(3.875, 8.875),
        20 => PaperSize::inches(4.125, 9.5),
        21 => PaperSize::inches(4.5, 10.375),
        22 => PaperSize::inches(4.75, 11.0),
        23 => PaperSize::inches(5.0, 11.5),
        24 => PaperSize::inches(17.0, 22.0),
        25 => PaperSize::inches(22.0, 34.0),
        26 => PaperSize::inches(34.0, 44.0),
        27 => PaperSize::millimeters(110.0, 220.0),
        28 => PaperSize::millimeters(162.0, 229.0),
        29 => PaperSize::millimeters(324.0, 458.0),
        30 => PaperSize::millimeters(229.0, 324.0),
        31 => PaperSize::millimeters(114.0, 162.0),
        32 => PaperSize::millimeters(114.0, 229.0),
        34 => PaperSize::millimeters(176.0, 250.0),
        35 => PaperSize::millimeters(176.0, 125.0),
        36 => PaperSize::millimeters(110.0, 230.0),
        37 => PaperSize::inches(3.875, 7.5),
        38 => PaperSize::inches(3.625, 6.5),
        39 => PaperSize::inches(14.875, 11.0),
        40 => PaperSize::inches(8.5, 12.0),
        43 => PaperSize::millimeters(200.0, 148.0),
        44 => PaperSize::inches(9.0, 11.0),
        45 => PaperSize::inches(10.0, 11.0),
        46 => PaperSize::inches(15.0, 11.0),
        47 => PaperSize::millimeters(220.0, 220.0),
        50 | 56 => PaperSize::inches(9.275, 12.0),
        51 => PaperSize::inches(9.275, 15.0),
        52 => PaperSize::inches(11.69, 18.0),
        53 => PaperSize::millimeters(236.0, 322.0),
        54 => PaperSize::inches(8.275, 11.0),
        57 => PaperSize::millimeters(227.0, 356.0),
        58 => PaperSize::millimeters(305.0, 487.0),
        59 => PaperSize::inches(8.5, 12.69),
        60 => PaperSize::millimeters(210.0, 330.0),
        63 | 68 => PaperSize::millimeters(322.0, 445.0),
        64 => PaperSize::millimeters(174.0, 235.0),
        65 => PaperSize::millimeters(201.0, 276.0),
        66 => PaperSize::millimeters(420.0, 594.0),
        _ => return None,
    })
}

/// Converts a positive paper width or height with an `mm`, `cm`, or `in` suffix to points.
pub fn parse_paper_dimension(value: &str) -> Option<f64> {
    let value = value.trim();
    let (amount, unit) = value.split_at_checked(value.len().checked_sub(2)?)?;
    let inches_per_unit = match unit {
        "mm" => 1.0 / MM_PER_IN,
        "cm" => 10.0 / MM_PER_IN,
        "in" => 1.0,
        _ => return None,
    };
    if !amount
        .split('.')
        .all(|digits| !digits.is_empty() && digits.bytes().all(|byte| byte.is_ascii_digit()))
    {
        return None;
    }
    let points = amount.parse::<f64>().ok()? * inches_per_unit * PT_PER_IN;
    (points.is_finite() && points > 0.0).then_some(points)
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Margins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

impl Margins {
    pub const EXCEL_NORMAL: Self = Self {
        left: 0.7 * PT_PER_IN,
        right: 0.7 * PT_PER_IN,
        top: 0.75 * PT_PER_IN,
        bottom: 0.75 * PT_PER_IN,
        header: 0.3 * PT_PER_IN,
        footer: 0.3 * PT_PER_IN,
    };

    /// Subtracts the four page margins, with headers and footers already inside the top and bottom margins.
    fn printable_size(self, paper: PaperSize) -> (f64, f64) {
        (
            paper.width_pt - self.left - self.right,
            paper.height_pt - self.top - self.bottom,
        )
    }
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum PrintScaling {
    Percent(u32),
    /// A page limit of zero leaves that axis unconstrained.
    FitTo { width_pages: u32, height_pages: u32 },
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum PageOrder {
    DownThenOver,
    OverThenDown,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PrintLayoutInput<'a> {
    /// Paper dimensions before the landscape swap.
    pub paper: PaperSize,
    pub orientation_landscape: bool,
    pub margins: Margins,
    pub scaling: PrintScaling,
    /// Track sizes cover all area and title indices. Hidden tracks have size zero.
    pub row_heights_pt: &'a [f64],
    pub col_widths_pt: &'a [f64],
    pub areas: &'a [CellRange],
    /// Inclusive zero-based title row indices.
    pub title_rows: Option<(u32, u32)>,
    /// Inclusive zero-based title column indices.
    pub title_cols: Option<(u32, u32)>,
    /// The `brk` ID is the one-based last row before the break and the zero-based first row after it.
    pub row_breaks: &'a [u32],
    /// The `brk` ID is the one-based last column before the break and the zero-based first column after it.
    pub col_breaks: &'a [u32],
    pub page_order: PageOrder,
    pub center_horizontally: bool,
    pub center_vertically: bool,
    /// Row heading width and column heading height in sheet points.
    pub headings: Option<(f64, f64)>,
}

/// A page with inclusive zero-based row and column ranges.
#[derive(Debug, Clone, PartialEq)]
pub struct PrintPage {
    pub area_index: usize,
    pub paper: PaperSize,
    pub scale: f64,
    pub content_origin_pt: (f64, f64),
    /// Scaled extent before clipping to the printable box.
    pub content_size_pt: (f64, f64),
    pub rows: (u32, u32),
    pub cols: (u32, u32),
    pub repeated_rows: Option<(u32, u32)>,
    pub repeated_cols: Option<(u32, u32)>,
}

/// Starts each area on a new page and emits its Cartesian product of row and column bands in page order.
pub fn paginate(input: &PrintLayoutInput<'_>) -> Vec<PrintPage> {
    if input.areas.is_empty() {
        return Vec::new();
    }

    let mut paper = input.paper;
    if input.orientation_landscape {
        std::mem::swap(&mut paper.width_pt, &mut paper.height_pt);
    }
    let (printable_width, printable_height) = input.margins.printable_size(paper);
    let (heading_width, heading_height) = input.headings.unwrap_or((0.0, 0.0));
    let rows = Axis::new(
        input.row_heights_pt,
        input.title_rows,
        heading_height,
        printable_height,
    );
    let cols = Axis::new(
        input.col_widths_pt,
        input.title_cols,
        heading_width,
        printable_width,
    );
    let scale = effective_scale(input, &rows, &cols);
    let (row_breaks, col_breaks) = match input.scaling {
        PrintScaling::Percent(_) => (
            sorted_breaks(input.row_breaks),
            sorted_breaks(input.col_breaks),
        ),
        PrintScaling::FitTo { .. } => (Vec::new(), Vec::new()),
    };

    let mut pages = Vec::new();
    for (area_index, area) in input.areas.iter().enumerate() {
        let row_bands: Vec<_> = rows
            .bands((area.start.row, area.end.row), scale, &row_breaks)
            .collect();
        let col_bands: Vec<_> = cols
            .bands((area.start.col, area.end.col), scale, &col_breaks)
            .collect();
        let mut push_page = |row: &Band, col: &Band| {
            let width = col.content_pt * scale;
            let height = row.content_pt * scale;
            pages.push(PrintPage {
                area_index,
                paper,
                scale,
                content_origin_pt: (
                    content_origin(
                        input.margins.left,
                        printable_width,
                        width,
                        input.center_horizontally,
                    ),
                    content_origin(
                        input.margins.top,
                        printable_height,
                        height,
                        input.center_vertically,
                    ),
                ),
                content_size_pt: (width, height),
                rows: row.range,
                cols: col.range,
                repeated_rows: row.repeated_titles,
                repeated_cols: col.repeated_titles,
            });
        };
        match input.page_order {
            PageOrder::DownThenOver => {
                for col in &col_bands {
                    for row in &row_bands {
                        push_page(row, col);
                    }
                }
            }
            PageOrder::OverThenDown => {
                for row in &row_bands {
                    for col in &col_bands {
                        push_page(row, col);
                    }
                }
            }
        }
    }
    pages
}

/// Clamps Percent to 10–400 or takes the minimum of each area's largest whole 10–100 fit, ignoring manual breaks.
fn effective_scale(input: &PrintLayoutInput<'_>, rows: &Axis<'_>, cols: &Axis<'_>) -> f64 {
    let percent = match input.scaling {
        PrintScaling::Percent(percent) => percent.clamp(10, 400),
        PrintScaling::FitTo {
            width_pages,
            height_pages,
        } => input
            .areas
            .iter()
            .map(|area| {
                (10..=100)
                    .rev()
                    .find(|&percent| {
                        let scale = f64::from(percent) / 100.0;
                        cols.fits((area.start.col, area.end.col), scale, width_pages)
                            && rows.fits((area.start.row, area.end.row), scale, height_pages)
                    })
                    .unwrap_or(10)
            })
            .min()
            .unwrap_or(100),
    };
    f64::from(percent) / 100.0
}

/// Centers the scaled band, titles, and headings in the printable extent when requested, or starts at the margin.
fn content_origin(margin: f64, printable: f64, content: f64, centered: bool) -> f64 {
    if centered {
        margin + (printable - content) / 2.0
    } else {
        margin
    }
}

fn sorted_breaks(breaks: &[u32]) -> Vec<u32> {
    let mut breaks = breaks.to_vec();
    breaks.sort_unstable();
    breaks.dedup();
    breaks
}

#[derive(Debug, Clone, PartialEq)]
struct Axis<'a> {
    tracks: &'a [f64],
    titles: Option<(u32, u32)>,
    title_pt: f64,
    heading_pt: f64,
    printable_pt: f64,
}

#[derive(Debug, Clone, PartialEq)]
struct Band {
    range: (u32, u32),
    repeated_titles: Option<(u32, u32)>,
    content_pt: f64,
    fits: bool,
}

impl<'a> Axis<'a> {
    fn new(
        tracks: &'a [f64],
        titles: Option<(u32, u32)>,
        heading_pt: f64,
        printable_pt: f64,
    ) -> Self {
        let title_pt = titles.map_or(0.0, |(first, last)| {
            tracks[first as usize..=last as usize].iter().sum()
        });
        Self {
            tracks,
            titles,
            title_pt,
            heading_pt,
            printable_pt,
        }
    }

    /// Repeats title tracks only when this band begins after the last title track.
    fn repeated_titles(&self, start: u32) -> Option<(u32, u32)> {
        self.titles.filter(|&(_, last)| start > last)
    }

    /// Track space is the printable extent divided by scale, less repeated titles and headings.
    /// Breaks at overflow or manual breaks, leaving oversized tracks whole and ignoring zero-size tracks for overflow.
    fn bands<'b>(
        &'b self,
        (first, last): (u32, u32),
        scale: f64,
        breaks: &'b [u32],
    ) -> impl Iterator<Item = Band> + 'b {
        let mut indices = (first..=last).peekable();
        let mut breaks = &breaks[breaks.partition_point(|&index| index < first)..];
        let sheet_space = self.printable_pt / scale;
        std::iter::from_fn(move || {
            let start = indices.next()?;
            if breaks.first() == Some(&start) {
                breaks = &breaks[1..];
            }
            let repeated_titles = self.repeated_titles(start);
            let title_pt = repeated_titles.map_or(0.0, |_| self.title_pt);
            let available = sheet_space - title_pt - self.heading_pt;
            let mut end = start;
            let mut size = self.tracks[start as usize];
            while let Some(&next) = indices.peek() {
                let track = self.tracks[next as usize];
                if breaks.first() == Some(&next)
                    || (track > 0.0 && size > 0.0 && size + track > available)
                {
                    break;
                }
                size += track;
                end = next;
                let _ = indices.next();
            }
            Some(Band {
                range: (start, end),
                repeated_titles,
                content_pt: size + title_pt + self.heading_pt,
                fits: size <= available,
            })
        })
    }

    fn fits(&self, range: (u32, u32), scale: f64, page_limit: u32) -> bool {
        page_limit == 0
            || self
                .bands(range, scale, &[])
                .enumerate()
                .all(|(index, band)| index < page_limit as usize && band.fits)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn letter<'a>(
        rows: &'a [f64],
        cols: &'a [f64],
        areas: &'a [CellRange],
    ) -> PrintLayoutInput<'a> {
        PrintLayoutInput {
            paper: PaperSize::LETTER,
            orientation_landscape: false,
            margins: Margins::EXCEL_NORMAL,
            scaling: PrintScaling::Percent(100),
            row_heights_pt: rows,
            col_widths_pt: cols,
            areas,
            title_rows: None,
            title_cols: None,
            row_breaks: &[],
            col_breaks: &[],
            page_order: PageOrder::DownThenOver,
            center_horizontally: false,
            center_vertically: false,
            headings: None,
        }
    }

    fn area(a1: &str) -> CellRange {
        CellRange::parse_a1(a1).unwrap()
    }

    fn assert_pt(actual: f64, expected: f64) {
        assert!(
            (actual - expected).abs() < 1e-9,
            "{actual}pt, expected {expected}pt"
        );
    }

    fn bands(pages: &[PrintPage]) -> Vec<((u32, u32), (u32, u32))> {
        pages.iter().map(|page| (page.rows, page.cols)).collect()
    }

    #[test]
    fn letter_uses_top_and_bottom_margins_without_subtracting_header_or_footer() {
        let rows = [15.0; 92];
        let areas = [area("A1:A92")];
        let input = letter(&rows, &[100.0], &areas);
        let available = (11.0 * 72.0 - 2.0 * 0.75 * 72.0) / 1.0;
        let rows_per_page = (available / 15.0_f64).floor() as u32;
        assert_eq!(rows_per_page, 45);

        let pages = paginate(&input);
        assert_eq!(
            bands(&pages),
            [
                ((0, rows_per_page - 1), (0, 0)),
                ((rows_per_page, 2 * rows_per_page - 1), (0, 0)),
                ((2 * rows_per_page, 91), (0, 0)),
            ]
        );
        assert_eq!(pages[0].paper, PaperSize::LETTER);
        assert_eq!(pages[0].content_origin_pt, (0.7 * 72.0, 0.75 * 72.0));
        assert_eq!(pages[0].content_size_pt, (100.0, 45.0 * 15.0));
        assert_eq!(pages[2].content_size_pt, (100.0, 2.0 * 15.0));
    }

    #[test]
    fn landscape_swaps_paper_axes_before_breaking() {
        let rows = [15.0; 34];
        let areas = [area("A1:B34")];
        let mut input = letter(&rows, &[300.0, 300.0], &areas);
        input.orientation_landscape = true;
        let available = 8.5 * 72.0 - 2.0 * 0.75 * 72.0;
        let rows_per_page = (available / 15.0_f64).floor() as u32;

        let pages = paginate(&input);
        assert_eq!(
            bands(&pages),
            [
                ((0, rows_per_page - 1), (0, 1)),
                ((rows_per_page, 33), (0, 1)),
            ]
        );
        assert_eq!(pages[0].paper.width_pt, 11.0 * 72.0);
        assert_eq!(pages[0].paper.height_pt, 8.5 * 72.0);
    }

    #[test]
    fn paper_codes_use_the_dimensions_in_the_paper_size_table() {
        for (code, width_in, height_in) in [
            (1, 8.5, 11.0),
            (4, 17.0, 11.0),
            (5, 8.5, 14.0),
            (8, 297.0 / 25.4, 420.0 / 25.4),
            (9, 210.0 / 25.4, 297.0 / 25.4),
            (11, 148.0 / 25.4, 210.0 / 25.4),
            (13, 182.0 / 25.4, 257.0 / 25.4),
            (68, 322.0 / 25.4, 445.0 / 25.4),
        ] {
            let paper = paper_size_for_code(code).unwrap();
            assert_pt(paper.width_pt, width_in * 72.0);
            assert_pt(paper.height_pt, height_in * 72.0);
        }
        assert_eq!(paper_size_for_code(1), Some(PaperSize::LETTER));
        for code in [0, 48, 49, 69] {
            assert_eq!(paper_size_for_code(code), None);
        }
        for code in (1..=47).chain(50..=68) {
            assert!(paper_size_for_code(code).is_some(), "paper code {code}");
        }
    }

    #[test]
    fn parses_custom_paper_dimensions_in_points() {
        assert_pt(parse_paper_dimension("210mm").unwrap(), 210.0 * 72.0 / 25.4);
        assert_pt(parse_paper_dimension("8.5in").unwrap(), 8.5 * 72.0);
        assert_pt(parse_paper_dimension("21cm").unwrap(), 21.0 * 72.0 / 2.54);
        for value in ["junk", "210", "mm", "0in", "-1mm", "NaNcm", "1e2mm"] {
            assert_eq!(parse_paper_dimension(value), None);
        }
    }

    #[test]
    fn percent_clamps_to_ten_through_four_hundred() {
        let areas = [area("A1")];
        let mut input = letter(&[15.0], &[50.0], &areas);
        for (percent, scale) in [(0, 10.0 / 100.0), (500, 400.0 / 100.0)] {
            input.scaling = PrintScaling::Percent(percent);
            let pages = paginate(&input);
            assert_eq!(pages[0].scale, scale);
            assert_eq!(pages[0].content_size_pt, (50.0 * scale, 15.0 * scale));
        }
    }

    #[test]
    fn fit_one_by_one_uses_the_largest_whole_percentage() {
        let areas = [area("A1:C2")];
        let mut input = letter(&[100.0; 2], &[240.0; 3], &areas);
        input.scaling = PrintScaling::FitTo {
            width_pages: 1,
            height_pages: 1,
        };
        let scale = 71.0 / 100.0;
        let available = 8.5 * 72.0 - 2.0 * 0.7 * 72.0;
        assert_pt(3.0 * 240.0 * scale, available);
        assert!(3.0 * 240.0 * (72.0 / 100.0) > available);

        let pages = paginate(&input);
        assert_eq!(bands(&pages), [((0, 1), (0, 2))]);
        assert_eq!(pages[0].scale, scale);
        assert_pt(pages[0].content_size_pt.0, available);
    }

    #[test]
    fn fit_to_width_leaves_height_unconstrained() {
        let rows = [15.0; 100];
        let areas = [area("A1:B100")];
        let mut input = letter(&rows, &[350.0; 2], &areas);
        input.scaling = PrintScaling::FitTo {
            width_pages: 1,
            height_pages: 0,
        };
        let scale = 73.0 / 100.0;
        let rows_per_page = ((11.0 * 72.0 - 2.0 * 0.75 * 72.0) / scale / 15.0_f64).floor() as u32;

        let pages = paginate(&input);
        assert_eq!(
            bands(&pages),
            [
                ((0, rows_per_page - 1), (0, 1)),
                ((rows_per_page, 99), (0, 1)),
            ]
        );
        assert!(pages.iter().all(|page| page.scale == scale));
    }

    #[test]
    fn fit_to_height_counts_greedy_bands_and_leaves_width_unconstrained() {
        let areas = [area("A1:A3")];
        let mut input = letter(&[400.0; 3], &[700.0], &areas);
        input.scaling = PrintScaling::FitTo {
            width_pages: 0,
            height_pages: 2,
        };
        let available = 11.0 * 72.0 - 2.0 * 0.75 * 72.0;
        let scale = (available / (2.0 * 400.0) * 100.0_f64).floor() / 100.0;
        let pages = paginate(&input);
        assert_eq!(bands(&pages), [((0, 1), (0, 0)), ((2, 2), (0, 0))]);
        assert!(pages.iter().all(|page| page.scale == scale));
    }

    #[test]
    fn fit_checks_single_track_clipping_and_uses_the_lowest_area_scale() {
        let areas = [area("A1"), area("B1")];
        let mut input = letter(&[15.0], &[600.0, 1000.0], &areas);
        input.scaling = PrintScaling::FitTo {
            width_pages: 1,
            height_pages: 1,
        };
        let available = 8.5 * 72.0 - 2.0 * 0.7 * 72.0;
        let scale = (available / 1000.0_f64 * 100.0).floor() / 100.0;
        let pages = paginate(&input);
        assert_eq!(bands(&pages), [((0, 0), (0, 0)), ((0, 0), (1, 1))]);
        assert!(pages.iter().all(|page| page.scale == scale));
    }

    #[test]
    fn fit_uses_ten_percent_when_no_allowed_percentage_fits() {
        let areas = [area("A1:B1")];
        let mut input = letter(&[15.0], &[3000.0; 2], &areas);
        input.scaling = PrintScaling::FitTo {
            width_pages: 1,
            height_pages: 1,
        };
        let pages = paginate(&input);
        assert_eq!(bands(&pages), [((0, 0), (0, 0)), ((0, 0), (1, 1))]);
        assert!(pages.iter().all(|page| page.scale == 10.0 / 100.0));
    }

    #[test]
    fn manual_break_ids_start_row_and_column_bands_at_their_zero_based_index() {
        let areas = [area("A1:D4")];
        let mut input = letter(&[15.0; 4], &[50.0; 4], &areas);
        input.row_breaks = &[4, 2, 0, 2];
        input.col_breaks = &[3, 0, 3];
        assert_eq!(
            bands(&paginate(&input)),
            [
                ((0, 1), (0, 2)),
                ((2, 3), (0, 2)),
                ((0, 1), (3, 3)),
                ((2, 3), (3, 3)),
            ]
        );
        input.page_order = PageOrder::OverThenDown;
        assert_eq!(
            bands(&paginate(&input)),
            [
                ((0, 1), (0, 2)),
                ((0, 1), (3, 3)),
                ((2, 3), (0, 2)),
                ((2, 3), (3, 3)),
            ]
        );
    }

    #[test]
    fn fit_ignores_manual_breaks_on_both_axes() {
        let areas = [area("A1:C3")];
        let mut input = letter(&[15.0; 3], &[50.0; 3], &areas);
        input.row_breaks = &[1, 2];
        input.col_breaks = &[1, 2];
        input.scaling = PrintScaling::FitTo {
            width_pages: 1,
            height_pages: 1,
        };
        let pages = paginate(&input);
        assert_eq!(bands(&pages), [((0, 2), (0, 2))]);
        assert_eq!(pages[0].scale, 100.0 / 100.0);
        assert_eq!(pages[0].content_size_pt, (3.0 * 50.0, 3.0 * 15.0));
    }

    #[test]
    fn oversized_rows_get_a_band_to_themselves() {
        let oversized = 11.0 * 72.0 - 2.0 * 0.75 * 72.0 + 1.0;
        let pages = paginate(&letter(
            &[15.0, oversized, 15.0],
            &[50.0],
            &[area("A1:A3")],
        ));
        assert_eq!(
            bands(&pages),
            [((0, 0), (0, 0)), ((1, 1), (0, 0)), ((2, 2), (0, 0))]
        );
        assert_eq!(pages[1].content_size_pt, (50.0, oversized));
    }

    #[test]
    fn hidden_rows_stay_with_neighboring_rows_even_at_or_above_capacity() {
        let available = 11.0 * 72.0 - 2.0 * 0.75 * 72.0;
        let pages = paginate(&letter(
            &[
                0.0,
                available + 1.0,
                0.0,
                15.0,
                0.0,
                available - 15.0,
                0.0,
                15.0,
                0.0,
            ],
            &[50.0],
            &[area("A1:A9")],
        ));
        assert_eq!(
            bands(&pages),
            [((0, 2), (0, 0)), ((3, 6), (0, 0)), ((7, 8), (0, 0))]
        );
        assert_eq!(pages[1].content_size_pt.1, available);
    }

    #[test]
    fn each_area_starts_a_new_page_in_input_order() {
        let pages = paginate(&letter(
            &[15.0; 4],
            &[50.0],
            &[area("A3:A4"), area("A1:A2")],
        ));
        assert_eq!(bands(&pages), [((2, 3), (0, 0)), ((0, 1), (0, 0))]);
        assert_eq!(pages[0].area_index, 0);
        assert_eq!(pages[1].area_index, 1);
    }

    #[test]
    fn title_rows_repeat_only_below_the_title_range_and_reduce_each_band() {
        let areas = [area("A1:A5"), area("A5")];
        let mut input = letter(&[100.0, 200.0, 200.0, 200.0, 200.0], &[50.0], &areas);
        input.title_rows = Some((0, 1));
        let pages = paginate(&input);
        assert_eq!(
            bands(&pages),
            [
                ((0, 2), (0, 0)),
                ((3, 3), (0, 0)),
                ((4, 4), (0, 0)),
                ((4, 4), (0, 0)),
            ]
        );
        assert_eq!(pages[0].repeated_rows, None);
        assert_eq!(pages[0].content_size_pt.1, 100.0 + 200.0 + 200.0);
        for page in &pages[1..] {
            assert_eq!(page.repeated_rows, Some((0, 1)));
            assert_eq!(page.content_size_pt.1, 100.0 + 200.0 + 200.0);
        }
    }

    #[test]
    fn title_columns_reduce_capacity_after_the_first_band() {
        let areas = [area("A1:D1")];
        let mut input = letter(&[15.0], &[100.0, 400.0, 210.0, 210.0], &areas);
        input.title_cols = Some((0, 0));
        let pages = paginate(&input);
        assert_eq!(
            bands(&pages),
            [((0, 0), (0, 1)), ((0, 0), (2, 2)), ((0, 0), (3, 3))]
        );
        assert_eq!(pages[0].repeated_cols, None);
        assert_eq!(pages[0].content_size_pt.0, 100.0 + 400.0);
        for page in &pages[1..] {
            assert_eq!(page.repeated_cols, Some((0, 0)));
            assert_eq!(page.content_size_pt.0, 100.0 + 210.0);
        }
    }

    #[test]
    fn fit_counts_repeated_titles_and_headings() {
        let areas = [area("B1:C1")];
        let mut input = letter(&[15.0], &[200.0, 200.0, 200.0], &areas);
        input.title_cols = Some((0, 0));
        input.headings = Some((20.0, 0.0));
        input.scaling = PrintScaling::FitTo {
            width_pages: 1,
            height_pages: 0,
        };
        let available = 8.5 * 72.0 - 2.0 * 0.7 * 72.0;
        let content = 3.0 * 200.0 + 20.0;
        let scale = (available / content * 100.0_f64).floor() / 100.0;
        let pages = paginate(&input);
        assert_eq!(bands(&pages), [((0, 0), (1, 2))]);
        assert_eq!(pages[0].scale, scale);
        assert_eq!(pages[0].content_size_pt.0, content * scale);
    }

    #[test]
    fn centring_includes_scaled_headings_and_repeated_titles() {
        let areas = [area("B2")];
        let mut input = letter(&[20.0, 80.0], &[25.0, 75.0], &areas);
        input.paper = PaperSize {
            width_pt: 240.0,
            height_pt: 300.0,
        };
        input.margins = Margins {
            left: 10.0,
            right: 30.0,
            top: 20.0,
            bottom: 40.0,
            ..Margins::EXCEL_NORMAL
        };
        input.scaling = PrintScaling::Percent(50);
        input.title_rows = Some((0, 0));
        input.title_cols = Some((0, 0));
        input.headings = Some((20.0, 16.0));
        input.center_horizontally = true;
        input.center_vertically = true;

        let pages = paginate(&input);
        let width = (20.0 + 25.0 + 75.0) * 0.5;
        let height = (16.0 + 20.0 + 80.0) * 0.5;
        assert_eq!(pages[0].content_size_pt, (width, height));
        assert_eq!(
            pages[0].content_origin_pt,
            (
                10.0 + (240.0 - 10.0 - 30.0 - width) / 2.0,
                20.0 + (300.0 - 20.0 - 40.0 - height) / 2.0,
            )
        );
    }

    #[test]
    fn headings_reduce_the_available_width_and_height() {
        let areas = [area("A1:B2")];
        let mut input = letter(&[340.0; 2], &[250.0; 2], &areas);
        assert_eq!(bands(&paginate(&input)), [((0, 1), (0, 1))]);
        input.headings = Some((12.0, 5.0));
        let pages = paginate(&input);
        assert_eq!(
            bands(&pages),
            [
                ((0, 0), (0, 0)),
                ((1, 1), (0, 0)),
                ((0, 0), (1, 1)),
                ((1, 1), (1, 1)),
            ]
        );
        assert_eq!(pages[0].content_size_pt, (250.0 + 12.0, 340.0 + 5.0));
    }

    #[test]
    fn no_print_areas_yield_no_pages() {
        assert!(paginate(&letter(&[], &[], &[])).is_empty());
    }
}
