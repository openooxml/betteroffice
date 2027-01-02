//! Sparse row and column extents.

#[cfg(feature = "test-counters")]
use std::cell::Cell;
use std::collections::{BTreeMap, HashSet};
use std::ops::Range;
use std::sync::Arc;

use xlsx_model::styles::{Font, Stylesheet};
use xlsx_model::value::CellValue;
use xlsx_model::workbook::{Sheet, SheetFormat};
use xlsx_model::{CellRef, ColId, HAlign, MAX_COLS, MAX_ROWS, RowId};

use crate::{Viewport, wrap};

#[cfg(feature = "test-counters")]
thread_local! {
    static GEOMETRY_CONSTRUCTIONS: Cell<u64> = const { Cell::new(0) };
    static AUTOFIT_CELL_VISITS: Cell<u64> = const { Cell::new(0) };
    static ROW_STORAGE_ALLOCATIONS: Cell<u64> = const { Cell::new(0) };
    static PREFIX_UPDATES: Cell<u64> = const { Cell::new(0) };
    static PREFIX_QUERIES: Cell<u64> = const { Cell::new(0) };
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn geometry_counters() -> (u64, u64) {
    (GEOMETRY_CONSTRUCTIONS.get(), AUTOFIT_CELL_VISITS.get())
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn reset_geometry_counters() {
    GEOMETRY_CONSTRUCTIONS.set(0);
    AUTOFIT_CELL_VISITS.set(0);
    ROW_STORAGE_ALLOCATIONS.set(0);
    PREFIX_UPDATES.set(0);
    PREFIX_QUERIES.set(0);
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn geometry_prefix_counters() -> (u64, u64) {
    (PREFIX_UPDATES.get(), PREFIX_QUERIES.get())
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn geometry_row_storage_allocations() -> u64 {
    ROW_STORAGE_ALLOCATIONS.get()
}

/// the stored `<col width>` of excel's default 64px calibri 11 column: 8.43
/// digits plus padding.
pub const DEFAULT_COL_WIDTH_CHARS: f64 = 9.140625;
/// default row height in points (excel default for 11pt calibri).
pub const DEFAULT_ROW_HEIGHT_PT: f64 = 15.0;
/// excel's tallest row.
const MAX_ROW_HEIGHT_PT: f64 = 409.5;
/// `sheetFormatPr/@baseColWidth` when a sheet declares none (ecma-376 §18.3.1.81).
const DEFAULT_BASE_COL_WIDTH: f64 = 8.0;
/// point size assumed for a cell whose style names none.
const DEFAULT_FONT_SIZE_PT: f64 = 11.0;
/// max-digit-width of the default font (calibri 11) in pixels at 96dpi.
pub const MAX_DIGIT_WIDTH_PX: f64 = 7.0;
/// css/screen pixels per point at 96dpi (96/72).
pub const PX_PER_PT: f64 = 96.0 / 72.0;
pub const EMU_PER_PT: f64 = 12_700.0;

/// a stored column width -> pixels in the default face (calibri 11), see [`ColumnScale`].
pub fn col_chars_to_px(chars: f64) -> f32 {
    ColumnScale::DEFAULT.pixels(chars)
}

/// how stored column widths become pixels: `digit` is the normal font's
/// widest digit in device pixels at `dpi`.
#[derive(Debug, Clone, Copy, PartialEq)]
struct ColumnScale {
    digit: f64,
    dpi: f64,
}

impl ColumnScale {
    const DEFAULT: Self = Self {
        digit: MAX_DIGIT_WIDTH_PX,
        dpi: 96.0,
    };

    /// the screen scale of `normal`: its widest digit rounded to whole pixels.
    fn screen(normal: NormalFace<'_>) -> Self {
        Self {
            digit: (digit_advance_em(normal.family) * normal.size_pt * PX_PER_PT)
                .round()
                .max(1.0),
            dpi: 96.0,
        }
    }

    /// ecma-376 §18.3.1.13: a stored width already folds in the padding, so
    /// excel truncates it to whole device pixels; returned in 96dpi pixels.
    fn pixels(self, width: f64) -> f32 {
        (((256.0 * width + (128.0 / self.digit).floor()) / 256.0 * self.digit).floor() * 96.0
            / self.dpi) as f32
    }

    /// a screen column no `<col>` sizes: `defaultColWidth`, else `baseColWidth`
    /// digits plus 5 pixels of padding and gridline, rounded up to a multiple
    /// of 8 (ecma-376 §18.3.1.81).
    fn default_pixels(self, format: &SheetFormat) -> f32 {
        format.default_col_width.map_or_else(
            || {
                let base = format
                    .base_col_width
                    .map_or(DEFAULT_BASE_COL_WIDTH, f64::from);
                (((base * self.digit + 5.0) / 8.0).ceil() * 8.0) as f32
            },
            |width| self.pixels(width),
        )
    }

    /// the stored width [`Self::pixels`] truncates to `pixels`, on excel's
    /// 1/256-character grid (ecma-376 §18.3.1.13).
    fn width(self, pixels: f32) -> f64 {
        (f64::from(pixels) * self.dpi / 96.0 / self.digit * 256.0).trunc() / 256.0
    }
}

/// the stored width of a column no `<col>` sizes: `defaultColWidth`, else the
/// width of the screen default [`GridGeometry::new`] lays out.
pub fn default_col_width(sheet: &Sheet, styles: &Stylesheet) -> f64 {
    sheet.format.default_col_width.unwrap_or_else(|| {
        let scale = ColumnScale::screen(NormalFace::from_styles(styles));
        scale.width(scale.default_pixels(&sheet.format))
    })
}

/// row height in points -> pixels at 96dpi.
pub fn row_pt_to_px(pt: f64) -> f32 {
    (pt * PX_PER_PT) as f32
}

/// height in points excel gives a row auto-fitted to `size_pt` text, on
/// excel's quarter-point grid. the constants are fitted to the row bands in
/// excel's own renders of the fidelity corpus.
pub fn autofit_row_height_pt(size_pt: f64) -> f64 {
    (((size_pt * AUTOFIT_LINE_RATIO - AUTOFIT_LEADING_PT) * 4.0).round() / 4.0).max(0.0)
}

const AUTOFIT_LINE_RATIO: f64 = 1.4615;
const AUTOFIT_LEADING_PT: f64 = 2.0769;

/// how row heights are resolved: on screen excel's quarter-point fit, in
/// print excel's device grid at the metrics dpi, where every row lands on
/// whole device pixels and a font-sized row takes `round(1.2 x size) + 1` of
/// them (excel for mac's print rows at 72dpi: arial 10 -> 13pt, calibri 11 ->
/// 14pt, calibri or arial 12 -> 15pt).
#[derive(Debug, Clone, Copy, PartialEq)]
enum RowFit {
    Screen,
    Print { dpi: f64 },
}

impl RowFit {
    fn natural(self, size_pt: f64) -> f64 {
        match self {
            Self::Screen => autofit_row_height_pt(size_pt),
            Self::Print { dpi } => {
                (((1.2 * size_pt * dpi / 72.0).round() + 1.0) * 72.0 / dpi).max(0.0)
            }
        }
    }

    fn stored(self, height: f64, scale: Option<f64>) -> f64 {
        match self {
            Self::Screen => height,
            Self::Print { dpi } => {
                (height * scale.unwrap_or(1.0) * dpi / 72.0 + 1e-9).floor() * 72.0 / dpi
            }
        }
    }

    /// in print, excel refits unpinned defaults near the natural height.
    /// source rules also refit high arial 10 defaults and shrink low calibri 11 defaults.
    fn default_row(
        self,
        sheet: &Sheet,
        default_pt: f64,
        normal: NormalFace<'_>,
        source_normal_family: Option<&str>,
    ) -> (f64, Option<f64>) {
        let Self::Print { dpi } = self else {
            return (default_pt, None);
        };
        let unpinned = sheet
            .format
            .default_row_height_pt
            .filter(|_| !sheet.format.custom_height);
        let natural = self.natural(normal.size_pt);
        let height = if unpinned.is_some() && (default_pt - natural).abs() <= 1.0 + 1e-9 {
            natural
        } else {
            self.stored(default_pt, None)
        };
        if source_normal_family == Some("Arial")
            && normal.size_pt == 10.0
            && let Some(declared) = unpinned
            && declared - natural > 1.0 + 1e-9
            && default_pt - natural > 1.0 + 1e-9
        {
            return (height, Some(natural));
        }
        let height = if source_normal_family == Some("Calibri")
            && let Some(declared) = unpinned
            && natural - declared > 1.0 + 1e-9
            && let shrunk = ((declared * natural / DEFAULT_ROW_HEIGHT_PT * dpi / 72.0) - 0.5 - 1e-9)
                .ceil()
                * 72.0
                / dpi
            && shrunk >= 1.0
        {
            height.min(shrunk)
        } else {
            height
        };
        (height, None)
    }
}

/// the baseline step of wrapped `size_pt` text: one fitted row of it, on
/// the print grid when `print_dpi` is set.
pub(crate) fn line_pitch_pt(size_pt: f64, print_dpi: Option<f64>) -> f64 {
    print_dpi
        .map_or(RowFit::Screen, |dpi| RowFit::Print { dpi })
        .natural(size_pt)
}

/// the font `cellXfs[0]` resolves to: what a cell inheriting the normal style renders in.
pub(crate) fn normal_font(styles: &Stylesheet) -> Option<&Font> {
    styles.font_for(0).or_else(|| styles.fonts.first())
}

pub(crate) fn normal_font_family(styles: &Stylesheet) -> &str {
    normal_font(styles)
        .and_then(|font| font.name.as_deref())
        .filter(|name| !name.trim().is_empty())
        .unwrap_or("Calibri")
}

/// the height in points of a row no `ht` sizes, before autofit.
pub fn declared_row_height(sheet: &Sheet) -> f64 {
    sheet
        .format
        .default_row_height_pt
        .unwrap_or(DEFAULT_ROW_HEIGHT_PT)
}

/// the normal font the row grid measures with; on the print path it is the
/// same value the text falls back to, so the two cannot disagree.
#[derive(Debug, Clone, Copy)]
struct NormalFace<'a> {
    size_pt: f64,
    family: Option<&'a str>,
}

impl<'a> NormalFace<'a> {
    fn from_styles(styles: &'a Stylesheet) -> Self {
        let font = normal_font(styles);
        Self {
            size_pt: font
                .and_then(|font| font.size_pt)
                .filter(|pt| pt.is_finite() && *pt > 0.0)
                .unwrap_or(DEFAULT_FONT_SIZE_PT),
            family: font.and_then(|font| font.name.as_deref()),
        }
    }

    fn from_metrics(metrics: &'a PrintMetrics) -> Self {
        Self {
            size_pt: Some(metrics.font_size_pt as f64)
                .filter(|pt| pt.is_finite() && *pt > 0.0)
                .unwrap_or(DEFAULT_FONT_SIZE_PT),
            family: Some(metrics.font_family.as_str()),
        }
    }
}

/// one `indent` level in the renderer's 96dpi space: three spaces of the
/// normal font (ecma-376 §18.8.1, whatever the cell's own font), each snapped
/// to whole device pixels as excel lays them out. excel for mac's print at
/// 72dpi indents calibri 11 by 6pt a level and arial 10 by 9pt.
pub(crate) fn indent_step_px(styles: &Stylesheet, print: Option<&PrintMetrics>) -> f32 {
    match print {
        Some(metrics) => indent_step(NormalFace::from_metrics(metrics), metrics.dpi as f64),
        None => indent_step(NormalFace::from_styles(styles), 96.0),
    }
}

/// [`indent_step_px`] of the `normal` face laid out at `dpi`.
fn indent_step(normal: NormalFace<'_>, dpi: f64) -> f32 {
    let space = (space_advance_em(normal.family) * normal.size_pt * dpi / 72.0).round();
    (3.0 * space * 96.0 / dpi) as f32
}

/// the space advance in em of common office faces and their metric twins.
fn space_advance_em(family: Option<&str>) -> f64 {
    let Some(family) = family else {
        return CALIBRI_SPACE_EM;
    };
    match family.trim().to_ascii_lowercase().as_str() {
        "calibri" | "carlito" => CALIBRI_SPACE_EM,
        "arial" | "helvetica" | "liberation sans" | "arimo" => 0.2778,
        "times new roman" | "liberation serif" | "tinos" => 0.25,
        "courier new" | "liberation mono" | "cousine" => 0.6001,
        "cambria" | "caladea" => 0.2202,
        "aptos" => 0.2031,
        "verdana" => 0.3516,
        "tahoma" => 0.3125,
        "georgia" => 0.2412,
        "trebuchet ms" => 0.3013,
        "century gothic" => 0.2769,
        "arial narrow" => 0.2280,
        "candara" => 0.2168,
        "consolas" => 0.5498,
        _ => 0.25,
    }
}

const CALIBRI_SPACE_EM: f64 = 0.2261;

/// the widest digit advance in em of common office faces and their metric
/// twins; others count in calibri's.
fn digit_advance_em(family: Option<&str>) -> f64 {
    let Some(family) = family else {
        return CALIBRI_DIGIT_EM;
    };
    match family.trim().to_ascii_lowercase().as_str() {
        "arial" | "helvetica" | "liberation sans" | "arimo" => 0.5562,
        "times new roman" | "liberation serif" | "tinos" => 0.5,
        "courier new" | "liberation mono" | "cousine" => 0.6001,
        "cambria" | "caladea" => 0.554,
        "aptos" => 0.534,
        "verdana" => 0.6362,
        "tahoma" => 0.5464,
        "trebuchet ms" => 0.524,
        "century gothic" => 0.554,
        "arial narrow" => 0.456,
        "consolas" => 0.5498,
        _ => CALIBRI_DIGIT_EM,
    }
}

const CALIBRI_DIGIT_EM: f64 = 1038.0 / 2048.0;

/// scale factor `fitted / declared` for stored `ht` when `defaultRowHeight`
/// (`declared`) is unpinned (`!customHeight`), the normal font is calibri or
/// unspecified (`fitted = fit.natural(normal.size_pt)`) and `fitted < declared`;
/// `None` skips rescaling (print still floors to the device grid). only print
/// applies it: `RowFit::stored` keeps stored heights on screen, as the screen
/// keeps the declared default for rows without one.
fn stored_height_scale(sheet: &Sheet, normal: NormalFace<'_>, fit: RowFit) -> Option<f64> {
    if sheet.format.custom_height {
        return None;
    }
    let declared = sheet
        .format
        .default_row_height_pt
        .filter(|pt| pt.is_finite() && *pt > 0.0)?;
    if !normal
        .family
        .is_none_or(|name| name.eq_ignore_ascii_case("calibri"))
    {
        return None;
    }
    let fitted = fit.natural(normal.size_pt);
    (fitted.is_finite() && fitted > 0.0 && fitted < declared).then_some(fitted / declared)
}

fn autofit_font_size(styles: &Stylesheet, style: Option<u32>, normal: NormalFace<'_>) -> f64 {
    style
        .and_then(|style| styles.font_for(style))
        .and_then(|font| font.size_pt)
        .filter(|pt| pt.is_finite() && *pt > 0.0)
        .unwrap_or(normal.size_pt)
}

fn autofit_floor(sheet: &Sheet, default_pt: f64, fit: RowFit) -> f64 {
    if fit == RowFit::Screen
        && sheet
            .format
            .default_row_height_pt
            .is_some_and(|pt| !(pt > 0.0 && pt <= MAX_ROW_HEIGHT_PT))
    {
        f64::NEG_INFINITY
    } else {
        default_pt
    }
}

/// the height a cell's font contributes to row autofit, if any: on screen only
/// a font taller than the sheet default grows a row, as excel keeps a declared
/// `defaultRowHeight` under smaller text; in print only a font larger than the
/// normal one does.
fn autofit_height(size: f64, default_pt: f64, normal: NormalFace<'_>, fit: RowFit) -> Option<f64> {
    let height = fit.natural(size);
    let grows = match fit {
        RowFit::Screen => height > default_pt,
        RowFit::Print { .. } => size > normal.size_pt && height > default_pt,
    };
    grows.then_some(height)
}

/// whether a cell at `at` carrying `style` participates in row autofit —
/// the single-cell form of the skip rules in `autofit_rows`; keep in sync.
pub fn autofit_relevant(
    sheet: &Sheet,
    styles: &Stylesheet,
    at: CellRef,
    style: Option<u32>,
) -> bool {
    if sheet.format.custom_height
        || sheet.row_heights.contains_key(&at.row)
        || sheet
            .merges
            .iter()
            .any(|range| range.end.row > range.start.row && range.start == at)
    {
        return false;
    }
    let default_pt = sheet
        .format
        .default_row_height_pt
        .unwrap_or(DEFAULT_ROW_HEIGHT_PT);
    let normal = NormalFace::from_styles(styles);
    autofit_height(
        autofit_font_size(styles, style, normal),
        autofit_floor(sheet, default_pt, RowFit::Screen),
        normal,
        RowFit::Screen,
    )
    .is_some()
        || styles
            .alignment_for(style.unwrap_or(0))
            .is_some_and(wrap::wraps)
            && !sheet.merges.iter().any(|range| range.start == at)
}

/// horizontal inset of a cell's text box in px: both paddings, and one indent level.
#[derive(Debug, Clone, Copy)]
struct TextInset {
    pad: f32,
    indent: f32,
}

impl TextInset {
    /// the inset of `fit`, its indent level the step the painted text indents by.
    fn of(fit: RowFit, normal: NormalFace<'_>) -> Self {
        match fit {
            RowFit::Screen => Self {
                pad: 2.0 * crate::TEXT_PAD_PX,
                indent: indent_step(normal, 96.0),
            },
            RowFit::Print { dpi } => Self {
                pad: 5.0 * (96.0 / dpi) as f32,
                indent: indent_step(normal, dpi),
            },
        }
    }
}

/// the height a wrapped text cell asks of its row, one fitted line of its font
/// per estimated line, when it wraps onto a second line. Callers skip merge
/// anchors; a hidden column fits nothing.
fn wrapped_height(
    styles: &Stylesheet,
    style: Option<u32>,
    cell: &xlsx_model::workbook::Cell,
    column_px: f32,
    inset: TextInset,
    normal: NormalFace<'_>,
    fit: RowFit,
) -> Option<f64> {
    if !matches!(cell.value, CellValue::Text { .. }) {
        return None;
    }
    let style = style.unwrap_or(0);
    let alignment = styles
        .alignment_for(style)
        .filter(|alignment| wrap::wraps(alignment))?;
    if column_px <= 0.0 {
        return None;
    }
    let indent = match alignment.h {
        Some(HAlign::Left | HAlign::Right) => {
            alignment.indent.unwrap_or(0).min(crate::MAX_INDENT) as f32 * inset.indent
        }
        _ => 0.0,
    };
    let size = styles
        .font_for(style)
        .and_then(|font| font.size_pt)
        .filter(|pt| pt.is_finite() && *pt > 0.0)
        .unwrap_or(normal.size_pt);
    // the painter wraps the formatted text, and never beside a fill
    let formatted = xlsx_model::numfmt::format_value(
        &cell.value,
        &crate::format_code_for_style(styles, style),
        xlsx_model::DateSystem::default(),
    );
    if formatted
        .layout
        .iter()
        .any(|part| part.kind != xlsx_model::numfmt::FormatPartKind::Padding)
    {
        return None;
    }
    let lines = wrap::estimated_line_count(
        &formatted.text,
        (column_px - inset.pad - indent).max(0.0),
        size,
    );
    (lines > 1).then(|| (fit.natural(size) * lines as f64).min(MAX_ROW_HEIGHT_PT))
}

fn taller(a: Option<f64>, b: Option<f64>) -> Option<f64> {
    match (a, b) {
        (Some(a), Some(b)) => Some(a.max(b)),
        (a, b) => a.or(b),
    }
}

/// rows excel auto-fits, with the height each takes: every row that carries no
/// `ht` and is not pinned by `sheetFormatPr/@customHeight`. only content taller
/// than the sheet default grows a row.
#[allow(clippy::too_many_arguments)]
fn autofit_rows(
    sheet: &Sheet,
    styles: &Stylesheet,
    (default_pt, arial_default_pt): (f64, Option<f64>),
    normal: NormalFace<'_>,
    column_px: impl Fn(ColId) -> f32,
    inset: TextInset,
    fit: RowFit,
    wrapped_only: bool,
) -> (f64, BTreeMap<RowId, f64>) {
    xlsx_model::open_timing! {
        let _timing = xlsx_model::open_timing::span("style_autofit");
    }
    let mut fitted = BTreeMap::new();
    if sheet.format.custom_height {
        return (default_pt, fitted);
    }
    let provisional_pt = arial_default_pt.unwrap_or(default_pt);
    let floor = autofit_floor(sheet, provisional_pt, fit);
    let mut has_taller_font = false;
    let mut font_height = |row, style| {
        let size = autofit_font_size(styles, style, normal);
        if arial_default_pt.is_some()
            && !has_taller_font
            && autofit_font_size(styles, Some(style.unwrap_or(0)), normal) > normal.size_pt
            && !sheet.row_hidden(row)
        {
            has_taller_font = true;
        }
        autofit_height(size, floor, normal, fit)
    };
    for &row in sheet.row_styles.keys().filter(|_| !wrapped_only) {
        xlsx_model::open_timing! {
            xlsx_model::open_timing::count("style_autofit_rows", 1);
        }
        if !sheet.row_heights.contains_key(&row)
            && let Some(style) = missing_row_style(sheet, row)
            && let Some(height) = font_height(row, Some(style))
        {
            fitted.insert(row, height);
        }
    }
    let spanned = merge_anchors(sheet, true);
    let anchors = merge_anchors(sheet, false);
    for (at, cell) in sheet.iter_cells() {
        xlsx_model::open_timing! {
            xlsx_model::open_timing::count("style_autofit_cells", 1);
        }
        #[cfg(feature = "test-counters")]
        AUTOFIT_CELL_VISITS.set(AUTOFIT_CELL_VISITS.get().wrapping_add(1));
        if sheet.row_heights.contains_key(&at.row) {
            continue;
        }
        let spans_rows = spanned.contains(&(at.row, at.col));
        if spans_rows && arial_default_pt.is_none() {
            continue;
        }
        let style = sheet.effective_style(at);
        let height = font_height(at.row, style);
        if spans_rows {
            continue;
        }
        let wrapped = wrapped_height(styles, style, cell, column_px(at.col), inset, normal, fit)
            .filter(|height| *height > floor)
            .filter(|_| !anchors.contains(&(at.row, at.col)));
        let height = if wrapped_only { None } else { height };
        if let Some(height) = taller(height, wrapped) {
            let entry = fitted.entry(at.row).or_insert(height);
            if height > *entry {
                *entry = height;
            }
        }
    }
    if has_taller_font {
        fitted.retain(|_, height| *height > default_pt);
        (default_pt, fitted)
    } else {
        (provisional_pt, fitted)
    }
}

/// rows wrapped text auto-fits taller than the sheet default, with their
/// screen heights in points. excel does not re-fit rows when it opens a file, so a
/// saved row carries these as a non-custom `ht`.
pub fn autofit_row_heights(sheet: &Sheet, styles: &Stylesheet) -> BTreeMap<RowId, f64> {
    if sheet.format.zero_height {
        return BTreeMap::new();
    }
    let normal = NormalFace::from_styles(styles);
    let scale = ColumnScale::screen(normal);
    let default_col_px = scale.default_pixels(&sheet.format);
    let fit = RowFit::Screen;
    let columns: Vec<_> = sheet
        .col_widths
        .iter()
        .map(|(&col, &width)| {
            let width = if sheet.col_hidden(col) {
                0.0
            } else {
                scale.pixels(width)
            };
            (col, width)
        })
        .collect();
    let columns = Sizes::from_values(xlsx_model::MAX_COLS, default_col_px, &columns);
    let (default_pt, mut fitted) = autofit_rows(
        sheet,
        styles,
        fit.default_row(sheet, declared_row_height(sheet), normal, None),
        normal,
        |col| columns.width(col),
        TextInset::of(fit, normal),
        fit,
        true,
    );
    fitted.retain(|row, height| *height > default_pt && !sheet.row_heights.contains_key(row));
    fitted
}

/// the anchors of the sheet's merges, only those spanning rows when `spanning`.
fn merge_anchors(sheet: &Sheet, spanning: bool) -> HashSet<(RowId, ColId)> {
    sheet
        .merges
        .iter()
        .filter(|range| !spanning || range.end.row > range.start.row)
        .map(|range| (range.start.row, range.start.col))
        .collect()
}

fn missing_row_style(sheet: &Sheet, row: RowId) -> Option<u32> {
    if row >= MAX_ROWS || !sheet.row_styles.contains_key(&row) {
        return None;
    }
    let mut col = 0;
    for (at, _) in sheet.iter_cells_in_rect(row..row + 1, 0..xlsx_model::MAX_COLS) {
        xlsx_model::open_timing! {
            xlsx_model::open_timing::count("style_missing_row_cells", 1);
        }
        if at.col != col {
            break;
        }
        col += 1;
    }
    (col < xlsx_model::MAX_COLS)
        .then(|| sheet.effective_style(CellRef::new(row, col)))
        .flatten()
}

/// EMU -> pixels in the renderer's 96dpi coordinate space.
pub fn emu_to_px(emu: i64) -> f64 {
    emu as f64 / EMU_PER_PT * PX_PER_PT
}

#[derive(Debug, Clone, serde::Deserialize, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PrintMetrics {
    pub dpi: f32,
    pub max_digit_width: f32,
    pub default_row_height_pt: f32,
    pub default_column_width: Option<f64>,
    pub font_size_pt: f32,
    pub font_family: String,
    pub font_ascent: f32,
    pub font_descent: f32,
}

pub fn print_metrics_for_sheet<E>(
    sheet: &Sheet,
    styles: &Stylesheet,
    dpi: f32,
    measure: impl FnOnce(&str, f32, bool, bool) -> Result<(f32, f32, f32), E>,
) -> Result<PrintMetrics, E> {
    let family = normal_font_family(styles);
    let size = NormalFace::from_styles(styles).size_pt.clamp(1.0, 409.0) as f32;
    let font = normal_font(styles);
    let (digit_width, ascent, descent) = measure(
        family,
        size * dpi / 72.0,
        font.is_some_and(|font| font.bold),
        font.is_some_and(|font| font.italic),
    )?;
    Ok(PrintMetrics {
        dpi,
        max_digit_width: digit_width.round().clamp(1.0, 256.0),
        default_row_height_pt: declared_row_height(sheet).clamp(0.0, 409.0) as f32,
        default_column_width: sheet.format.default_col_width,
        font_size_pt: size,
        font_family: family.into(),
        font_ascent: ascent,
        font_descent: descent,
    })
}

impl PrintMetrics {
    /// a zero default row height is how a sheet declares `zeroHeight="1"`:
    /// every row without an explicit `ht` collapses, exactly as a zero default
    /// column width already collapses unsized columns.
    pub fn is_valid(&self) -> bool {
        !self.font_family.is_empty()
            && self.font_family.len() <= 1024
            && (36.0..=600.0).contains(&self.dpi)
            && (1.0..=256.0).contains(&self.max_digit_width)
            && (0.0..=409.0).contains(&self.default_row_height_pt)
            && self
                .default_column_width
                .is_none_or(|w| (0.0..=255.0).contains(&w))
            && (1.0..=409.0).contains(&self.font_size_pt)
            && (0.0..=4096.0).contains(&self.font_ascent)
            && (0.0..=4096.0).contains(&self.font_descent)
            && self.font_ascent + self.font_descent > 0.0
    }

    /// a column no `<col>` or `defaultColWidth` sizes: ecma-376 §18.3.1.81's
    /// `baseColWidth` digits plus 5 device pixels of padding and gridline, at
    /// the schema default `baseColWidth` of 8.
    pub fn base_column_pixels(&self) -> f32 {
        self.unsized_column_pixels(None)
    }

    /// [`Self::base_column_pixels`] at the sheet's own `baseColWidth`, if any.
    fn unsized_column_pixels(&self, base: Option<u32>) -> f32 {
        let base = base.map_or(DEFAULT_BASE_COL_WIDTH, f64::from);
        ((base * self.max_digit_width as f64 + 5.0) * 96.0 / self.dpi as f64) as f32
    }

    pub fn column_pixels(&self, width: f64) -> f32 {
        self.column_scale().pixels(width)
    }

    fn column_scale(&self) -> ColumnScale {
        ColumnScale {
            digit: self.max_digit_width as f64,
            dpi: self.dpi as f64,
        }
    }
}

const SIZE_CHUNK_LEN: usize = 256;
const _: () = assert!(
    (MAX_ROWS as usize).is_multiple_of(SIZE_CHUNK_LEN)
        && (MAX_COLS as usize).is_multiple_of(SIZE_CHUNK_LEN)
);

#[derive(Debug, Clone)]
struct SizeChunk {
    sum: f64,
    count: u32,
    /// stored values above zero.
    sized: u32,
    values: [f32; SIZE_CHUNK_LEN],
}

impl Default for SizeChunk {
    fn default() -> Self {
        Self {
            sum: 0.0,
            count: 0,
            sized: 0,
            values: [f32::NAN; SIZE_CHUNK_LEN],
        }
    }
}

#[derive(Debug)]
struct Sizes {
    chunks: Vec<SizeChunk>,
    limit: u32,
    default: f32,
    end: u32,
    count: u32,
}

impl Clone for Sizes {
    fn clone(&self) -> Self {
        #[cfg(feature = "test-counters")]
        if self.limit == xlsx_model::MAX_ROWS && !self.chunks.is_empty() {
            ROW_STORAGE_ALLOCATIONS.set(ROW_STORAGE_ALLOCATIONS.get().wrapping_add(1));
        }
        Self {
            chunks: self.chunks.clone(),
            limit: self.limit,
            default: self.default,
            end: self.end,
            count: self.count,
        }
    }
}

impl Sizes {
    fn from_values(limit: u32, default: f32, values: &[(u32, f32)]) -> Self {
        let end = values.last().map_or(0, |(index, _)| index + 1);
        #[cfg(feature = "test-counters")]
        if limit == xlsx_model::MAX_ROWS && end > 0 {
            ROW_STORAGE_ALLOCATIONS.set(ROW_STORAGE_ALLOCATIONS.get().wrapping_add(1));
        }
        let mut chunks = vec![SizeChunk::default(); (end as usize).div_ceil(SIZE_CHUNK_LEN)];
        for &(index, value) in values {
            let chunk = &mut chunks[index as usize / SIZE_CHUNK_LEN];
            chunk.values[index as usize % SIZE_CHUNK_LEN] = value;
            chunk.sum += f64::from(value);
            chunk.count += 1;
            chunk.sized += u32::from(value > 0.0);
        }
        for index in 1..=chunks.len() {
            let parent = index + index.isolate_lowest_one();
            if parent <= chunks.len() {
                chunks[parent - 1].sum += chunks[index - 1].sum;
                chunks[parent - 1].count += chunks[index - 1].count;
                chunks[parent - 1].sized += chunks[index - 1].sized;
            }
        }
        Self {
            chunks,
            limit,
            default,
            end,
            count: values.len() as u32,
        }
    }

    fn prefix(&self, count: usize) -> (f64, u32, u32) {
        let mut index = count.min(self.chunks.len());
        let mut sum = 0.0;
        let mut count = 0;
        let mut sized = 0;
        while index > 0 {
            #[cfg(feature = "test-counters")]
            PREFIX_QUERIES.set(PREFIX_QUERIES.get().wrapping_add(1));
            sum += self.chunks[index - 1].sum;
            count += self.chunks[index - 1].count;
            sized += self.chunks[index - 1].sized;
            index &= index - 1;
        }
        (sum, count, sized)
    }

    fn grow(&mut self, count: usize) {
        if count <= self.chunks.len() {
            return;
        }
        let old_len = self.chunks.len();
        let (sum, active, sized) = self.prefix(old_len);
        let count = count
            .next_power_of_two()
            .min((self.limit as usize).div_ceil(SIZE_CHUNK_LEN));
        #[cfg(feature = "test-counters")]
        if self.limit == xlsx_model::MAX_ROWS && count > self.chunks.capacity() {
            ROW_STORAGE_ALLOCATIONS.set(ROW_STORAGE_ALLOCATIONS.get().wrapping_add(1));
        }
        self.chunks.resize(count, SizeChunk::default());
        for index in old_len..count {
            let start = index & (index + 1);
            if start < old_len {
                let (before, preceding, sized_before) = self.prefix(start);
                self.chunks[index].sum = sum - before;
                self.chunks[index].count = active - preceding;
                self.chunks[index].sized = sized - sized_before;
            }
        }
    }

    fn set(&mut self, index: u32, value: Option<f32>) {
        assert!(index < self.limit);
        let old = self.value(index);
        let chunk = index as usize / SIZE_CHUNK_LEN;
        self.grow(chunk + 1);
        self.chunks[chunk].values[index as usize % SIZE_CHUNK_LEN] = value.unwrap_or(f32::NAN);
        let delta = f64::from(value.unwrap_or(0.0)) - f64::from(old.unwrap_or(0.0));
        let added = u32::from(value.is_some() && old.is_none());
        let removed = u32::from(value.is_none() && old.is_some());
        let was_sized = old.is_some_and(|size| size > 0.0);
        let is_sized = value.is_some_and(|size| size > 0.0);
        let mut current = chunk + 1;
        while current <= self.chunks.len() {
            #[cfg(feature = "test-counters")]
            PREFIX_UPDATES.set(PREFIX_UPDATES.get().wrapping_add(1));
            self.chunks[current - 1].sum += delta;
            self.chunks[current - 1].count += added;
            self.chunks[current - 1].count -= removed;
            self.chunks[current - 1].sized += u32::from(is_sized && !was_sized);
            self.chunks[current - 1].sized -= u32::from(was_sized && !is_sized);
            current += current.isolate_lowest_one();
        }
        self.count += added;
        self.count -= removed;
        if value.is_some() {
            self.end = self.end.max(index + 1);
        } else if index + 1 == self.end {
            self.end = self.last();
        }
    }

    fn last(&self) -> u32 {
        if self.count == 0 {
            return 0;
        }
        let mut index = 0;
        let mut count = 0;
        let mut step = 1 << self.chunks.len().ilog2();
        while step > 0 {
            #[cfg(feature = "test-counters")]
            PREFIX_QUERIES.set(PREFIX_QUERIES.get().wrapping_add(1));
            let next = index + step;
            if next <= self.chunks.len() && count + self.chunks[next - 1].count < self.count {
                count += self.chunks[next - 1].count;
                index = next;
            }
            step >>= 1;
        }
        let last = self.chunks[index]
            .values
            .iter()
            .rposition(|value| !value.is_nan())
            .unwrap();
        (index * SIZE_CHUNK_LEN + last + 1) as u32
    }

    /// index of the last track with a nonzero size. tracks past the last
    /// stored value take the default, so they decide unless it is zero.
    fn last_sized(&self) -> Option<u32> {
        let implicit = self.default > 0.0;
        if implicit && self.end < self.limit {
            return Some(self.limit - 1);
        }
        let sized = |node: usize| {
            let chunk = &self.chunks[node - 1];
            let unset = (node.isolate_lowest_one() * SIZE_CHUNK_LEN) as u32 - chunk.count;
            chunk.sized + if implicit { unset } else { 0 }
        };
        let mut total = 0;
        let mut index = self.chunks.len();
        while index > 0 {
            total += sized(index);
            index &= index - 1;
        }
        if total == 0 {
            return None;
        }
        let mut index = 0;
        let mut below = 0;
        let mut step = 1 << self.chunks.len().ilog2();
        while step > 0 {
            let next = index + step;
            if next <= self.chunks.len() && below + sized(next) < total {
                below += sized(next);
                index = next;
            }
            step >>= 1;
        }
        let within = self.chunks[index]
            .values
            .iter()
            .rposition(|&size| size > 0.0 || (implicit && size.is_nan()))?;
        Some((index * SIZE_CHUNK_LEN + within) as u32)
    }

    fn width(&self, index: u32) -> f32 {
        self.value(index).unwrap_or(self.default)
    }

    fn value(&self, index: u32) -> Option<f32> {
        let chunk = self.chunks.get(index as usize / SIZE_CHUNK_LEN)?;
        let value = chunk.values[index as usize % SIZE_CHUNK_LEN];
        (!value.is_nan()).then_some(value)
    }

    fn offset(&self, index: u32) -> f32 {
        let chunk = index as usize / SIZE_CHUNK_LEN;
        let (mut sum, mut count, _) = self.prefix(chunk);
        if let Some(chunk) = self.chunks.get(chunk) {
            #[cfg(feature = "test-counters")]
            PREFIX_QUERIES.set(PREFIX_QUERIES.get().wrapping_add(1));
            for &value in &chunk.values[..index as usize % SIZE_CHUNK_LEN] {
                if !value.is_nan() {
                    sum += f64::from(value);
                    count += 1;
                }
            }
        }
        self.boundary(index, sum, count)
    }

    fn boundary(&self, index: u32, sum: f64, count: u32) -> f32 {
        if index == count {
            sum as f32
        } else {
            (sum + f64::from(self.default) * f64::from(index - count)) as f32
        }
    }

    fn at(&self, position: f32) -> u32 {
        if position.is_nan() || position < 0.0 {
            return 0;
        }
        let edge = self.offset(self.end);
        if position >= edge {
            if self.default == 0.0 {
                return self.end;
            }
            let (sum, count, _) = self.prefix(self.chunks.len());
            let mut index = self
                .end
                .saturating_add(((position - edge) / self.default) as u32);
            while index > self.end && position < self.boundary(index, sum, count) {
                index -= 1;
            }
            while index < u32::MAX && position >= self.boundary(index + 1, sum, count) {
                index += 1;
            }
            return index;
        }
        let mut index = 0;
        let mut sum = 0.0;
        let mut count = 0;
        let mut step = 1 << self.chunks.len().ilog2();
        while step > 0 {
            #[cfg(feature = "test-counters")]
            PREFIX_QUERIES.set(PREFIX_QUERIES.get().wrapping_add(1));
            let next = index + step;
            if next <= self.chunks.len() {
                let next_sum = sum + self.chunks[next - 1].sum;
                let next_count = count + self.chunks[next - 1].count;
                let boundary = self.boundary((next * SIZE_CHUNK_LEN) as u32, next_sum, next_count);
                if position >= boundary {
                    sum = next_sum;
                    count = next_count;
                    index = next;
                }
            }
            step >>= 1;
        }
        let mut offset = sum;
        let implicit = (index * SIZE_CHUNK_LEN) as u32 - count;
        if implicit > 0 {
            offset += f64::from(self.default) * f64::from(implicit);
        }
        for (within, &value) in self.chunks[index].values.iter().enumerate() {
            offset += f64::from(if value.is_nan() { self.default } else { value });
            if position < offset as f32 {
                return (index * SIZE_CHUNK_LEN + within) as u32;
            }
        }
        ((index + 1) * SIZE_CHUNK_LEN) as u32
    }
}

#[derive(Debug, Clone)]
pub struct GridGeometry {
    columns: Sizes,
    rows: Sizes,
    spanned: Arc<HashSet<(RowId, ColId)>>,
    anchors: Arc<HashSet<(RowId, ColId)>>,
    inset: TextInset,
    column_scale: ColumnScale,
}

impl GridGeometry {
    /// build cumulative offset tables from a sheet's custom widths/heights.
    pub fn new(sheet: &Sheet, styles: &Stylesheet) -> Self {
        let normal = NormalFace::from_styles(styles);
        let scale = ColumnScale::screen(normal);
        Self::with_sizes(
            sheet,
            styles,
            scale.default_pixels(&sheet.format),
            declared_row_height(sheet),
            normal,
            scale,
            RowFit::Screen,
            None,
        )
    }

    pub fn for_print(sheet: &Sheet, styles: &Stylesheet, metrics: &PrintMetrics) -> Self {
        Self::for_print_with_custom_rows(sheet, styles, metrics, None::<(&str, fn(RowId) -> bool)>)
    }

    /// applies print rules for the resolved source normal family and custom rows.
    #[doc(hidden)]
    pub fn for_print_with_custom_rows(
        sheet: &Sheet,
        styles: &Stylesheet,
        metrics: &PrintMetrics,
        source_row_rules: Option<(&str, impl Fn(RowId) -> bool)>,
    ) -> Self {
        Self::with_sizes(
            sheet,
            styles,
            metrics.default_column_width.map_or_else(
                || metrics.unsized_column_pixels(sheet.format.base_col_width),
                |width| metrics.column_pixels(width),
            ),
            metrics.default_row_height_pt as f64,
            NormalFace::from_metrics(metrics),
            metrics.column_scale(),
            RowFit::Print {
                dpi: metrics.dpi as f64,
            },
            source_row_rules
                .as_ref()
                .map(|(family, custom)| (*family, custom as &dyn Fn(RowId) -> bool)),
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn with_sizes(
        sheet: &Sheet,
        styles: &Stylesheet,
        default_col_px: f32,
        declared_row_pt: f64,
        normal: NormalFace<'_>,
        column_scale: ColumnScale,
        fit: RowFit,
        source_row_rules: Option<(&str, &dyn Fn(RowId) -> bool)>,
    ) -> Self {
        let inset = TextInset::of(fit, normal);
        #[cfg(feature = "test-counters")]
        GEOMETRY_CONSTRUCTIONS.set(GEOMETRY_CONSTRUCTIONS.get().wrapping_add(1));
        let row_defaults = fit.default_row(
            sheet,
            declared_row_pt,
            normal,
            source_row_rules.map(|(family, _)| family),
        );
        let shrink_custom_row = match source_row_rules {
            Some(("Calibri", custom)) => Some(custom),
            _ => None,
        };
        let scale = stored_height_scale(sheet, normal, fit);
        let columns: Vec<_> = sheet
            .col_widths
            .iter()
            .map(|(&col, &width)| {
                (
                    col,
                    if sheet.col_hidden(col) {
                        0.0
                    } else {
                        column_scale.pixels(width)
                    },
                )
            })
            .collect();
        let columns = Sizes::from_values(xlsx_model::MAX_COLS, default_col_px, &columns);
        let (default_row_pt, fitted) = autofit_rows(
            sheet,
            styles,
            row_defaults,
            normal,
            |col| columns.width(col),
            inset,
            fit,
            false,
        );
        let default_row_px = if sheet.format.zero_height {
            0.0
        } else {
            row_pt_to_px(default_row_pt)
        };
        let sized: std::collections::BTreeSet<_> = sheet
            .row_heights
            .keys()
            .chain(fitted.keys())
            .copied()
            .chain(
                sheet
                    .iter_cells()
                    .map(|(at, _)| at.row)
                    .chain(sheet.row_styles.keys().copied())
                    .take(if sheet.format.zero_height {
                        usize::MAX
                    } else {
                        0
                    }),
            )
            .collect();
        let rows: Vec<_> = sized
            .into_iter()
            .filter_map(|row| {
                if shrink_custom_row.is_some_and(|shrink| shrink(row))
                    && let Some(&height) = sheet.row_heights.get(&row)
                    && !sheet.row_hidden(row)
                {
                    let shrunk = (height * 14.0 / 15.0 + 0.1).floor();
                    if shrunk >= 1.0 {
                        return Some((row, row_pt_to_px(shrunk)));
                    }
                }
                row_size(
                    sheet,
                    row,
                    fitted.get(&row).copied(),
                    scale,
                    default_row_pt,
                    fit,
                )
                .map(|size| (row, size))
            })
            .collect();
        let rows = Sizes::from_values(xlsx_model::MAX_ROWS, default_row_px, &rows);
        Self {
            columns,
            rows,
            spanned: Arc::new(merge_anchors(sheet, true)),
            anchors: Arc::new(merge_anchors(sheet, false)),
            inset,
            column_scale,
        }
    }

    #[doc(hidden)]
    pub fn update_merges(&mut self, sheet: &Sheet) {
        self.spanned = Arc::new(merge_anchors(sheet, true));
        self.anchors = Arc::new(merge_anchors(sheet, false));
    }

    #[doc(hidden)]
    pub fn update_rows(
        &mut self,
        sheet: &Sheet,
        styles: &Stylesheet,
        rows: impl IntoIterator<Item = RowId>,
    ) {
        let normal = NormalFace::from_styles(styles);
        let default_pt = sheet
            .format
            .default_row_height_pt
            .unwrap_or(DEFAULT_ROW_HEIGHT_PT);
        let floor = autofit_floor(sheet, default_pt, RowFit::Screen);
        for row in rows {
            let mut fitted: Option<f64> = None;
            if !sheet.format.custom_height && !sheet.row_heights.contains_key(&row) {
                fitted = missing_row_style(sheet, row).and_then(|style| {
                    autofit_height(
                        autofit_font_size(styles, Some(style), normal),
                        floor,
                        normal,
                        RowFit::Screen,
                    )
                });
                for (at, cell) in sheet.iter_cells_in_rect(row..row + 1, 0..xlsx_model::MAX_COLS) {
                    #[cfg(feature = "test-counters")]
                    AUTOFIT_CELL_VISITS.set(AUTOFIT_CELL_VISITS.get().wrapping_add(1));
                    if self.spanned.contains(&(at.row, at.col)) {
                        continue;
                    }
                    let style = sheet.effective_style(at);
                    let wrapped = wrapped_height(
                        styles,
                        style,
                        cell,
                        self.columns.width(at.col),
                        self.inset,
                        normal,
                        RowFit::Screen,
                    )
                    .filter(|height| *height > floor)
                    .filter(|_| !self.anchors.contains(&(at.row, at.col)));
                    if let Some(height) = taller(
                        autofit_height(
                            autofit_font_size(styles, style, normal),
                            floor,
                            normal,
                            RowFit::Screen,
                        ),
                        wrapped,
                    ) {
                        fitted = Some(fitted.map_or(height, |old| old.max(height)));
                    }
                }
            }
            let size = row_size(sheet, row, fitted, None, default_pt, RowFit::Screen);
            if self.rows.value(row) != size {
                self.rows.set(row, size);
            }
        }
    }

    /// also refits the rows whose wrapped text the resized columns rewrap.
    #[doc(hidden)]
    pub fn update_columns(
        &mut self,
        sheet: &Sheet,
        styles: &Stylesheet,
        columns: impl IntoIterator<Item = ColId>,
    ) {
        let mut resized = std::collections::BTreeSet::new();
        for col in columns {
            let size = sheet.col_widths.get(&col).map(|&width| {
                if sheet.col_hidden(col) {
                    0.0
                } else {
                    self.column_scale.pixels(width)
                }
            });
            if self.columns.value(col) != size {
                self.columns.set(col, size);
                resized.insert(col);
            }
        }
        if resized.is_empty()
            || sheet.format.custom_height
            || !styles
                .cell_xfs
                .iter()
                .any(|xf| xf.alignment.as_ref().is_some_and(wrap::wraps))
        {
            return;
        }
        let rows: std::collections::BTreeSet<RowId> = sheet
            .iter_cells()
            .filter(|(at, cell)| {
                resized.contains(&at.col) && matches!(cell.value, CellValue::Text { .. })
            })
            .map(|(at, _)| at.row)
            .collect();
        self.update_rows(sheet, styles, rows);
    }

    pub fn col_x(&self, col: ColId) -> f32 {
        self.columns.offset(col)
    }

    pub fn row_y(&self, row: RowId) -> f32 {
        self.rows.offset(row)
    }

    pub fn col_at_x(&self, x: f32) -> ColId {
        self.columns.at(x)
    }

    pub fn row_at_y(&self, y: f32) -> RowId {
        self.rows.at(y)
    }

    /// last row with a nonzero height; hidden trailing rows end the grid early.
    pub fn last_row_with_height(&self) -> Option<RowId> {
        self.rows.last_sized()
    }

    /// last column with a nonzero width; hidden trailing columns end the grid early.
    pub fn last_col_with_width(&self) -> Option<ColId> {
        self.columns.last_sized()
    }

    /// half-open (row, col) ranges of cells intersecting the viewport, ending at
    /// the last track with extent.
    pub fn viewport_range(&self, vp: &Viewport) -> (Range<RowId>, Range<ColId>) {
        let bottom = self.row_y(MAX_ROWS);
        let right = self.col_x(MAX_COLS);
        let rows = match self.last_row_with_height() {
            Some(last) if bottom - vp.y > 0.0 => {
                let r0 = self.row_at_y(vp.y).min(last);
                let r1 = self.row_at_y((vp.y + vp.height).min(bottom)).min(last);
                r0..r1 + 1
            }
            _ => MAX_ROWS..MAX_ROWS,
        };
        let cols = match self.last_col_with_width() {
            Some(last) if right - vp.x > 0.0 => {
                let c0 = self.col_at_x(vp.x).min(last);
                let c1 = self.col_at_x((vp.x + vp.width).min(right)).min(last);
                c0..c1 + 1
            }
            _ => MAX_COLS..MAX_COLS,
        };
        (rows, cols)
    }
}

fn row_size(
    sheet: &Sheet,
    row: RowId,
    fitted: Option<f64>,
    scale: Option<f64>,
    default_pt: f64,
    fit: RowFit,
) -> Option<f32> {
    if sheet.format.zero_height {
        return Some(if sheet.row_hidden(row) {
            0.0
        } else {
            row_pt_to_px(
                sheet
                    .row_heights
                    .get(&row)
                    .map_or(default_pt, |&height| fit.stored(height, None)),
            )
        });
    }
    sheet
        .row_heights
        .get(&row)
        .copied()
        .map(|height| fit.stored(height, scale))
        .or(fitted)
        .map(|height| {
            if sheet.row_hidden(row) {
                0.0
            } else {
                row_pt_to_px(height)
            }
        })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::BTreeMap;
    use xlsx_model::CellRef;
    use xlsx_model::styles::{Font, Xf};

    fn styles() -> Stylesheet {
        Stylesheet::default()
    }

    #[test]
    fn default_col_width_is_the_stored_width_of_the_laid_out_default() {
        let mut sheet = Sheet::new("s");
        assert_eq!(
            default_col_width(&sheet, &styles()),
            DEFAULT_COL_WIDTH_CHARS
        );
        assert_eq!(col_chars_to_px(default_col_width(&sheet, &styles())), 64.0);
        sheet.format.base_col_width = Some(10);
        let geometry = GridGeometry::new(&sheet, &styles());
        assert_eq!(
            col_chars_to_px(default_col_width(&sheet, &styles())),
            geometry.col_x(1)
        );
        sheet.format.default_col_width = Some(12.5);
        assert_eq!(default_col_width(&sheet, &styles()), 12.5);
    }

    #[test]
    fn wrap_insets_indent_by_the_painted_indent_step() {
        let mut styles = Stylesheet::default();
        styles.fonts = vec![Font {
            name: Some("Arial".into()),
            size_pt: Some(10.0),
            ..Default::default()
        }];
        let screen = TextInset::of(RowFit::Screen, NormalFace::from_styles(&styles));
        assert_eq!(screen.indent, indent_step_px(&styles, None));
        assert_eq!(screen.indent, 12.0);
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 5.0,
            default_row_height_pt: 12.75,
            default_column_width: None,
            font_size_pt: 10.0,
            font_family: "Arial".into(),
            font_ascent: 9.0,
            font_descent: 2.0,
        };
        let print = TextInset::of(
            RowFit::Print { dpi: 72.0 },
            NormalFace::from_metrics(&metrics),
        );
        assert_eq!(print.indent, indent_step_px(&styles, Some(&metrics)));
        assert_eq!(print.indent, 12.0);
    }

    #[test]
    fn row_default_fonts_fit_without_materializing_cells() {
        let mut sheet = Sheet::new("Rows");
        sheet.row_styles.insert(4, 1);
        let mut styles = Stylesheet::default();
        styles.fonts = vec![
            Font::default(),
            Font {
                size_pt: Some(32.0),
                ..Default::default()
            },
        ];
        styles.cell_xfs = vec![
            Xf::default(),
            Xf {
                font: Some(1),
                ..Default::default()
            },
        ];
        let mut grid = GridGeometry::new(&sheet, &styles);
        assert!(
            (grid.row_y(5) - grid.row_y(4) - row_pt_to_px(autofit_row_height_pt(32.0))).abs()
                < 0.001
        );
        assert_eq!(sheet.iter_cells().count(), 0);
        sheet.row_styles.remove(&4);
        grid.update_rows(&sheet, &styles, [4]);
        assert_eq!(grid.row_y(5), GridGeometry::new(&sheet, &styles).row_y(5));
        sheet.row_styles.insert(4, 1);
        sheet.format.zero_height = true;
        assert_eq!(
            GridGeometry::new(&sheet, &styles).row_y(5),
            row_pt_to_px(DEFAULT_ROW_HEIGHT_PT)
        );
    }

    fn sheet_with(cols: &[(ColId, f64)], rows: &[(RowId, f64)]) -> Sheet {
        let mut s = Sheet::new("S");
        s.col_widths = cols.iter().copied().collect::<BTreeMap<_, _>>();
        s.row_heights = rows.iter().copied().collect::<BTreeMap<_, _>>();
        s
    }

    #[test]
    fn inverse_lookup_matches_fractional_offsets_in_default_tails() {
        let sheet = sheet_with(&[(0, 13.25)], &[(0, 25.25)]);
        let grid = GridGeometry::new(&sheet, &styles());
        for row in [1, 10, 1_000, 100_000, xlsx_model::MAX_ROWS - 1] {
            assert_eq!(grid.row_at_y(grid.row_y(row)), row);
        }
        for col in 1..xlsx_model::MAX_COLS {
            assert_eq!(grid.col_at_x(grid.col_x(col)), col);
        }
    }

    #[test]
    fn fractional_defaults_round_trip_published_boundaries() {
        for default_pt in [15.25, 15.5, 12.75, 17.1] {
            let mut sheet = sheet_with(&[(0, 13.25)], &[(0, 25.25)]);
            sheet.format.custom_height = true;
            sheet.format.default_row_height_pt = Some(default_pt);
            let grid = GridGeometry::new(&sheet, &styles());
            for row in (0..1_024).chain([100_000, xlsx_model::MAX_ROWS - 1]) {
                assert_eq!(grid.row_at_y(grid.row_y(row)), row, "default {default_pt}");
            }
            let grid = GridGeometry::with_sizes(
                &sheet,
                &styles(),
                row_pt_to_px(default_pt),
                default_pt,
                NormalFace::from_styles(&styles()),
                ColumnScale::DEFAULT,
                RowFit::Screen,
                None,
            );
            for col in 0..xlsx_model::MAX_COLS {
                assert_eq!(grid.col_at_x(grid.col_x(col)), col, "default {default_pt}");
            }
        }
    }

    #[test]
    fn dense_sizes_use_one_compact_allocation() {
        for rows in [100_000, xlsx_model::MAX_ROWS] {
            let values: Vec<_> = (0..rows).map(|row| (row, 18.0)).collect();
            let sizes = Sizes::from_values(xlsx_model::MAX_ROWS, 20.0, &values);
            let bytes = sizes.chunks.capacity() * std::mem::size_of::<SizeChunk>();
            assert!(bytes <= rows as usize * 5, "allocated {bytes} bytes");
            assert_eq!(sizes.offset(rows), rows as f32 * 18.0);
        }
        let sizes = Sizes::from_values(xlsx_model::MAX_ROWS, 20.0, &[]);
        assert_eq!(sizes.chunks.capacity(), 0);
    }

    #[test]
    fn size_updates_preserve_chunk_sums_and_explicit_bounds() {
        let mut sizes = Sizes::from_values(xlsx_model::MAX_ROWS, 0.0, &[(0, 3.0)]);
        for row in [255, 256, 100_000, xlsx_model::MAX_ROWS - 1] {
            sizes.set(row, Some(7.0));
            assert_eq!(sizes.end, row + 1);
            assert_eq!(sizes.at(sizes.offset(row)), row);
        }
        assert_eq!(sizes.offset(xlsx_model::MAX_ROWS), 31.0);
        sizes.set(256, Some(0.0));
        assert_eq!(sizes.offset(xlsx_model::MAX_ROWS), 24.0);
        for (row, end) in [
            (xlsx_model::MAX_ROWS - 1, 100_001),
            (100_000, 257),
            (256, 256),
            (255, 1),
            (0, 0),
        ] {
            sizes.set(row, None);
            assert_eq!(sizes.end, end);
            assert_eq!(sizes.at(sizes.offset(end)), end);
        }
        assert_eq!(sizes.offset(xlsx_model::MAX_ROWS), 0.0);
    }

    #[test]
    fn autofit_matches_the_row_bands_excel_renders() {
        assert_eq!(autofit_row_height_pt(11.0), 14.0);
        assert_eq!(autofit_row_height_pt(12.0), 15.5);
        assert_eq!(autofit_row_height_pt(24.0), 33.0);
        assert_eq!(autofit_row_height_pt(30.0), 41.75);
        assert_eq!(autofit_row_height_pt(0.0), 0.0);
    }

    #[test]
    fn an_unsized_row_takes_its_tallest_font_unless_the_sheet_pins_it() {
        let mut styles = Stylesheet::default();
        styles.fonts.push(Font {
            size_pt: Some(30.0),
            ..Font::default()
        });
        styles.cell_xfs.push(Xf {
            font: Some(0),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("S");
        sheet.set_cell(
            CellRef::new(1, 0),
            xlsx_model::workbook::Cell {
                style: Some(0),
                ..Default::default()
            },
        );
        let default_px = row_pt_to_px(DEFAULT_ROW_HEIGHT_PT);
        let grown = GridGeometry::new(&sheet, &styles);
        assert_eq!(grown.row_y(1), default_px);
        assert!(
            (grown.row_y(2) - grown.row_y(1) - row_pt_to_px(autofit_row_height_pt(30.0))).abs()
                < 0.001
        );

        sheet.format.custom_height = true;
        let pinned = GridGeometry::new(&sheet, &styles);
        assert_eq!(pinned.row_y(2), default_px * 2.0);

        sheet.format.default_row_height_pt = Some(DEFAULT_ROW_HEIGHT_PT);
        let pinned_declared = GridGeometry::new(&sheet, &styles);
        assert_eq!(pinned_declared.row_y(2), default_px * 2.0);

        sheet.format.custom_height = false;
        let declared = GridGeometry::new(&sheet, &styles);
        assert!(
            (declared.row_y(2) - declared.row_y(1) - row_pt_to_px(autofit_row_height_pt(30.0)))
                .abs()
                < 0.001
        );

        sheet.format.default_row_height_pt = None;
        sheet.row_heights.insert(1, 9.0);
        let authored = GridGeometry::new(&sheet, &styles);
        assert!((authored.row_y(2) - authored.row_y(1) - row_pt_to_px(9.0)).abs() < 0.001);
    }

    #[test]
    fn stored_heights_keep_their_values_under_a_declared_default_on_screen() {
        let styles = normal_styles("Calibri", 11.0);
        let mut sheet = sheet_with(&[], &[(0, 15.0), (1, 24.0), (2, 37.5)]);
        // calibri 11 fits 14 pt, over 12.75 and under 15; 410 is above excel's 409.5 pt maximum.
        for declared in [12.75, 15.0, 410.0] {
            sheet.format.default_row_height_pt = Some(declared);
            let grid = GridGeometry::new(&sheet, &styles);
            for (row, pt) in [(0, 15.0), (1, 24.0), (2, 37.5)] {
                assert!((grid.row_y(row + 1) - grid.row_y(row) - row_pt_to_px(pt)).abs() < 0.001);
            }
        }
    }

    /// `text` in column A of `row`, in cell style `style`.
    fn put_text(sheet: &mut Sheet, row: RowId, text: &str, style: Option<u32>) {
        sheet.set_cell(
            CellRef::new(row, 0),
            xlsx_model::workbook::Cell {
                value: CellValue::Text { value: text.into() },
                style,
                ..Default::default()
            },
        );
    }

    #[test]
    fn a_stored_row_and_an_unsized_row_at_the_declared_default_match_on_screen() {
        let styles = normal_styles("Calibri", 11.0);
        let mut sheet = sheet_with(&[], &[(0, 15.0)]);
        sheet.format.default_row_height_pt = Some(15.0);
        put_text(&mut sheet, 0, "stored", None);
        put_text(&mut sheet, 1, "unsized", None);
        let mut grid = GridGeometry::new(&sheet, &styles);
        let rows =
            |grid: &GridGeometry| (grid.row_y(1) - grid.row_y(0), grid.row_y(2) - grid.row_y(1));
        assert_eq!(rows(&grid), (row_pt_to_px(15.0), row_pt_to_px(15.0)));
        grid.update_rows(&sheet, &styles, [0, 1]);
        assert_eq!(rows(&grid), (row_pt_to_px(15.0), row_pt_to_px(15.0)));
    }

    #[test]
    fn wrapped_text_under_a_declared_default_keeps_the_default() {
        // two wrapped lines of calibri 11 need 28 pt, under the declared 30.
        let mut styles = normal_styles("Calibri", 11.0);
        styles.cell_xfs = vec![Xf {
            alignment: Some(xlsx_model::styles::Alignment {
                wrap_text: true,
                ..Default::default()
            }),
            ..Xf::default()
        }];
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(30.0);
        put_text(&mut sheet, 0, "a\nb", Some(0));
        let mut grid = GridGeometry::new(&sheet, &styles);
        assert_eq!(grid.row_y(1), row_pt_to_px(30.0));
        put_text(&mut sheet, 1, "a\nb", Some(0));
        grid.update_rows(&sheet, &styles, [1]);
        assert_eq!(grid.row_y(2) - grid.row_y(1), row_pt_to_px(30.0));
    }

    #[test]
    fn smaller_text_keeps_the_declared_default_row_height() {
        // excel draws a row of verdana 9 text at the sheet's declared 15pt.
        let mut styles = normal_styles("Calibri", 11.0);
        styles.fonts.push(Font {
            name: Some("Verdana".into()),
            size_pt: Some(9.0),
            ..Font::default()
        });
        styles.cell_xfs = vec![
            Xf::default(),
            Xf {
                font: Some(1),
                ..Xf::default()
            },
        ];
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(15.0);
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::workbook::Cell {
                value: CellValue::Text {
                    value: "Instruction".into(),
                },
                style: Some(1),
                ..Default::default()
            },
        );
        let grid = GridGeometry::new(&sheet, &styles);
        assert!((grid.row_y(1) - row_pt_to_px(15.0)).abs() < 0.001);
    }

    #[test]
    fn a_row_style_with_a_smaller_font_keeps_the_declared_default() {
        let mut styles = normal_styles("Calibri", 11.0);
        styles.fonts.push(Font {
            size_pt: Some(8.0),
            ..Font::default()
        });
        styles.cell_xfs = vec![
            Xf::default(),
            Xf {
                font: Some(1),
                ..Xf::default()
            },
        ];
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(15.0);
        sheet.row_styles.insert(2, 1);
        let mut grid = GridGeometry::new(&sheet, &styles);
        assert_eq!(grid.row_y(3) - grid.row_y(2), row_pt_to_px(15.0));
        sheet.row_styles.insert(3, 1);
        grid.update_rows(&sheet, &styles, [3]);
        assert_eq!(grid.row_y(4) - grid.row_y(3), row_pt_to_px(15.0));
    }

    #[test]
    fn unusable_declared_default_row_heights_allow_autofit() {
        let styles = normal_styles("Calibri", 11.0);
        let mut sheet = Sheet::new("S");
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::workbook::Cell {
                value: CellValue::Text {
                    value: "Instruction".into(),
                },
                ..Default::default()
            },
        );
        let expected = row_pt_to_px(autofit_row_height_pt(11.0));
        for default_pt in [f64::NAN, f64::INFINITY, 1e39, 410.0] {
            sheet.format.default_row_height_pt = Some(default_pt);
            let grid = GridGeometry::new(&sheet, &styles);
            let height = grid.row_y(1) - grid.row_y(0);
            assert!(height.is_finite(), "default row height {default_pt}");
            assert_eq!(height, expected, "default row height {default_pt}");
        }
    }

    #[test]
    fn an_unstyled_row_fits_the_normal_size_not_eleven_points() {
        let mut styles = Stylesheet::default();
        styles.fonts.push(Font {
            name: Some("Arial".into()),
            size_pt: Some(10.0),
            ..Font::default()
        });
        styles.cell_xfs.push(Xf {
            font: Some(0),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(12.0);
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::workbook::Cell {
                style: Some(0),
                ..Default::default()
            },
        );
        let grid = GridGeometry::new(&sheet, &styles);
        assert!((grid.row_y(1) - row_pt_to_px(autofit_row_height_pt(10.0))).abs() < 0.001);
        assert!((grid.row_y(1) - row_pt_to_px(autofit_row_height_pt(11.0))).abs() > 1.0);
    }

    #[test]
    fn printing_ignores_a_non_finite_metric_font_size() {
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 15.0,
            default_column_width: None,
            font_size_pt: f32::INFINITY,
            font_family: "Calibri".into(),
            font_ascent: 14.0,
            font_descent: 4.0,
        };
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(15.0);
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::workbook::Cell {
                value: xlsx_model::value::CellValue::Number { value: 1.0 },
                ..Default::default()
            },
        );
        let grid = GridGeometry::for_print(&sheet, &Stylesheet::default(), &metrics);
        assert!(grid.row_y(1).is_finite());
        assert!(
            (grid.row_y(1) - row_pt_to_px(autofit_row_height_pt(DEFAULT_FONT_SIZE_PT))).abs()
                < 0.001
        );
    }

    #[test]
    fn printing_fits_an_unstyled_row_to_the_metrics_the_text_falls_back_to() {
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 19.5,
            default_column_width: None,
            font_size_pt: 16.0,
            font_family: "Arial".into(),
            font_ascent: 14.0,
            font_descent: 4.0,
        };
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(19.5);
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::workbook::Cell {
                value: xlsx_model::value::CellValue::Number { value: 1.0 },
                ..Default::default()
            },
        );
        let grid = GridGeometry::for_print(&sheet, &Stylesheet::default(), &metrics);
        assert!((grid.row_y(1) - row_pt_to_px(20.0)).abs() < 0.001);
    }

    fn synthetic_print_parts(
        normal_family: &str,
        normal_size_pt: f64,
        sheet_xml: &str,
    ) -> Vec<(String, Vec<u8>)> {
        let styles = format!(
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="{normal_size_pt}"/><name val="{normal_family}"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
        );
        vec![
            (
                "xl/workbook.xml".into(),
                br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec(),
            ),
            (
                "xl/_rels/workbook.xml.rels".into(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec(),
            ),
            ("xl/styles.xml".into(), styles.into_bytes()),
            ("xl/worksheets/sheet1.xml".into(), sheet_xml.as_bytes().to_vec()),
        ]
    }

    fn synthetic_print_workbook(
        normal_family: &str,
        normal_size_pt: f64,
        sheet_xml: &str,
    ) -> xlsx_model::Workbook {
        xlsx_parse::parse_workbook(&synthetic_print_parts(
            normal_family,
            normal_size_pt,
            sheet_xml,
        ))
        .unwrap()
    }

    #[test]
    fn print_does_not_scale_stored_ht_up_when_calibri_default_is_below_natural() {
        let rows: String = (1..=55)
            .map(|r| {
                let ht = if r <= 50 { 13 } else { 15 };
                let cell = format!(r#"<c r="A{r}"><v>{r}</v></c>"#);
                format!(r#"<row r="{r}" ht="{ht}" customHeight="1">{cell}</row>"#)
            })
            .collect();
        let sheet_xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="12.75"/><cols><col min="1" max="4" width="10" customWidth="1"/></cols><sheetData>{rows}</sheetData></worksheet>"#
        );
        let workbook = synthetic_print_workbook("Calibri", 11.0, &sheet_xml);
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 12.75,
            default_column_width: None,
            font_size_pt: 11.0,
            font_family: "Calibri".into(),
            font_ascent: 10.0,
            font_descent: 3.0,
        };
        let grid = GridGeometry::for_print(&workbook.sheets[0], &workbook.styles, &metrics);
        let actual_height = grid.row_y(55) - grid.row_y(0);
        let expected_height = row_pt_to_px(50.0 * 13.0 + 5.0 * 15.0);
        assert!(
            (actual_height - expected_height).abs() < 0.01,
            "expected {expected_height}px (725pt), got {actual_height}px"
        );
        let actual_width = grid.col_x(4) - grid.col_x(0);
        assert!(
            (actual_width - 320.0).abs() < 0.01,
            "expected 320px, got {actual_width}px"
        );
    }

    #[test]
    fn print_sizes_columns_without_a_width_from_the_sheets_base_width() {
        for (format, points) in [
            ("", 53.0),
            (r#"baseColWidth="8""#, 53.0),
            (r#"baseColWidth="10""#, 65.0),
            (r#"baseColWidth="0""#, 5.0),
            (r#"baseColWidth="10" defaultColWidth="12""#, 72.0),
        ] {
            let sheet_xml = format!(
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr {format} defaultRowHeight="15"/><cols><col min="1" max="1" width="10" customWidth="1"/></cols><sheetData/></worksheet>"#
            );
            let workbook = synthetic_print_workbook("Calibri", 11.0, &sheet_xml);
            let sheet = &workbook.sheets[0];
            let metrics = print_metrics_for_sheet(sheet, &workbook.styles, 72.0, |_, _, _, _| {
                Ok::<_, ()>((6.0, 10.0, 3.0))
            })
            .unwrap();
            let grid = GridGeometry::for_print(sheet, &workbook.styles, &metrics);
            let width = |col| (grid.col_x(col + 1) - grid.col_x(col)) * 0.75;
            assert!((width(0) - 60.0).abs() < 0.01, "{format}: {}", width(0));
            for col in [1, 7] {
                assert!(
                    (width(col) - points).abs() < 0.01,
                    "{format}: {}",
                    width(col)
                );
            }
        }
    }

    #[test]
    fn print_custom_rows_without_a_number_follow_the_previous_row() {
        let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="15"/><sheetData><row/><row ht="24" customHeight="1"/><row r="7"/><row ht="24" customHeight="1"/></sheetData></worksheet>"#;
        let parsed = xlsx_parse::parse_workbook_with_owned_package(synthetic_print_parts(
            "Calibri", 11.0, sheet_xml,
        ))
        .unwrap();
        let (_, rows) = parsed.package.source_print_custom_rows(0).unwrap();
        assert_eq!(rows.into_iter().collect::<Vec<_>>(), [1, 7]);
    }

    #[test]
    fn print_shrinks_stored_ht_when_calibri_default_is_above_natural() {
        let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="15"/><sheetData><row r="1" ht="15" customHeight="1"><c r="A1"><v>1</v></c></row><row r="2" ht="24" customHeight="1"><c r="A2"><v>2</v></c></row></sheetData></worksheet>"#;
        let parsed = xlsx_parse::parse_workbook_with_owned_package(synthetic_print_parts(
            "Calibri", 11.0, sheet_xml,
        ))
        .unwrap();
        let (family, rows) = parsed.package.source_print_custom_rows(0).unwrap();
        let workbook = parsed.workbook;
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 15.0,
            default_column_width: None,
            font_size_pt: 11.0,
            font_family: "Calibri".into(),
            font_ascent: 10.0,
            font_descent: 3.0,
        };
        let grid = GridGeometry::for_print_with_custom_rows(
            &workbook.sheets[0],
            &workbook.styles,
            &metrics,
            Some((family, |row| rows.contains(&row))),
        );
        for (row, expected_pt) in [(0, 14.0), (1, 22.0)] {
            let actual = grid.row_y(row + 1) - grid.row_y(row);
            let expected = row_pt_to_px(expected_pt);
            assert!(
                (actual - expected).abs() < 0.01,
                "row {row}: expected {expected}px ({expected_pt}pt), got {actual}px"
            );
        }
    }

    fn assert_unpinned_default_print_height(
        family: &str,
        size_pt: f64,
        declared_pt: f32,
        expected_row_pt: f64,
        populated_rows: u32,
        total_rows: u32,
    ) {
        assert!(populated_rows <= total_rows);
        let rows: String = (1..=populated_rows)
            .map(|r| format!(r#"<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>"#))
            .collect();
        let sheet_xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="{declared_pt}"/><cols><col min="1" max="4" width="10" customWidth="1"/></cols><sheetData>{rows}</sheetData></worksheet>"#
        );
        let parsed = xlsx_parse::parse_workbook_with_owned_package(synthetic_print_parts(
            family, size_pt, &sheet_xml,
        ))
        .unwrap();
        let (source_family, custom_rows) = parsed.package.source_print_custom_rows(0).unwrap();
        let workbook = parsed.workbook;
        let metrics = PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: declared_pt,
            default_column_width: None,
            font_size_pt: size_pt as f32,
            font_family: family.into(),
            font_ascent: size_pt as f32 * 0.9,
            font_descent: size_pt as f32 * 0.2,
        };
        let grid = GridGeometry::for_print_with_custom_rows(
            &workbook.sheets[0],
            &workbook.styles,
            &metrics,
            Some((source_family, |row| custom_rows.contains(&row))),
        );
        let actual_height = grid.row_y(total_rows) - grid.row_y(0);
        let expected_pt = f64::from(total_rows) * expected_row_pt;
        let expected_height = row_pt_to_px(expected_pt);
        assert!(
            (actual_height - expected_height).abs() < 0.01,
            "expected {expected_height}px ({expected_pt}pt), got {actual_height}px"
        );
        let actual_width = grid.col_x(4) - grid.col_x(0);
        assert!(
            (actual_width - 320.0).abs() < 0.01,
            "expected 320px, got {actual_width}px"
        );
    }

    #[test]
    fn print_recomputes_unpinned_arial_10_default_row_height_above_natural() {
        assert_unpinned_default_print_height("Arial", 10.0, 15.0, 13.0, 25, 55);
    }

    #[test]
    #[ignore = "unmeasured: Excel print row pitch for unpinned Calibri 11 defaultRowHeight=16.8"]
    fn print_recomputes_unpinned_calibri_11_default_row_height_above_natural() {
        assert_unpinned_default_print_height("Calibri", 11.0, 16.8, 14.0, 25, 50);
    }

    #[test]
    fn a_non_finite_normal_font_size_fits_rows_at_the_default_size() {
        // an infinite normal size falls back to 11 pt, which fits 14 pt over the declared 12.75.
        let styles = normal_styles("Calibri", f64::INFINITY);
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = Some(12.75);
        put_text(&mut sheet, 0, "unstyled", None);
        let grid = GridGeometry::new(&sheet, &styles);
        assert_eq!(grid.row_y(1), row_pt_to_px(14.0));
    }

    #[test]
    fn the_normal_face_comes_from_the_first_cell_format_not_the_font_table() {
        let mut styles = Stylesheet::default();
        styles.fonts.push(Font {
            name: Some("Calibri".into()),
            size_pt: Some(11.0),
            ..Font::default()
        });
        styles.fonts.push(Font {
            name: Some("Comic Sans MS".into()),
            size_pt: Some(30.0),
            ..Font::default()
        });
        styles.cell_xfs.push(Xf {
            font: Some(1),
            ..Xf::default()
        });
        let mut sheet = Sheet::new("S");
        put_text(&mut sheet, 0, "unstyled", None);
        let grid = GridGeometry::new(&sheet, &styles);
        assert!((grid.row_y(1) - row_pt_to_px(autofit_row_height_pt(30.0))).abs() < 0.001);
    }

    #[test]
    fn zero_height_content_rows_use_default_height_and_hit_testing() {
        let parts = vec![
            (
                "xl/workbook.xml".into(),
                br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec(),
            ),
            (
                "xl/_rels/workbook.xml.rels".into(),
                br#"<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>"#.to_vec(),
            ),
            (
                "xl/worksheets/sheet1.xml".into(),
                br#"<worksheet><sheetFormatPr defaultRowHeight="12.75" zeroHeight="1"/><sheetData><row r="1" ht="15"/><row r="2"><c r="A2" t="inlineStr"><is><t>visible</t></is></c></row><row r="4" hidden="1"/><row r="5"/></sheetData></worksheet>"#.to_vec(),
            ),
        ];
        let workbook = xlsx_parse::parse_workbook(&parts).unwrap();
        let sheet = &workbook.sheets[0];
        let mut grid = GridGeometry::new(sheet, &workbook.styles);
        assert_eq!(grid.row_y(1), 20.0);
        assert_eq!(grid.row_y(2) - grid.row_y(1), 17.0);
        assert_eq!(grid.row_y(3) - grid.row_y(2), 0.0);
        assert_eq!(grid.row_y(4) - grid.row_y(3), 0.0);
        assert_eq!(grid.row_y(5) - grid.row_y(4), 0.0);
        assert_eq!(grid.row_at_y(21.0), 1);
        grid.update_rows(sheet, &workbook.styles, [1, 2, 3, 4]);
        assert_eq!(grid.row_y(2), 37.0);
        assert_eq!(grid.row_y(5), 37.0);
    }

    #[test]
    fn zero_height_geometry_tracks_style_only_cells_and_row_styles() {
        let styles = Stylesheet::default();
        let mut sheet = Sheet::new("Rows");
        sheet.format.zero_height = true;
        sheet.format.default_row_height_pt = Some(12.75);
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::Cell {
                style: Some(0),
                ..Default::default()
            },
        );
        sheet.row_styles.insert(1, 0);
        sheet.row_heights.insert(2, 0.0);
        sheet.set_cell(
            CellRef::new(2, 0),
            xlsx_model::Cell {
                style: Some(0),
                ..Default::default()
            },
        );
        let mut grid = GridGeometry::new(&sheet, &styles);
        assert_eq!(grid.row_y(1), 17.0);
        assert_eq!(grid.row_y(2), 34.0);
        assert_eq!(grid.row_y(3), 34.0);
        sheet.set_cell(CellRef::new(0, 0), Default::default());
        sheet.row_styles.clear();
        grid.update_rows(&sheet, &styles, [0, 1]);
        assert_eq!(grid.row_y(3), 0.0);
        sheet.row_styles.insert(3, 0);
        grid.update_rows(&sheet, &styles, [3]);
        assert_eq!(grid.row_y(4), 17.0);
        assert_eq!(grid.row_at_y(1.0), 3);
    }

    #[test]
    fn zero_height_collapses_only_the_unsized_rows() {
        let mut styles = Stylesheet::default();
        styles.fonts.push(Font {
            size_pt: Some(30.0),
            ..Font::default()
        });
        styles.cell_xfs.push(Xf {
            font: Some(0),
            ..Xf::default()
        });
        let mut sheet = sheet_with(&[], &[(1, 24.0)]);
        sheet.format.zero_height = true;
        sheet.set_cell(
            CellRef::new(0, 0),
            xlsx_model::workbook::Cell {
                style: Some(0),
                ..Default::default()
            },
        );
        let grid = GridGeometry::new(&sheet, &styles);
        assert_eq!(grid.row_y(1), row_pt_to_px(DEFAULT_ROW_HEIGHT_PT));
        assert!((grid.row_y(2) - grid.row_y(1) - row_pt_to_px(24.0)).abs() < 0.001);
        assert_eq!(grid.row_y(3), grid.row_y(2));
    }

    #[test]
    fn unit_conversion_anchors() {
        let px = col_chars_to_px(DEFAULT_COL_WIDTH_CHARS);
        assert!((px - 64.0).abs() < 0.1, "default col width was {px}");
        assert_eq!(row_pt_to_px(DEFAULT_ROW_HEIGHT_PT), 20.0);
        assert_eq!(col_chars_to_px(0.0), 0.0);
        assert_eq!(emu_to_px(9_525), 1.0);
    }

    fn normal_styles(name: &str, size_pt: f64) -> Stylesheet {
        let mut styles = Stylesheet::default();
        styles.fonts = vec![Font {
            name: Some(name.into()),
            size_pt: Some(size_pt),
            ..Default::default()
        }];
        styles
    }

    #[test]
    fn screen_columns_count_in_the_normal_fonts_digit() {
        let sheet = sheet_with(&[(0, 17.0), (2, 0.0)], &[]);
        let calibri = GridGeometry::new(&sheet, &normal_styles("Calibri", 11.0));
        assert_eq!(calibri.col_x(1), 119.0);
        assert_eq!(calibri.col_x(2) - calibri.col_x(1), 64.0);
        assert_eq!(calibri.col_x(3), calibri.col_x(2));
        let verdana = GridGeometry::new(&sheet, &normal_styles("Verdana", 10.0));
        assert_eq!(verdana.col_x(1), 136.0);
        assert_eq!(verdana.col_x(2) - verdana.col_x(1), 72.0);
        let arial = GridGeometry::new(&sheet, &normal_styles("Arial", 10.0));
        assert_eq!(arial.col_x(1), 119.0);
        assert_eq!(arial.col_x(2) - arial.col_x(1), 64.0);
    }

    #[test]
    fn unsized_screen_columns_take_the_sheets_default_width() {
        let calibri = normal_styles("Calibri", 11.0);
        let mut sheet = sheet_with(&[(0, 17.0), (2, 0.0)], &[]);
        sheet.format.default_col_width = Some(22.86);
        let grid = GridGeometry::new(&sheet, &calibri);
        assert_eq!(grid.col_x(1), 119.0);
        assert_eq!(grid.col_x(2) - grid.col_x(1), 160.0);
        assert_eq!(grid.col_x(3), grid.col_x(2));
        assert_eq!(grid.col_x(4) - grid.col_x(3), 160.0);
        sheet.format.base_col_width = Some(20);
        assert_eq!(GridGeometry::new(&sheet, &calibri).col_x(2), 279.0);

        sheet.format.default_col_width = None;
        sheet.format.base_col_width = Some(10);
        let grid = GridGeometry::new(&sheet, &calibri);
        assert_eq!(grid.col_x(2) - grid.col_x(1), 80.0);
        let verdana = GridGeometry::new(&sheet, &normal_styles("Verdana", 10.0));
        assert_eq!(verdana.col_x(2) - verdana.col_x(1), 88.0);
        sheet.format.default_col_width = Some(10.66);
        let verdana = GridGeometry::new(&sheet, &normal_styles("Verdana", 10.0));
        assert_eq!(verdana.col_x(2) - verdana.col_x(1), 85.0);
    }

    #[test]
    fn resized_columns_keep_the_normal_fonts_digit() {
        let styles = normal_styles("Verdana", 10.0);
        let mut sheet = sheet_with(&[(0, 17.0)], &[]);
        let mut grid = GridGeometry::new(&sheet, &styles);
        sheet.col_widths.insert(0, 10.0);
        grid.update_columns(&sheet, &styles, [0]);
        assert_eq!(grid.col_x(1), GridGeometry::new(&sheet, &styles).col_x(1));
        assert_eq!(grid.col_x(1), 80.0);
    }

    #[test]
    fn all_default_grid_extrapolates() {
        let g = GridGeometry::new(&Sheet::new("S"), &styles());
        let dc = col_chars_to_px(DEFAULT_COL_WIDTH_CHARS);
        let dr = row_pt_to_px(DEFAULT_ROW_HEIGHT_PT);
        assert_eq!(g.col_x(0), 0.0);
        assert_eq!(g.col_x(3), 3.0 * dc);
        assert_eq!(g.row_y(10), 10.0 * dr);
        assert_eq!(g.col_at_x(dc * 2.5), 2);
        assert_eq!(g.row_at_y(dr * 4.0), 4);
        assert_eq!(g.col_at_x(-5.0), 0);
    }

    #[test]
    fn custom_widths_and_binary_search_edges() {
        let g = GridGeometry::new(&sheet_with(&[(0, 20.0), (2, 4.0)], &[(0, 30.0)]), &styles());
        let w0 = col_chars_to_px(20.0);
        let w1 = col_chars_to_px(DEFAULT_COL_WIDTH_CHARS);
        let w2 = col_chars_to_px(4.0);
        assert_eq!(g.col_x(0), 0.0);
        assert_eq!(g.col_x(1), w0);
        assert_eq!(g.col_x(2), w0 + w1);
        assert_eq!(g.col_x(3), w0 + w1 + w2);

        assert_eq!(g.col_at_x(0.0), 0);
        assert_eq!(g.col_at_x(w0), 1);
        assert_eq!(g.col_at_x(w0 + w1), 2);
        assert_eq!(g.col_at_x(w0 - 0.01), 0);
        assert_eq!(g.col_at_x(w0 + w1 + w2), 3);

        assert_eq!(g.row_y(1), row_pt_to_px(30.0));
    }

    #[test]
    fn viewport_range_covers_visible_cells() {
        let g = GridGeometry::new(&Sheet::new("S"), &styles());
        let dc = col_chars_to_px(DEFAULT_COL_WIDTH_CHARS);
        let dr = row_pt_to_px(DEFAULT_ROW_HEIGHT_PT);
        let vp = Viewport {
            x: dc * 1.5,
            y: dr * 2.5,
            width: dc * 2.0,
            height: dr * 1.0,
        };
        let (rows, cols) = g.viewport_range(&vp);
        assert_eq!(cols, 1..4);
        assert_eq!(rows, 2..4);
    }

    #[test]
    fn hidden_default_columns_preserve_visible_spans_and_end_at_the_sized_prefix() {
        let g = GridGeometry::with_sizes(
            &sheet_with(&[(1, 12.0), (3, 10.0), (4, 0.0)], &[]),
            &styles(),
            0.0,
            DEFAULT_ROW_HEIGHT_PT,
            NormalFace::from_styles(&styles()),
            ColumnScale::DEFAULT,
            RowFit::Screen,
            None,
        );
        let first_width = col_chars_to_px(12.0);
        let total_width = first_width + col_chars_to_px(10.0);
        assert_eq!(g.col_x(1), 0.0);
        assert_eq!(g.col_x(2), first_width);
        assert_eq!(g.col_x(3), first_width);
        assert_eq!(g.col_x(16_384), total_width);
        assert_eq!(g.col_at_x(-1.0), 0);
        assert_eq!(g.col_at_x(0.0), 1);
        assert_eq!(g.col_at_x(first_width), 3);
        assert_eq!(g.col_at_x(total_width - 0.01), 3);
        assert_eq!(g.col_at_x(total_width), 5);
        assert_eq!(g.col_at_x(total_width + 100.0), 5);
        assert_eq!(
            g.viewport_range(&Viewport {
                x: 0.0,
                y: 0.0,
                width: total_width + 100.0,
                height: 20.0,
            })
            .1,
            1..4
        );
    }

    #[test]
    fn last_sized_tracks_mutations() {
        const LIMIT: u32 = 4 * SIZE_CHUNK_LEN as u32;
        let mut seed = 0x9e37_79b9_u32;
        let mut next = move || {
            seed ^= seed << 13;
            seed ^= seed >> 17;
            seed ^= seed << 5;
            seed
        };
        for default in [0.0_f32, 20.0] {
            for round in 0..48 {
                let mut values = BTreeMap::new();
                for _ in 0..next() % 12 {
                    let index = next() % LIMIT;
                    values.insert(index, if next() % 3 == 0 { 0.0 } else { 7.0 });
                }
                if round % 2 == 0 {
                    for index in next() % LIMIT..LIMIT {
                        values.insert(index, 0.0);
                    }
                }
                let pairs: Vec<_> = values.iter().map(|(&index, &size)| (index, size)).collect();
                let mut sizes = Sizes::from_values(LIMIT, default, &pairs);
                let mut model: Vec<_> = (0..LIMIT)
                    .map(|index| values.get(&index).copied())
                    .collect();
                let expected = |model: &[Option<f32>]| {
                    model
                        .iter()
                        .rposition(|size| size.unwrap_or(default) > 0.0)
                        .map(|index| index as u32)
                };
                assert_eq!(sizes.last_sized(), expected(&model), "round {round}");
                for step in 0..32 {
                    let index = if next() % 2 == 0 {
                        next() % LIMIT
                    } else {
                        (expected(&model).unwrap_or(0) + next() % 5)
                            .saturating_sub(2)
                            .min(LIMIT - 1)
                    };
                    let size = match next() % 3 {
                        0 => None,
                        1 => Some(0.0),
                        _ => Some(5.0),
                    };
                    sizes.set(index, size);
                    model[index as usize] = size;
                    assert_eq!(
                        sizes.last_sized(),
                        expected(&model),
                        "default {default} round {round} step {step}"
                    );
                }
            }
        }
    }

    #[test]
    fn viewport_range_ends_at_the_last_track_with_extent() {
        let mut sheet = Sheet::new("S");
        for col in 8..MAX_COLS {
            sheet.col_widths.insert(col, 0.0);
        }
        for row in 20..MAX_ROWS {
            sheet.row_heights.insert(row, 0.0);
        }
        let g = GridGeometry::new(&sheet, &styles());
        let right = g.col_x(MAX_COLS);
        let bottom = g.row_y(MAX_ROWS);
        let screen = Viewport {
            x: 0.0,
            y: 0.0,
            width: 1600.0,
            height: 1000.0,
        };
        assert_eq!(g.viewport_range(&screen), (0..20, 0..8));
        let corner = Viewport {
            x: right - 1.0,
            y: bottom - 1.0,
            width: 500.0,
            height: 500.0,
        };
        assert_eq!(g.viewport_range(&corner), (19..20, 7..8));
        let beyond = Viewport {
            x: right,
            y: bottom,
            ..screen
        };
        assert_eq!(
            g.viewport_range(&beyond),
            (MAX_ROWS..MAX_ROWS, MAX_COLS..MAX_COLS)
        );
    }
}
