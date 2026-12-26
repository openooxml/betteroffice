//! Markdown projection of a structured export: per sheet one bounded grid labelled with its
//! A1 columns and row numbers, then its tables, links and objects, then the defined names.
//! By default each block starts with a `<!-- xlsx-export:N -->` marker whose anchor is returned.
//! Document text is escaped; nothing is evaluated or fetched.

use std::collections::BTreeMap;
use std::ops::Range;

use xlsx_model::addr::col_to_letters;
use xlsx_model::{CellRange, CellRef, MAX_COLS, MAX_ROWS};

use super::*;

const STOPPED: &str = "\n_Markdown stopped at its maxBytes limit._\n";
const OMITTED: &str = "_Grid omitted: the Markdown cell limit was reached._\n\n";
const OMITTED_BYTES: &str = "_Grid omitted: the Markdown byte limit was reached._\n\n";
const OMITTED_SHORT: &str = "_Grid omitted._\n\n";

pub(super) struct MarkdownLimits {
    rows: usize,
    columns: usize,
    cells: usize,
    bytes: usize,
    block_markers: bool,
}

fn refused(code: XlsxExportFailureCode, message: String) -> XlsxExportFailure {
    XlsxExportFailure {
        code,
        target: None,
        message,
    }
}

pub(super) fn limits(
    options: &XlsxMarkdownOptions,
    export_bytes: Option<u32>,
) -> std::result::Result<MarkdownLimits, XlsxExportFailure> {
    let bounded = |value: Option<u32>, default: u32, max: u32, name: &str| {
        let value = value.unwrap_or(default);
        if value == 0 {
            return Err(refused(
                XlsxExportFailureCode::InvalidOptions,
                format!("{name} must be positive"),
            ));
        }
        if value > max {
            return Err(refused(
                XlsxExportFailureCode::LimitExceeded,
                format!("{name} is at most {max}"),
            ));
        }
        Ok(value as usize)
    };
    let bytes = options.max_bytes.unwrap_or(DEFAULT_EXPORT_MAX_BYTES);
    if bytes < MIN_MARKDOWN_BYTES {
        return Err(refused(
            XlsxExportFailureCode::LimitExceeded,
            format!("maxBytes must be at least {MIN_MARKDOWN_BYTES}"),
        ));
    }
    Ok(MarkdownLimits {
        block_markers: options.block_markers.unwrap_or(true),
        rows: bounded(
            options.max_rows,
            DEFAULT_MARKDOWN_MAX_ROWS,
            MAX_MARKDOWN_ROWS,
            "maxRows",
        )?,
        columns: bounded(
            options.max_columns,
            DEFAULT_MARKDOWN_MAX_COLUMNS,
            MAX_COLS,
            "maxColumns",
        )?,
        cells: bounded(
            options.max_cells,
            DEFAULT_MARKDOWN_MAX_CELLS,
            MAX_MARKDOWN_CELLS,
            "maxCells",
        )?,
        bytes: {
            bounded(Some(bytes), bytes, MAX_EXPORT_BYTES, "maxBytes")?;
            options
                .max_bytes
                .into_iter()
                .chain(export_bytes)
                .min()
                .unwrap_or(DEFAULT_EXPORT_MAX_BYTES) as usize
        },
    })
}

#[derive(Default)]
pub(super) struct Window {
    row_spans: Vec<Range<u32>>,
    row_count: usize,
    column_spans: Vec<Range<u32>>,
    width: usize,
    clipped: bool,
    omitted: bool,
}

impl Window {
    pub(super) fn new(
        range: CellRange,
        hidden_rows: impl Iterator<Item = (u32, u32)>,
        hidden_columns: impl Iterator<Item = (u32, u32)>,
        included: XlsxExportIncluded,
        limits: &MarkdownLimits,
    ) -> Self {
        let (column_spans, width, more_columns) = first_positions(
            axis(
                range.start.col,
                range.end.col,
                (!included.hidden_columns).then_some(hidden_columns),
            ),
            limits.columns,
        );
        if width == 0 {
            return Self::default();
        }
        let (row_spans, row_count, more_rows) = first_positions(
            axis(
                range.start.row,
                range.end.row,
                (!included.hidden_rows).then_some(hidden_rows),
            ),
            limits.rows,
        );
        Self {
            row_spans,
            row_count,
            column_spans,
            width,
            clipped: more_columns || more_rows,
            omitted: false,
        }
    }

    fn from_sheet(
        sheet: &XlsxExportSheet,
        included: XlsxExportIncluded,
        limits: &MarkdownLimits,
    ) -> Self {
        if sheet.kind != XlsxSheetKind::Worksheet {
            return Self::default();
        }
        let Some(range) = sheet.selected_range.as_deref().and_then(canonical_range) else {
            return Self::default();
        };
        Self::new(
            range,
            spans(&sheet.hidden_rows, parse_row_span).into_iter(),
            spans(&sheet.hidden_columns, parse_column_span).into_iter(),
            included,
            limits,
        )
    }

    fn rows(&self) -> impl Iterator<Item = u32> + '_ {
        self.row_spans
            .iter()
            .cloned()
            .flatten()
            .take(self.row_count)
    }

    fn columns(&self) -> impl Iterator<Item = u32> + '_ {
        self.column_spans.iter().cloned().flatten().take(self.width)
    }

    pub(super) fn positions(&self) -> impl Iterator<Item = CellRef> + '_ {
        self.rows()
            .flat_map(move |row| self.columns().map(move |col| CellRef::new(row, col)))
    }

    fn covered(&mut self, sheet: &XlsxExportSheet) {
        if !sheet.truncated {
            return;
        }
        let end = sheet
            .cells
            .last()
            .and_then(|cell| cell_ref(&cell.anchor))
            .map_or(0, |at| {
                at.row + u32::from(self.columns().last().is_some_and(|col| col <= at.col))
            });
        let covered = self
            .row_spans
            .iter()
            .map(|span| (span.start..span.end.min(end)).len())
            .sum::<usize>()
            .min(self.row_count);
        self.clipped |= covered < self.row_count;
        self.row_count = covered;
    }
}

pub(super) fn share_positions(windows: &mut [Window], limits: &MarkdownLimits) {
    let mut cells = limits.cells;
    let mut order: Vec<_> = windows.iter_mut().filter(|w| w.row_count > 0).collect();
    order.sort_by_key(|w| w.row_count * w.width);
    let count = order.len();
    for (rank, window) in order.into_iter().enumerate() {
        let width = window.width;
        let part = cells / (count - rank);
        let rows = part.max(width).min(cells) / width;
        window.clipped |= rows < window.row_count;
        window.omitted = rows == 0;
        window.row_count = window.row_count.min(rows);
        cells -= window.row_count * width;
    }
}

/// Renders `content` as Markdown. Content that does not validate, and options outside
/// their bounds, are [`Error::InvalidRequest`].
pub fn render_xlsx_markdown(
    content: &XlsxStructuredContent,
    options: &XlsxMarkdownOptions,
) -> Result<XlsxMarkdownContent> {
    let limits = limits(options, None).map_err(|failure| Error::InvalidRequest(failure.message))?;
    render(content, &limits, None)
}

pub(super) fn render(
    content: &XlsxStructuredContent,
    limits: &MarkdownLimits,
    planned: Option<Vec<Window>>,
) -> Result<XlsxMarkdownContent> {
    validate(content).map_err(Error::InvalidRequest)?;
    let from_content = planned.is_none();
    let mut windows = planned.unwrap_or_else(|| {
        content
            .sheets
            .iter()
            .map(|sheet| Window::from_sheet(sheet, content.included, limits))
            .collect()
    });
    for (sheet, window) in content.sheets.iter().zip(&mut windows) {
        window.covered(sheet);
    }
    if from_content {
        share_positions(&mut windows, limits);
    }
    let new_writer = |max, first_marker| Writer {
        max,
        first_marker,
        block_markers: limits.block_markers,
        ..Writer::default()
    };
    let mut writer = Writer {
        diagnostics: content.diagnostics.clone(),
        truncated: content.truncated,
        ..new_writer(limits.bytes, 0)
    };
    if content.sheets.iter().any(|sheet| {
        sheet.cells.iter().any(|cell| {
            cell.formula.is_some() || !matches!(cell.value, XlsxExportValue::Text { .. })
        })
    }) {
        writer.lossy(
            None,
            "Markdown shows each cell's display text; formulas, typed values and number formats stay in the structured export.",
        );
    }
    if content.sheets.iter().any(|sheet| {
        sheet
            .cells
            .iter()
            .any(|cell| cell_lines(&cell.display_text).any(|line| line.chars().any(breaks_line)))
    }) {
        writer.note_line_breaks();
    }
    let mut sheets = Vec::new();
    let mut order = Vec::new();
    let mut reserved = 0usize;
    let mut first_marker = 0;
    let mut total = 0usize;
    for (sheet, window) in content.sheets.iter().zip(&windows) {
        let mut part = new_writer(limits.bytes, first_marker);
        let heading = part.heading_len(first_marker, sheet);
        render_sheet(&mut part, sheet, window).map_err(Error::InvalidRequest)?;
        first_marker += part.anchors.len();
        let need = if part.stopped {
            limits.bytes + 1
        } else {
            part.out.len()
        };
        let minimum = need.min(heading + OMITTED_SHORT.len());
        reserved = reserved.saturating_add(minimum);
        total = total.saturating_add(need);
        if total > limits.bytes {
            part = new_writer(0, part.first_marker);
        }
        order.push((need - minimum, sheets.len(), minimum));
        sheets.push(part);
    }
    let mut names = new_writer(limits.bytes.saturating_sub(total), first_marker);
    if total <= limits.bytes {
        render_names(&mut names, content);
    }
    let cut = total > limits.bytes || names.stopped;
    if cut {
        writer.max -= STOPPED.len();
        if reserved > writer.max {
            render_headings(&mut writer, content, &windows);
            writer.stopped = true;
            return Ok(writer.finish());
        }
        let mut spare = writer.max - reserved;
        order.sort_unstable();
        for (rank, (extra, index, minimum)) in order.into_iter().enumerate() {
            let share = spare / (sheets.len() - rank);
            let part = &mut sheets[index];
            if part.max == 0 || extra > share {
                *part = new_writer(minimum + share, part.first_marker);
                render_sheet(part, &content.sheets[index], &windows[index])
                    .map_err(Error::InvalidRequest)?;
            }
            spare = spare + minimum - part.out.len();
        }
    }
    for (index, part) in sheets.into_iter().enumerate() {
        let window = &windows[index];
        if part.stopped || (window.clipped && window.row_count > 0) {
            writer.partial(&content.sheets[index]);
        }
        writer.append(part);
    }
    if cut {
        render_names(&mut writer, content);
        writer.stopped = true;
    } else {
        writer.append(names);
    }
    Ok(writer.finish())
}

fn render_headings(writer: &mut Writer, content: &XlsxStructuredContent, windows: &[Window]) {
    let mut spare = writer.max;
    for (index, sheet) in content.sheets.iter().enumerate() {
        let size = writer.heading_len(index, sheet);
        spare = spare.saturating_sub(size);
    }
    for (sheet, window) in content.sheets.iter().zip(windows) {
        let grid = window.omitted || window.row_count > 0;
        if grid || has_items(sheet) {
            writer.partial(sheet);
        }
        if writer.stopped || !writer.marked(sheet.anchor.clone(), &sheet_heading(sheet)) {
            continue;
        }
        if spare >= OMITTED_SHORT.len() && grid {
            writer.push(OMITTED_SHORT);
            spare -= OMITTED_SHORT.len();
        }
    }
}

fn render_names(writer: &mut Writer, content: &XlsxStructuredContent) {
    let start = writer.out.len();
    if !content.defined_names.is_empty() && writer.push("## Defined names\n\n") {
        for (index, defined) in content.defined_names.iter().enumerate() {
            let scope = defined
                .local_sheet
                .as_ref()
                .map(|sheet| format!(" ({})", inline(&sheet.name)))
                .unwrap_or_default();
            let hidden = if defined.hidden { " (hidden)" } else { "" };
            let line = format!(
                "{}{scope}{hidden}: {}\n",
                inline(&defined.name),
                inline(&defined.formula)
            );
            if !writer.item(defined.anchor.clone(), &line) {
                if index == 0 {
                    writer.out.truncate(start);
                }
                break;
            }
        }
    }
}

#[derive(Default)]
struct Writer {
    out: String,
    max: usize,
    block_markers: bool,
    first_marker: usize,
    anchors: Vec<XlsxMarkdownAnchor>,
    diagnostics: Vec<XlsxExportDiagnostic>,
    notes: GridNotes,
    stopped: bool,
    truncated: bool,
}

impl Writer {
    fn append(&mut self, part: Self) {
        if self.anchors.len() == part.first_marker {
            self.out.push_str(&part.out);
            self.anchors.extend(part.anchors);
        } else {
            let mut rest = part.out.as_str();
            for mut anchor in part.anchors {
                let (before, after) = rest
                    .split_once(anchor.marker.as_str())
                    .expect("marker in output");
                self.out.push_str(before);
                anchor.marker = self
                    .marker(self.first_marker + self.anchors.len())
                    .expect("renumbering an existing marker");
                self.out.push_str(&anchor.marker);
                self.anchors.push(anchor);
                rest = after;
            }
            self.out.push_str(rest);
        }
        debug_assert!(self.out.len() <= self.max);
        self.truncated |= part.truncated;
        for note in part.diagnostics {
            if note.anchor.is_some() || !self.diagnostics.contains(&note) {
                self.diagnostics.push(note);
            }
        }
    }

    /// Appends `text` whole, or stops the rendering if it does not fit.
    fn push(&mut self, text: &str) -> bool {
        if self.stopped || self.out.len() + text.len() > self.max {
            self.stopped = true;
            return false;
        }
        self.out.push_str(text);
        true
    }

    fn omit_grid(&mut self, line: &str) {
        if self.out.len() + line.len() <= self.max {
            self.push(line);
        } else {
            self.push(OMITTED_SHORT);
        }
    }

    fn partial(&mut self, sheet: &XlsxExportSheet) {
        self.truncated = true;
        self.lossy(
            Some(sheet.anchor.clone()),
            "Markdown shows only part of this sheet's selected range; the rest stays in the structured export.",
        );
    }

    fn note_line_breaks(&mut self) {
        self.notes.line_breaks = true;
        self.lossy(
            None,
            "Control characters in cells and line breaks in formulas are shown as spaces.",
        );
    }

    fn push_row(&mut self, line: &str, notes: GridNotes) -> bool {
        if !self.push(line) {
            return false;
        }
        if notes.formula && !self.notes.formula {
            self.notes.formula = true;
            self.lossy(
                None,
                "Formulas without a stored result are shown as the formula.",
            );
        }
        if notes.line_breaks && !self.notes.line_breaks {
            self.note_line_breaks();
        }
        if !self.notes.symbols
            && !line.is_ascii()
            && line.contains(|ch| matches!(ch, '\u{f000}'..='\u{f0ff}'))
        {
            self.notes.symbols = true;
            self.lossy(
                None,
                "Symbol characters without a known Unicode character are written as stored.",
            );
        }
        true
    }

    fn marker(&self, index: usize) -> Option<String> {
        self.block_markers
            .then(|| format!("<!-- xlsx-export:{index} -->"))
    }

    fn heading_len(&self, index: usize, sheet: &XlsxExportSheet) -> usize {
        self.marker(index).map_or(0, |m| m.len() + 1) + sheet_heading(sheet).len()
    }

    fn marked(&mut self, anchor: XlsxAnchor, body: &str) -> bool {
        self.write_marked(anchor, "", "\n", body)
    }

    fn item(&mut self, anchor: XlsxAnchor, body: &str) -> bool {
        self.write_marked(anchor, "- ", " ", body)
    }

    fn sheet_items(&mut self, sheet: &XlsxExportSheet) {
        let start = self.out.len();
        let reserve = usize::from(self.marker(self.first_marker).is_none());
        self.max -= reserve;
        render_items(self, sheet);
        self.max += reserve;
        if !self.stopped {
            self.push("\n");
        } else if reserve > 0 && self.out.len() > start {
            self.out.push('\n');
        }
    }

    fn write_marked(
        &mut self,
        anchor: XlsxAnchor,
        prefix: &str,
        separator: &str,
        body: &str,
    ) -> bool {
        let Some(marker) = self.marker(self.first_marker + self.anchors.len()) else {
            return self.push(&format!("{prefix}{body}"));
        };
        if !self.push(&format!("{prefix}{marker}{separator}{body}")) {
            return false;
        }
        self.anchors.push(XlsxMarkdownAnchor { marker, anchor });
        true
    }

    fn lossy(&mut self, anchor: Option<XlsxAnchor>, message: &str) {
        self.diagnostics.push(XlsxExportDiagnostic {
            code: XlsxExportDiagnosticCode::MarkdownLossy,
            severity: XlsxExportSeverity::Info,
            anchor,
            message: message.to_owned(),
        });
    }

    fn finish(mut self) -> XlsxMarkdownContent {
        if self.stopped {
            self.truncated = true;
            if self.out.ends_with("\n\n") && self.marker(self.first_marker).is_none() {
                self.out.pop();
            }
            self.out.push_str(STOPPED);
            self.diagnostics.push(XlsxExportDiagnostic {
                code: XlsxExportDiagnosticCode::Truncated,
                severity: XlsxExportSeverity::Warning,
                anchor: None,
                message: "Markdown reached its maxBytes limit; some content is not rendered."
                    .to_owned(),
            });
        }
        XlsxMarkdownContent {
            markdown: self.out,
            anchors: self.anchors,
            diagnostics: self.diagnostics,
            truncated: self.truncated,
        }
    }
}

fn sheet_heading(sheet: &XlsxExportSheet) -> String {
    let XlsxAnchor::Sheet { sheet: identity } = &sheet.anchor else {
        unreachable!("validated sheet anchor");
    };
    let kind = match sheet.kind {
        XlsxSheetKind::Worksheet => "",
        XlsxSheetKind::Chartsheet => " (chartsheet)",
        XlsxSheetKind::Dialogsheet => " (dialogsheet)",
        XlsxSheetKind::Macrosheet => " (macrosheet)",
        XlsxSheetKind::Other => " (unsupported sheet)",
    };
    let hidden = match sheet.visibility {
        XlsxSheetVisibility::Visible => "",
        XlsxSheetVisibility::Hidden => " (hidden)",
        XlsxSheetVisibility::VeryHidden => " (very hidden)",
        XlsxSheetVisibility::Unknown => " (visibility unknown)",
    };
    format!("## {}{kind}{hidden}\n\n", inline(&identity.name))
}

fn has_items(sheet: &XlsxExportSheet) -> bool {
    !sheet.tables.is_empty() || !sheet.hyperlinks.is_empty() || !sheet.objects.is_empty()
}

fn render_sheet(
    writer: &mut Writer,
    sheet: &XlsxExportSheet,
    window: &Window,
) -> std::result::Result<(), String> {
    let XlsxAnchor::Sheet { sheet: identity } = &sheet.anchor else {
        return Ok(());
    };
    if !writer.marked(sheet.anchor.clone(), &sheet_heading(sheet)) {
        return Ok(());
    }
    if sheet.kind == XlsxSheetKind::Worksheet {
        if sheet.selected_range.is_some() {
            render_grid(writer, sheet, identity, window)?;
        } else {
            writer.push("_No cells._\n\n");
        }
    }
    if !writer.stopped && has_items(sheet) {
        writer.sheet_items(sheet);
    }
    Ok(())
}

fn render_items(writer: &mut Writer, sheet: &XlsxExportSheet) {
    for table in &sheet.tables {
        let a1 = range_a1(&table.anchor);
        let columns = table
            .columns
            .iter()
            .map(|column| cell_text(column, inline))
            .collect::<Vec<_>>()
            .join(", ");
        let clipped = if table.clipped { ", clipped" } else { "" };
        let line = format!(
            "Table {} at {a1}{clipped}: {} header rows, {} totals rows; columns {columns}\n",
            inline(&table.name),
            table.header_rows,
            table.totals_rows,
        );
        if !writer.item(table.anchor.clone(), &line) {
            return;
        }
    }
    for link in &sheet.hyperlinks {
        let external = link.external_target.as_deref().map(|target| {
            let label = inline(link.display.as_deref().unwrap_or(target));
            match link_destination(target) {
                Some(destination) => format!("[{label}]({destination})"),
                None if label == inline(target) => format!("{label} (not linked)"),
                None => format!("{label}: {} (not linked)", inline(target)),
            }
        });
        let location = link
            .location
            .as_deref()
            .map(|location| format!("in-workbook location {}", inline(location)));
        let target = [external, location]
            .into_iter()
            .flatten()
            .collect::<Vec<_>>()
            .join("; ");
        let line = format!("Link at {}: {target}\n", range_a1(&link.anchor));
        if !writer.item(link.anchor.clone(), &line) {
            return;
        }
    }
    for object in &sheet.objects {
        let kind = match object.kind {
            XlsxObjectKind::Chart => "Chart",
            XlsxObjectKind::Picture => "Picture",
            XlsxObjectKind::Shape => "Shape",
            XlsxObjectKind::Group => "Group",
            XlsxObjectKind::Connector => "Connector",
            XlsxObjectKind::Diagram => "Diagram",
            XlsxObjectKind::GraphicFrame => "Graphic frame",
            XlsxObjectKind::ContentPart => "Ink",
            XlsxObjectKind::Unknown => "Drawing object",
        };
        let name = object
            .name
            .as_deref()
            .map(|name| format!(" {}", inline(name)))
            .unwrap_or_default();
        let position = object
            .anchor
            .as_ref()
            .map(|anchor| format!(" at {}", range_a1(anchor)))
            .unwrap_or_else(|| " (position unknown)".to_owned());
        let alt = object
            .alt_text
            .as_deref()
            .map(|alt| format!("; alt text: {}", inline(alt)))
            .unwrap_or_default();
        let hidden = if object.hidden { " (hidden)" } else { "" };
        let line = format!("{kind}{name}{position}{hidden}{alt}\n");
        let anchor = match (&object.anchor, &object.source) {
            (Some(anchor), _) => anchor.clone(),
            (None, Some(source)) => XlsxAnchor::SourcePart {
                part: source.part.clone(),
                part_sha256: source.part_sha256.clone(),
                path: source.path.clone(),
            },
            (None, None) => sheet.anchor.clone(),
        };
        if !writer.item(anchor, &line) {
            return;
        }
    }
}

fn render_grid(
    writer: &mut Writer,
    sheet: &XlsxExportSheet,
    identity: &XlsxSheetIdentity,
    window: &Window,
) -> std::result::Result<(), String> {
    if sheet.truncated && sheet.cells.is_empty() {
        writer.push("_Export stopped before this sheet's cells._\n\n");
        return Ok(());
    }
    let rows = &window.rows().collect::<Vec<_>>();
    let columns = &window.columns().collect::<Vec<_>>();
    let (Some(&first_col), Some(&last_col)) = (columns.first(), columns.last()) else {
        writer.push("_Every column of the selected range is hidden and excluded._\n\n");
        return Ok(());
    };
    if window.omitted {
        writer.truncated = true;
        writer.lossy(
            Some(sheet.anchor.clone()),
            "The Markdown cell limit was reached before this sheet; its grid is omitted.",
        );
        writer.omit_grid(OMITTED);
        return Ok(());
    }
    let (Some(&first_row), Some(&last_row)) = (rows.first(), rows.last()) else {
        writer.push("_No rows of this sheet are covered._\n\n");
        return Ok(());
    };
    let window = CellRange::new(
        CellRef::new(first_row, first_col),
        CellRef::new(last_row, last_col),
    );
    let mut values = BTreeMap::new();
    for cell in &sheet.cells {
        let Some(at) = cell_ref(&cell.anchor) else {
            continue;
        };
        if at.row > last_row {
            break;
        }
        if rows.binary_search(&at.row).is_ok() && columns.binary_search(&at.col).is_ok() {
            values.insert((at.row, at.col), cell);
        }
    }
    let spans = sheet
        .merges
        .iter()
        .filter_map(|merge| span(canonical_range(&range_a1(&merge.anchor))?, rows, columns))
        .collect::<Vec<_>>();
    let anchor = XlsxAnchor::Range {
        sheet: identity.clone(),
        a1: window_a1(window),
    };
    let mut covering = BTreeMap::new();
    for (index, span) in spans.iter().enumerate() {
        for row in span.rows.clone() {
            for col in span.columns.clone() {
                if covering.insert((row, col), index).is_some() {
                    return Err(format!("merges on sheet {} overlap", identity.index));
                }
            }
        }
    }
    let start = writer.out.len();
    let anchors = writer.anchors.len();
    let close = if spans.is_empty() {
        "\n"
    } else {
        "</tbody>\n</table>\n\n"
    };
    let max = writer.max;
    writer.max = max.saturating_sub(close.len());
    let shown = if spans.is_empty() {
        pipe_table(writer, anchor, rows, columns, &values)
    } else {
        html_table(
            writer, sheet, anchor, rows, columns, &values, &spans, &covering,
        )
    };
    writer.max = max;
    if shown == 0 {
        writer.out.truncate(start);
        writer.anchors.truncate(anchors);
        writer.stopped = false;
        writer.omit_grid(OMITTED_BYTES);
        writer.stopped = true;
    } else {
        writer.out.push_str(close);
        if shown < rows.len()
            && let Some(grid) = writer.anchors.get_mut(anchors)
            && let XlsxAnchor::Range { a1, .. } = &mut grid.anchor
        {
            let end = CellRef::new(rows[shown - 1], last_col);
            *a1 = window_a1(CellRange::new(window.start, end));
        }
    }
    Ok(())
}

/// A merge as the grid shows it: the range, the rendered row and column index spans it
/// covers, and whether the grid cuts part of it off.
struct MergeSpan {
    range: CellRange,
    rows: std::ops::Range<usize>,
    columns: std::ops::Range<usize>,
}

impl MergeSpan {
    fn clipped(&self, rows: &[u32], columns: &[u32]) -> bool {
        let top_left = (rows[self.rows.start], columns[self.columns.start]);
        top_left != (self.range.start.row, self.range.start.col)
            || self.rows.len() != (self.range.end.row - self.range.start.row + 1) as usize
            || self.columns.len() != (self.range.end.col - self.range.start.col + 1) as usize
    }
}

fn span(range: CellRange, rows: &[u32], columns: &[u32]) -> Option<MergeSpan> {
    let within = |axis: &[u32], start: u32, end: u32| {
        axis.partition_point(|&index| index < start)..axis.partition_point(|&index| index <= end)
    };
    let rows = within(rows, range.start.row, range.end.row);
    let columns = within(columns, range.start.col, range.end.col);
    (!rows.is_empty() && !columns.is_empty()).then_some(MergeSpan {
        range,
        rows,
        columns,
    })
}

/// The formula of a cell without a result. Blank text and `false` are results unless the
/// export calls them missing.
fn formula_to_show(cell: &XlsxExportCell) -> Option<&str> {
    let missing = cell.formula_result == Some(XlsxFormulaResult::Missing);
    let no_result = match &cell.value {
        XlsxExportValue::Empty => true,
        XlsxExportValue::Text { value } => missing && value.is_empty(),
        XlsxExportValue::Bool { value } => missing && !value,
        _ => false,
    };
    cell.formula
        .as_deref()
        .filter(|formula| no_result && !formula.trim().is_empty())
}

#[derive(Default)]
struct GridNotes {
    formula: bool,
    line_breaks: bool,
    symbols: bool,
}

impl GridNotes {
    fn formula_text<'a>(&mut self, cell: &'a XlsxExportCell) -> Option<&'a str> {
        let formula = formula_to_show(cell)?;
        self.formula = true;
        self.line_breaks |= formula.chars().any(breaks_line);
        Some(formula)
    }

    fn pipe_cell(&mut self, cell: &XlsxExportCell) -> String {
        match self.formula_text(cell) {
            Some(text) => pipe_formula(text),
            None => cell_text(&cell.display_text, inline),
        }
    }

    fn html_cell(&mut self, cell: &XlsxExportCell) -> String {
        match self.formula_text(cell) {
            Some(text) => format!("<code>={}</code>", html(text)),
            None => cell_text(&cell.display_text, html),
        }
    }
}

/// The lines of a cell without breaks at its end, which show nothing.
fn cell_lines(text: &str) -> std::str::Lines<'_> {
    text.trim_end_matches(['\r', '\n']).lines()
}

/// The text of a cell on one line, its line breaks as `<br>`.
fn cell_text(text: &str, escape: fn(&str) -> String) -> String {
    let lines: Vec<_> = cell_lines(text).map(escape).collect();
    lines.join("<br>")
}

fn pipe_formula(text: &str) -> String {
    if text.contains('`') || text.contains("<!--") || text.contains(r"\|") {
        return format!("<code>={}</code>", inline(text));
    }
    let mut body = String::with_capacity(text.len() + 3);
    body.push_str("`=");
    for c in text.chars() {
        match c {
            '|' => body.push_str(r"\|"),
            c if breaks_line(c) => body.push(' '),
            c => body.push(c),
        }
    }
    body.push('`');
    body
}

fn pipe_table(
    writer: &mut Writer,
    anchor: XlsxAnchor,
    rows: &[u32],
    columns: &[u32],
    values: &BTreeMap<(u32, u32), &XlsxExportCell>,
) -> usize {
    let mut header = String::from("|  |");
    let mut rule = String::from("| ---: |");
    for &col in columns {
        if writer.out.len() + header.len() + rule.len() > writer.max {
            return 0;
        }
        header.push_str(&format!(" {} |", col_to_letters(col)));
        rule.push_str(" --- |");
    }
    if !writer.marked(anchor, &format!("{header}\n{rule}\n")) {
        return 0;
    }
    for (index, &row) in rows.iter().enumerate() {
        let mut line = format!("| {} |", row + 1);
        let mut notes = GridNotes::default();
        for &col in columns {
            if writer.out.len() + line.len() > writer.max {
                break;
            }
            let text = values
                .get(&(row, col))
                .map(|cell| notes.pipe_cell(cell))
                .unwrap_or_default();
            line.push_str(&format!(" {text} |"));
        }
        line.push('\n');
        if !writer.push_row(&line, notes) {
            return index;
        }
    }
    rows.len()
}

#[allow(clippy::too_many_arguments)]
fn html_table(
    writer: &mut Writer,
    sheet: &XlsxExportSheet,
    anchor: XlsxAnchor,
    rows: &[u32],
    columns: &[u32],
    values: &BTreeMap<(u32, u32), &XlsxExportCell>,
    spans: &[MergeSpan],
    covering: &BTreeMap<(usize, usize), usize>,
) -> usize {
    let mut header = String::from("<table>\n<thead><tr><th></th>");
    for &col in columns {
        if writer.out.len() + header.len() > writer.max {
            return 0;
        }
        header.push_str(&format!("<th>{}</th>", col_to_letters(col)));
    }
    header.push_str("</tr></thead>\n<tbody>\n");
    if !writer.marked(anchor, &header) {
        return 0;
    }
    let mut shown = 0;
    let mut rowspans = Vec::new();
    let (mut suppressed, mut clipped) = (false, false);
    for (row_index, &row) in rows.iter().enumerate() {
        let mut line = format!("<tr><th>{}</th>", row + 1);
        let mut notes = GridNotes::default();
        let mut row_suppressed = false;
        let mut row_clipped = false;
        for (col_index, &col) in columns.iter().enumerate() {
            if writer.out.len() + line.len() > writer.max {
                break;
            }
            let value = values.get(&(row, col));
            let Some(&merge) = covering.get(&(row_index, col_index)) else {
                let text = value.map(|cell| notes.html_cell(cell)).unwrap_or_default();
                line.push_str(&format!("<td>{text}</td>"));
                continue;
            };
            let span = &spans[merge];
            let origin = CellRef::new(span.range.start.row, span.range.start.col);
            let at_origin = (row, col) == (origin.row, origin.col);
            if !at_origin {
                row_suppressed |= value.is_some_and(|cell| {
                    !cell.display_text.is_empty() || formula_to_show(cell).is_some()
                });
            }
            if (row_index, col_index) != (span.rows.start, span.columns.start) {
                continue;
            }
            let text = if at_origin {
                value.map(|cell| notes.html_cell(cell)).unwrap_or_default()
            } else {
                format!("[merged from {}]", origin.to_a1())
            };
            row_clipped |= span.clipped(rows, columns);
            if span.rows.len() > 1 {
                let offset = writer.out.len() + line.len() + "<td rowspan=\"".len();
                rowspans.push((offset, span));
            }
            line.push_str(&format!(
                "<td rowspan=\"{}\" colspan=\"{}\" data-merge=\"{}\">{text}</td>",
                span.rows.len(),
                span.columns.len(),
                html(&window_a1(span.range))
            ));
        }
        line.push_str("</tr>\n");
        if !writer.push_row(&line, notes) {
            break;
        }
        suppressed |= row_suppressed;
        clipped |= row_clipped;
        shown += 1;
    }
    rowspans.retain(|(_, span)| span.rows.start < shown && shown < span.rows.end);
    if let Some(&(first, _)) = rowspans.first() {
        clipped = true;
        let tail = writer.out.split_off(first);
        let mut from = 0;
        for (offset, span) in rowspans {
            let at = offset - first;
            writer.out.push_str(&tail[from..at]);
            writer.out.push_str(&(shown - span.rows.start).to_string());
            from = at + span.rows.len().to_string().len();
        }
        writer.out.push_str(&tail[from..]);
    }
    if suppressed {
        writer.lossy(
            Some(sheet.anchor.clone()),
            "Values stored in cells a merge covers are not shown in Markdown; the structured export keeps them.",
        );
    }
    if clipped {
        writer.lossy(
            Some(sheet.anchor.clone()),
            "Some merged ranges extend past the rendered grid; each shows only its rendered part, and data-merge names the full range.",
        );
    }
    shown
}

/// The spans that hold the first `limit` positions, how many there are, and whether more follow.
fn first_positions(
    spans: impl Iterator<Item = Range<u32>>,
    limit: usize,
) -> (Vec<Range<u32>>, usize, bool) {
    let (mut kept, mut count) = (Vec::new(), 0);
    for span in spans {
        count += span.len();
        kept.push(span);
        if count > limit {
            return (kept, limit, true);
        }
    }
    (kept, count, false)
}

/// Visible runs between inclusive hidden spans.
fn axis(
    start: u32,
    end: u32,
    hidden: Option<impl Iterator<Item = (u32, u32)>>,
) -> impl Iterator<Item = Range<u32>> {
    let end = end.saturating_add(1);
    let mut next = start;
    hidden
        .into_iter()
        .flatten()
        .chain([(end, end)])
        .filter_map(move |(first, last)| {
            let run = next..first.min(end);
            next = next.max(last.saturating_add(1));
            (!run.is_empty()).then_some(run)
        })
}

fn spans(text: &[String], parse: fn(&str) -> Option<(u32, u32)>) -> Vec<(u32, u32)> {
    let mut spans = text
        .iter()
        .filter_map(|span| parse(span))
        .collect::<Vec<_>>();
    spans.sort_unstable();
    spans
}

fn parse_row_span(text: &str) -> Option<(u32, u32)> {
    let (start, end) = text.split_once(':')?;
    let parse = |value: &str| {
        let row = value.parse::<u32>().ok()?;
        (value == row.to_string() && (1..=MAX_ROWS).contains(&row)).then(|| row - 1)
    };
    let (start, end) = (parse(start)?, parse(end)?);
    (start <= end).then_some((start, end))
}

fn parse_column_span(text: &str) -> Option<(u32, u32)> {
    let (start, end) = text.split_once(':')?;
    let parse = |value: &str| {
        let col = CellRef::parse_a1(&format!("{value}1")).ok()?.col;
        (col_to_letters(col) == value).then_some(col)
    };
    let (start, end) = (parse(start)?, parse(end)?);
    (start <= end).then_some((start, end))
}

fn cell_ref(anchor: &XlsxAnchor) -> Option<CellRef> {
    match anchor {
        XlsxAnchor::Cell { a1, .. } => CellRef::parse_a1(a1).ok(),
        _ => None,
    }
}

fn range_a1(anchor: &XlsxAnchor) -> String {
    match anchor {
        XlsxAnchor::Cell { a1, .. } | XlsxAnchor::Range { a1, .. } => a1.clone(),
        _ => String::new(),
    }
}

fn window_a1(range: CellRange) -> String {
    CellRange::new(
        CellRef::new(range.start.row, range.start.col),
        CellRef::new(range.end.row, range.end.col),
    )
    .to_a1()
}

/// Whether `c` could end a line for some renderer: controls, NEL and the Unicode line and
/// paragraph separators.
fn breaks_line(c: char) -> bool {
    c.is_control() || matches!(c, '\u{2028}' | '\u{2029}')
}

/// Escapes text for single-line Markdown inline content, pipe-table cells included:
/// entities for what HTML would read, backslashes for Markdown punctuation, and a space
/// for anything that could end the line.
fn inline(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '\\' | '`' | '*' | '_' | '[' | ']' | '|' | '~' | '!' | '$' | '#' | '{' | '}' | '('
            | ')' => {
                out.push('\\');
                out.push(c);
            }
            c if breaks_line(c) => out.push(' '),
            c => out.push(c),
        }
    }
    out
}

/// Escapes text for an HTML element or attribute value on one line.
fn html(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#39;"),
            c if breaks_line(c) => out.push(' '),
            c => out.push(c),
        }
    }
    out
}

/// A Markdown link destination for `target`, or `None` unless its effective scheme is
/// `http`, `https` or `mailto` once entities, percent-escapes and whitespace or control
/// characters a browser would drop are taken into account. Characters that could end the
/// destination are percent-encoded and `&` is written as `&amp;`, so entity decoding cannot
/// rebuild a scheme while query strings keep their meaning.
fn link_destination(target: &str) -> Option<String> {
    let effective = decode_entities(target)
        .chars()
        .filter(|c| !c.is_ascii_whitespace() && !c.is_control())
        .collect::<String>();
    let (scheme, _) = effective.split_once(':')?;
    let scheme = percent_decode(scheme)?.to_ascii_lowercase();
    if !matches!(scheme.as_str(), "http" | "https" | "mailto") {
        return None;
    }
    let mut out = String::with_capacity(target.len());
    for c in target.trim().chars() {
        match c {
            '&' => out.push_str("&amp;"),
            ' ' | '(' | ')' | '<' | '>' | '\\' | '"' | '\'' | '`' | '[' | ']' => {
                out.push_str(&format!("%{:02X}", c as u32));
            }
            c if c.is_control() || matches!(c, '\u{2028}' | '\u{2029}') => {
                let mut bytes = [0; 4];
                for byte in c.encode_utf8(&mut bytes).bytes() {
                    out.push_str(&format!("%{byte:02X}"));
                }
            }
            c => out.push(c),
        }
    }
    Some(out)
}

/// `text` with the HTML character references that can spell a scheme decoded, terminated
/// or not: numeric ones and the named ones for ASCII punctuation and whitespace. Other
/// names stay literal, so their `&` keeps any scheme they sit in from matching.
fn decode_entities(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find('&') {
        out.push_str(&rest[..at]);
        rest = &rest[at + 1..];
        if let Some(number) = rest.strip_prefix('#') {
            let (digits, radix, skip) = match number.strip_prefix(['x', 'X']) {
                Some(hex) => (hex, 16, 2),
                None => (number, 10, 1),
            };
            let len = digits
                .find(|c: char| !c.is_digit(radix))
                .unwrap_or(digits.len());
            if len == 0 {
                out.push('&');
                continue;
            }
            let code = u32::from_str_radix(&digits[..len], radix).ok();
            out.push(code.and_then(char::from_u32).unwrap_or('\u{FFFD}'));
            rest = &rest[skip + len..];
            rest = rest.strip_prefix(';').unwrap_or(rest);
            continue;
        }
        let len = rest
            .find(|c: char| !c.is_ascii_alphanumeric())
            .unwrap_or(rest.len());
        let decoded = match &rest[..len] {
            "amp" => '&',
            "lt" => '<',
            "gt" => '>',
            "quot" => '"',
            "apos" => '\'',
            "colon" => ':',
            "Tab" => '\t',
            "NewLine" => '\n',
            "sol" => '/',
            "period" => '.',
            "plus" => '+',
            "percnt" => '%',
            "hyphen" | "dash" => '-',
            "nbsp" => '\u{A0}',
            _ => {
                out.push('&');
                continue;
            }
        };
        out.push(decoded);
        rest = &rest[len..];
        rest = rest.strip_prefix(';').unwrap_or(rest);
    }
    out.push_str(rest);
    out
}

/// `text` with `%XX` escapes decoded; `None` when they do not form UTF-8.
fn percent_decode(text: &str) -> Option<String> {
    let bytes = text.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while index < bytes.len() {
        let hex = bytes
            .get(index + 1..index + 3)
            .and_then(|pair| std::str::from_utf8(pair).ok())
            .and_then(|pair| u8::from_str_radix(pair, 16).ok());
        match (bytes[index], hex) {
            (b'%', Some(byte)) => {
                out.push(byte);
                index += 3;
            }
            (byte, _) => {
                out.push(byte);
                index += 1;
            }
        }
    }
    String::from_utf8(out).ok()
}

/// A1 in the canonical form exports write.
fn canonical_range(a1: &str) -> Option<CellRange> {
    let range = CellRange::parse_a1(a1).ok()?;
    (window_a1(range) == a1).then_some(range)
}

/// A cell anchor on `sheet` in canonical A1.
fn cell_on(anchor: &XlsxAnchor, sheet: &XlsxSheetIdentity) -> Option<CellRef> {
    let XlsxAnchor::Cell { sheet: on, a1 } = anchor else {
        return None;
    };
    let at = CellRef::parse_a1(a1).ok()?;
    let at = CellRef::new(at.row, at.col);
    (on == sheet && at.to_a1() == *a1).then_some(at)
}

/// A range anchor on `sheet` in canonical A1.
fn range_on(anchor: &XlsxAnchor, sheet: &XlsxSheetIdentity) -> Option<CellRange> {
    let XlsxAnchor::Range { sheet: on, a1 } = anchor else {
        return None;
    };
    (on == sheet).then(|| canonical_range(a1)).flatten()
}

/// Checks the contract the renderer relies on, so content from elsewhere is refused
/// rather than misrendered.
fn validate(content: &XlsxStructuredContent) -> std::result::Result<(), String> {
    let mut previous: Option<u32> = None;
    for sheet in &content.sheets {
        let XlsxAnchor::Sheet { sheet: identity } = &sheet.anchor else {
            return Err(format!("sheet {} has no sheet anchor", sheet.id));
        };
        let at = identity.index;
        if previous.is_some_and(|index| index >= at) {
            return Err("sheets must be in increasing index order".to_owned());
        }
        previous = Some(at);
        if identity.name.is_empty() {
            return Err(format!("sheet {at} has no name"));
        }
        if sheet.truncated && !content.truncated {
            return Err(format!("sheet {at} is truncated but the content is not"));
        }
        let selected = match &sheet.selected_range {
            Some(a1) => Some(
                canonical_range(a1)
                    .ok_or_else(|| format!("sheet {at} has an invalid selectedRange"))?,
            ),
            None => None,
        };
        if sheet
            .used_range
            .as_deref()
            .is_some_and(|a1| canonical_range(a1).is_none())
        {
            return Err(format!("sheet {at} has an invalid usedRange"));
        }
        if sheet
            .hidden_rows
            .iter()
            .any(|span| parse_row_span(span).is_none())
            || sheet
                .hidden_columns
                .iter()
                .any(|span| parse_column_span(span).is_none())
        {
            return Err(format!("sheet {at} has an invalid hidden span"));
        }
        let ranges = sheet
            .merges
            .iter()
            .map(|merge| &merge.anchor)
            .chain(sheet.tables.iter().map(|table| &table.anchor))
            .chain(sheet.hyperlinks.iter().map(|link| &link.anchor));
        for anchor in ranges {
            if range_on(anchor, identity).is_none() {
                return Err(format!("sheet {at} has a range record anchored elsewhere"));
            }
        }
        for object in &sheet.objects {
            let placed = object.anchor.as_ref().is_none_or(|anchor| {
                range_on(anchor, identity).is_some() || cell_on(anchor, identity).is_some()
            });
            if !placed {
                return Err(format!("object {} is not anchored on its sheet", object.id));
            }
        }
        let mut last: Option<(u32, u32)> = None;
        for cell in &sheet.cells {
            let Some(position) = cell_on(&cell.anchor, identity) else {
                return Err(format!("cell {} has no cell anchor on its sheet", cell.id));
            };
            if last.is_some_and(|last| last >= (position.row, position.col)) {
                return Err(format!("cells of sheet {at} are not in row-major order"));
            }
            if !selected.is_some_and(|range| range.contains(position)) {
                return Err(format!("cell {} lies outside the selected range", cell.id));
            }
            if cell
                .merge
                .as_ref()
                .is_some_and(|merge| canonical_range(&merge.range).is_none())
            {
                return Err(format!("cell {} has an invalid merge range", cell.id));
            }
            last = Some((position.row, position.col));
        }
    }
    for defined in &content.defined_names {
        if !matches!(defined.anchor, XlsxAnchor::DefinedName { .. }) {
            return Err(format!(
                "defined name {} has no defined-name anchor",
                defined.id
            ));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn share(sizes: &[(usize, u32)], cells: usize) -> Vec<usize> {
        let mut windows: Vec<_> = sizes
            .iter()
            .map(|&(row_count, width)| Window {
                row_count,
                width: width as usize,
                ..Window::default()
            })
            .collect();
        let mut limits = limits(&Default::default(), None).unwrap();
        limits.cells = cells;
        share_positions(&mut windows, &limits);
        windows.iter().map(|w| w.row_count).collect()
    }

    #[test]
    fn smallest_grids_first() {
        let sizes = [(4, 1), (1, 1), (3, 1)];
        assert_eq!(share(&sizes, 8), [4, 1, 3]);
        assert_eq!(share(&sizes, 10), [4, 1, 3]);
        assert_eq!(share(&[(100, 1), (1, 1), (2, 1)], 12), [9, 1, 2]);
        assert_eq!(share(&[(80, 1), (2, 1), (90, 1)], 13), [5, 2, 6]);
        assert_eq!(share(&[(0, 0), (8, 1), (0, 1), (4, 1)], 5), [0, 3, 0, 2]);
        assert!(share(&[], 3).is_empty());
    }

    #[test]
    fn whole_rows_in_workbook_order_for_equal_needs() {
        assert_eq!(share(&[(2, 1); 4], 2), [1, 1, 0, 0]);
        assert_eq!(share(&[(5, 2); 2], 10), [2, 3]);
        assert_eq!(share(&[(8, 1), (1, 5)], 6), [1, 1]);
        assert_eq!(share(&[(1, 5), (8, 1)], 4), [0, 4]);
    }

    #[test]
    fn row_count_matches_visible_rows() {
        let included = XlsxExportIncluded {
            hidden_sheets: false,
            hidden_rows: false,
            hidden_columns: false,
            defined_names: true,
            hidden_names: false,
        };
        let hidden = [(0, 2), (4, 5), (5, 7), (10, 10), (13, 20)];
        let mut limits = limits(&Default::default(), None).unwrap();
        for max in 1..=6 {
            limits.rows = max;
            let window = Window::new(
                CellRange::parse_a1("A3:B15").unwrap(),
                hidden.into_iter(),
                std::iter::empty(),
                included,
                &limits,
            );
            let rows: Vec<_> = window.rows().collect();
            assert_eq!(rows, [3, 8, 9, 11, 12][..max.min(5)]);
            assert_eq!(window.row_count, rows.len());
            assert_eq!(window.clipped, max < 5);
        }
    }
}
