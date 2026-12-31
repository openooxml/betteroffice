use unicode_segmentation::UnicodeSegmentation;

use super::*;

/// Continuation boundaries relative to the label's anchor, by the index of its command, ascending.
pub type Cuts = Vec<(usize, [f32; 2])>;

#[derive(Default)]
pub struct Band<'a> {
    pub continuations: Vec<&'a Spill>,
    /// In the order of rows, then columns.
    pub edges: Vec<(CellRef, [f32; 2])>,
    pub cuts: Cuts,
}

impl Band<'_> {
    pub(super) fn record(&mut self, at: CellRef, index: usize) {
        let found = self
            .edges
            .binary_search_by_key(&(at.row, at.col), |(at, _)| (at.row, at.col));
        if let Ok(found) = found {
            self.cuts.push((index, self.edges[found].1));
        }
    }
}

pub struct Spill {
    pub at: CellRef,
    pub first: u32,
    pub last: u32,
    command: DrawCmd,
}

impl Spill {
    pub fn boundary(&self, geom: &GridGeometry, col: u32) -> f32 {
        let DrawCmd::Text { x, .. } = &self.command else {
            unreachable!()
        };
        geom.col_x(col) - geom.col_x(self.at.col) - x
    }

    pub(super) fn in_viewport(&self, geom: &GridGeometry, viewport: &Viewport) -> Option<DrawCmd> {
        let left = (geom.col_x(self.first) - viewport.x).max(0.0);
        let right = (geom.col_x(self.last + 1) - viewport.x).min(viewport.width);
        if left >= right {
            return None;
        }
        let mut command = self.command.clone();
        if let DrawCmd::Text {
            x,
            y,
            clip,
            number_format,
            ..
        } = &mut command
        {
            let dx = geom.col_x(self.at.col) - viewport.x;
            let dy = geom.row_y(self.at.row) - viewport.y;
            *x += dx;
            *y += dy;
            if let Some(layout) = number_format {
                layout.left += dx;
            }
            clip.x = left;
            clip.w = right - left;
            clip.y = dy;
        }
        Some(command)
    }
}

/// Beyond the free columns only the fact of overflow matters.
pub fn bounded_width(text: &str, limit: f32, size: f32, measure: impl Fn(&str) -> f32) -> f32 {
    if text.len() <= 64 || limit >= text.len() as f32 * size * 4.0 {
        return measure(text);
    }
    let mut clusters = text.grapheme_indices(true);
    let mut step = 32;
    while let Some((start, cluster)) = clusters.nth(step - 1) {
        let end = start + cluster.len();
        let width = measure(&text[..end]);
        if end == text.len() || width >= limit + 4.0 * size {
            return width;
        }
        step *= 2;
    }
    measure(text)
}

type PieceKey = (Range<usize>, Option<Arc<str>>, u32, bool, bool);
type LayoutKey = (u32, u32, Vec<(usize, u8, char)>);

#[derive(Hash, Eq, PartialEq)]
struct MeasureKey {
    text: usize,
    family: Option<Arc<str>>,
    bold: bool,
    italic: bool,
    size: u32,
    align: u8,
    anchor: u32,
    cell_width: u32,
    width: u32,
    pieces: Vec<PieceKey>,
    layout: Option<LayoutKey>,
}

#[derive(Default)]
struct Measurements {
    texts: HashMap<Arc<str>, usize>,
    widths: HashMap<MeasureKey, (f32, f32)>,
}

impl Measurements {
    fn bounds<E>(
        &mut self,
        command: &mut DrawCmd,
        left: f32,
        right: f32,
        measure: &mut impl FnMut(&DrawCmd, f32) -> Result<(f32, f32), E>,
    ) -> Result<(f32, f32), E> {
        let pieces = run_pieces(command).unwrap_or_default();
        let DrawCmd::Text {
            text,
            x,
            align,
            clip,
            font_family,
            font_size,
            bold,
            italic,
            number_format,
            ..
        } = command
        else {
            unreachable!()
        };
        let id = match self.texts.get_key_value(text.as_ref()) {
            Some((shared, &id)) => {
                *text = Arc::clone(shared);
                id
            }
            None => {
                let id = self.texts.len();
                self.texts.insert(Arc::clone(text), id);
                id
            }
        };
        let mut width = match *align {
            Align::Left => right - *x,
            Align::Right => *x - left,
            Align::Center => 2.0 * (*x - left).max(right - *x),
        };
        if let Some(layout) = number_format {
            width = 2.0 * (right - left + layout.width + layout.left.abs());
        }
        let key = MeasureKey {
            text: id,
            family: font_family.clone(),
            bold: *bold,
            italic: *italic,
            size: font_size.to_bits(),
            align: *align as u8,
            anchor: x.to_bits(),
            cell_width: clip.w.to_bits(),
            width: width.to_bits(),
            pieces: pieces
                .into_iter()
                .map(|p| {
                    (
                        p.range,
                        p.font_family,
                        p.font_size.to_bits(),
                        p.bold,
                        p.italic,
                    )
                })
                .collect(),
            layout: number_format.as_ref().map(|layout| {
                let parts = layout
                    .parts
                    .iter()
                    .map(|p| (p.offset, p.kind as u8, p.character))
                    .collect();
                (layout.left.to_bits(), layout.width.to_bits(), parts)
            }),
        };
        match self.widths.entry(key) {
            hashbrown::hash_map::Entry::Occupied(entry) => Ok(*entry.get()),
            hashbrown::hash_map::Entry::Vacant(entry) => {
                Ok(*entry.insert(measure(command, width)?))
            }
        }
    }
}

#[allow(clippy::too_many_arguments)]
pub fn collect<E>(
    wb: &Workbook,
    id: SheetId,
    geom: &GridGeometry,
    metrics: &PrintMetrics,
    ranges: Option<&xlsx_parse::SheetPrintRanges>,
    title_cols: Option<(u32, u32)>,
    text_runs: Option<&CellTextRuns<'_>>,
    mut format: impl FnMut(CellRef) -> Option<Arc<DifferentialFormat>>,
    mut measure: impl FnMut(&DrawCmd, f32) -> Result<(f32, f32), E>,
) -> Result<Vec<Spill>, E> {
    let mut spills = Vec::new();
    if ranges.is_some_and(|r| r.print_area.is_empty()) {
        return Ok(spills);
    }
    let Some(sheet) = wb.sheet(id) else {
        return Ok(spills);
    };
    let conventions = FormatConventions::default();
    let labels = CellLabels::new(wb, &conventions, Some(metrics));
    let mut fx = FrameStyles::new(&wb.styles, sheet, &wb.tables, id, &conventions);
    let links = HyperlinkIndex::new(&sheet.hyperlinks);
    let merges = MergeIndex::new(&sheet.merges, 0..=MAX_ROWS - 1);
    let mut measurements = Measurements::default();
    let mut labels_by_row = BTreeMap::<u32, Vec<u32>>::new();
    for link in &sheet.hyperlinks {
        let at = link.range.start;
        if draws_hyperlink_label(&links, at) && !sheet.col_hidden(at.col) {
            labels_by_row.entry(at.row).or_default().push(at.col);
        }
    }
    let mut blocked = Vec::new();
    let mut current = None;
    let all = CellRange::new(CellRef::new(0, 0), CellRef::new(MAX_ROWS - 1, MAX_COLS - 1));
    let cells: Box<dyn Iterator<Item = _> + '_> = match ranges {
        None => Box::new(sheet.iter_cells().map(move |entry| (all, entry))),
        Some(ranges) => Box::new(ranges.print_area.iter().flat_map(move |&area| {
            let titles = ranges.title_rows.and_then(|(first, last)| {
                (first < area.start.row).then(|| {
                    CellRange::new(
                        CellRef::new(first, area.start.col),
                        CellRef::new(last.min(area.start.row - 1), area.end.col),
                    )
                })
            });
            titles
                .into_iter()
                .chain([area])
                .flat_map(move |rect| sheet.cells_in_range(rect).map(move |entry| (rect, entry)))
        })),
    };
    for (area, (at, cell)) in cells {
        if !matches!(cell.value, CellValue::Text { .. })
            || title_cols.is_some_and(|(first, last)| (first..=last).contains(&at.col))
            || sheet.row_hidden(at.row)
            || sheet.col_hidden(at.col)
            || merges.covering(at).is_some()
        {
            continue;
        }
        let xf = Arc::clone(fx.xf_at(at));
        if xf.wrap_or_shrink || resolve_text_rotation(xf.text_rotation) != (None, false) {
            continue;
        }
        let x = geom.col_x(at.col);
        let w = geom.col_x(at.col + 1) - x;
        let h = geom.row_y(at.row + 1) - geom.row_y(at.row);
        if w <= 0.0 || h <= 0.0 {
            continue;
        }
        let align = resolve_align(xf.h, &cell.value);
        let columns = area.start.col..area.end.col + 1;
        if (align == Align::Left || at.col == columns.start)
            && (align == Align::Right || at.col + 1 == columns.end)
        {
            continue;
        }
        let key = (at.row, columns.start, columns.end);
        if current != Some(key) {
            current = Some(key);
            blocked.clear();
            for (other, value) in sheet.iter_cells_in_rect(at.row..at.row + 1, columns.clone()) {
                if !sheet.col_hidden(other.col)
                    && renders_output(
                        &value.value,
                        &fx.xf(value.style).format_code,
                        wb.date_system,
                        None,
                    )
                {
                    blocked.push(other.col);
                }
            }
            if let Some(cols) = labels_by_row.get(&at.row) {
                blocked.extend_from_slice(cols);
            }
            let mut add_merge = |first, last| {
                let left = geom.col_x(first);
                let right = geom.col_x(last + 1);
                if left < right {
                    blocked.extend([geom.col_at_x(left), geom.col_at_x(right.next_down())]);
                }
            };
            if let Some(row) = merges.rows.get(&at.row) {
                for &(_, first, last, _) in &merges.entries[row.start as usize..row.end as usize] {
                    add_merge(first, last);
                }
            }
            for &index in &merges.scanned {
                let merge = sheet.merges[index as usize];
                if (merge.start.row..=merge.end.row).contains(&at.row) {
                    add_merge(merge.start.col, merge.end.col);
                }
            }
            blocked.sort_unstable();
        }
        let before = blocked.partition_point(|&col| col < at.col);
        let past = blocked.partition_point(|&col| col <= at.col);
        let left = if align == Align::Left {
            x
        } else {
            let first = blocked[..before]
                .last()
                .map_or(columns.start, |&col| columns.start.max(col + 1));
            geom.col_x(first)
        };
        let right = if align == Align::Right {
            x + w
        } else {
            let past = blocked
                .get(past)
                .map_or(columns.end, |&col| columns.end.min(col));
            geom.col_x(past)
        };
        if left >= x && right <= x + w {
            continue;
        }
        let bx = CellBox {
            x: 0.0,
            y: 0.0,
            w,
            h,
            whole_h: h,
            clip: Rect {
                x: 0.0,
                y: 0.0,
                w,
                h,
            },
        };
        let Some(mut command) = labels.command(
            at,
            cell,
            &xf,
            || Some(bx),
            links.at(at),
            format(at).as_deref(),
            text_runs,
            None,
        ) else {
            continue;
        };
        let (start, end) = measurements.bounds(&mut command, left - x, right - x, &mut measure)?;
        if start >= 0.0 && end <= w {
            continue;
        }
        let first = geom.col_at_x((x + start).max(left).min(x));
        let last = geom.col_at_x((x + end).min(right).max(x + w).next_down());
        if first != last {
            spills.push(Spill {
                at,
                first,
                last,
                command,
            });
        }
    }
    if ranges.is_some_and(|ranges| ranges.print_area.len() > 1) {
        spills.sort_unstable_by_key(|s| (s.at.row, s.at.col));
        spills.dedup_by(|a, b| {
            if a.at != b.at {
                return false;
            }
            b.first = b.first.min(a.first);
            b.last = b.last.max(a.last);
            true
        });
    }
    Ok(spills)
}

#[allow(clippy::too_many_arguments)]
pub fn build_range<F, R>(
    wb: &Workbook,
    sheet: SheetId,
    viewport: &Viewport,
    geometry: &GridGeometry,
    metrics: &PrintMetrics,
    gridlines: bool,
    include_hidden_spans: bool,
    setup: Option<&xlsx_parse::SheetPageSetup>,
    pictures: &[SheetPicture],
    text_runs: Option<&CellTextRuns<'_>>,
    band: &mut Band<'_>,
    resolver: F,
    formats: impl FnOnce(&[Range<u32>], &[Range<u32>]) -> CellFormats,
) -> Result<DisplayList, RenderError>
where
    F: FnMut(&SheetChart) -> Result<R, RenderError>,
    R: Into<Arc<ChartSpace>>,
{
    render_frame(
        wb,
        sheet,
        viewport,
        &[],
        pictures,
        resolver,
        Some((metrics, gridlines)),
        setup,
        Some(geometry),
        include_hidden_spans,
        None,
        text_runs,
        &FormatConventions::default(),
        band,
        formats,
    )
}
