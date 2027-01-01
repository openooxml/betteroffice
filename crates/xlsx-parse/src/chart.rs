//! charts as first-class package content: discovery through the drawing layer,
//! the `xdr:` anchor model, the `c:f` references the workbook owns, an adapter
//! that lets the shared DrawingML parser read a chart part, and in-place
//! patching of both parts when a structural edit moves what they name.

mod edit;
pub(crate) use edit::quoted_sheet;
pub use edit::{
    ChartMetadata, ChartSeriesInfo, agreed_chart_bytes, chart_bytes, chart_metadata,
    chart_references, conflicting_drawing_anchor, edit_chart,
};

#[cfg(feature = "test-counters")]
use std::cell::Cell;
use std::collections::HashMap;
use std::ops::Range;
use std::sync::OnceLock;

use ooxml_drawingml::chart::{
    ChartSpace, ChartUserShape, ChartXml, ShapeFormula, ShapeFormulaItem, parse_chart_space,
    parse_chart_user_shapes,
};
use ooxml_drawingml::{
    ColorTransform, ColorValue, Theme as DrawingTheme, parse_color_value,
    resolve_color_value_alpha, resolve_color_value_to_hex_with_theme,
    resolve_color_value_to_rgba_hex,
};
use ooxml_text::math::MathItem;
use xlsx_model::addr::{MAX_COLS, MAX_ROWS};
use xlsx_model::numfmt::{builtin_format_code, format_value};
use xlsx_model::sheet_qualifier::is_path_qualifier;
use xlsx_model::sort::sort_by_shared;
use xlsx_model::styles::{FormatCode, Theme};
use xlsx_model::{
    AnchorCell, AnchorEditAs, AnchorExtent, AnchorPos, CellRange, CellRef, CellValue, ChartAnchor,
    ChartRef, ChartRefKind, ErrorValue, SheetChart,
};

use crate::axis::SheetAxes;
use crate::package::{PartContentType, PreservedPackage};
use crate::tree::{Edit, Element, Part, Replacement, names_are_resolvable, parse_tree};
use crate::xml::{
    PartNames, find_entry, find_part, format_code_text, in_own_case, resolve_part_name,
    resolve_part_path, xstring_attribute_value,
};
use crate::{MAX_CHART_ANCHORS, MAX_CHART_REFS, MAX_DEPTH, ParseError};

/// relationship references inside a part (`r:id`).
pub(crate) const NS_RELATIONSHIPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// the `.rels` part vocabulary itself.
pub(crate) const NS_PACKAGE_RELATIONSHIPS: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships";
/// classic `c:chartSpace`.
const NS_CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
/// `cx:chartSpace`, whose reference syntax and caches are their own vocabulary.
pub(crate) const NS_CHART_EX: &str = "http://schemas.microsoft.com/office/drawing/2014/chartex";
/// The 2012 chart extensions, whose `f` and `sqref` hold more references: a
/// data label range, the full range behind a filtered series.
const NS_CHART_2012: &str = "http://schemas.microsoft.com/office/drawing/2012/chart";
/// the worksheet drawing vocabulary that carries the anchors.
pub(crate) const NS_SPREADSHEET_DRAWING: &str =
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

/// relationship types followed out of a sheet or drawing part.
const TYPE_DRAWING: &str = "drawing";
const TYPE_CHART: &str = "chart";
const TYPE_CHART_USER_SHAPES: &str = "chartUserShapes";

#[cfg(feature = "test-counters")]
thread_local! {
    static CHART_PLAN_BUILDS: Cell<u64> = const { Cell::new(0) };
    static CHART_SPACE_DECODES: Cell<u64> = const { Cell::new(0) };
    static CHART_SAVE_INPUTS: Cell<usize> = const { Cell::new(0) };
    static CHART_SAVE_REBUILDS: Cell<usize> = const { Cell::new(0) };
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn chart_counters() -> (u64, u64) {
    (CHART_PLAN_BUILDS.get(), CHART_SPACE_DECODES.get())
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn reset_chart_counters() {
    CHART_PLAN_BUILDS.set(0);
    CHART_SPACE_DECODES.set(0);
    CHART_SAVE_INPUTS.set(0);
    CHART_SAVE_REBUILDS.set(0);
}

#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub fn chart_save_counters() -> (usize, usize) {
    (CHART_SAVE_INPUTS.get(), CHART_SAVE_REBUILDS.get())
}

/// Parse a chart part into the shared model, resolving `a:schemeClr` through
/// the workbook theme. `None` when the part carries no recognized plot.
pub fn chart_space(part: &[u8], theme: &Theme) -> Option<ChartSpace> {
    #[cfg(feature = "test-counters")]
    CHART_SPACE_DECODES.set(CHART_SPACE_DECODES.get().wrapping_add(1));
    let root = parse_tree(part).ok()?;
    if has_surface_3d_plot(&root, 0) {
        return None;
    }
    let drawing_theme = drawing_theme(theme);
    let mut space = parse_chart_space(&ChartNode::new(&root, &drawing_theme))?;
    drop_depth_axes(&root, &mut space);
    Some(space)
}

/// Parse a `c:userShapes` part into the shapes it lays over its chart,
/// resolving `a:schemeClr` through the workbook theme.
pub fn chart_user_shapes(part: &[u8], theme: &Theme) -> Vec<ChartUserShape> {
    let Ok(root) = parse_tree(part) else {
        return Vec::new();
    };
    if !root.is(NS_CHART, "userShapes") {
        return Vec::new();
    }
    let drawing_theme = drawing_theme(theme);
    parse_chart_user_shapes(&ChartNode::new(&root, &drawing_theme))
}

/// The `c:userShapes` part named by the chart's `r:id`.
pub(crate) fn chart_user_shapes_path(
    chart_part: &str,
    chart: &[u8],
    rels: &[u8],
) -> Option<String> {
    let root = parse_tree(chart).ok()?;
    if !root.is(NS_CHART, "chartSpace") {
        return None;
    }
    let id = root
        .child_elements()
        .find(|child| child.is(NS_CHART, "userShapes"))?
        .attribute_ns(NS_RELATIONSHIPS, "id")?;
    let rels = parse_relationships(rels).ok()?;
    let target = relationship_target(&rels, id, TYPE_CHART_USER_SHAPES)?;
    Some(resolve_part_name(
        directory_of(chart_part.trim_start_matches('/')),
        target,
    ))
}

/// A 3-D surface flattens to a wireframe grid that no longer follows its
/// values, so it stays refused.
fn has_surface_3d_plot(element: &Element, depth: usize) -> bool {
    element.local_name() == "surface3DChart"
        || (depth < MAX_DEPTH
            && element
                .child_elements()
                .any(|child| has_surface_3d_plot(child, depth + 1)))
}

/// A 3-D bar, line or area plot names a third axis for its depth, often `0`
/// with no axis behind it. Drawn flat there is no depth axis, so that id is
/// dropped; a third id that names a category or value axis stays and is
/// validated like any other.
fn drop_depth_axes(root: &Element, space: &mut ChartSpace) {
    let Some(plot_area) = root
        .child_elements()
        .find(|child| child.local_name() == "chart")
        .and_then(|chart| {
            chart
                .child_elements()
                .find(|child| child.local_name() == "plotArea")
        })
    else {
        return;
    };
    let plots = plot_area
        .child_elements()
        .filter(|child| child.local_name().ends_with("Chart"))
        .collect::<Vec<_>>();
    if plots.len() != space.plot_groups.len() {
        return;
    }
    let axes = space.axis_list.as_deref().unwrap_or_default();
    for (plot, group) in plots.iter().zip(&mut space.plot_groups) {
        if !matches!(
            plot.local_name(),
            "bar3DChart" | "line3DChart" | "area3DChart"
        ) || group.axis_ids.len() != 3
        {
            continue;
        }
        let depth = &group.axis_ids[2];
        if axes
            .iter()
            .filter(|axis| axis.id.as_deref().is_some_and(|id| same_axis_id(id, depth)))
            .all(|axis| axis.axis_type == "series")
        {
            group.axis_ids.truncate(2);
        }
    }
}

fn same_axis_id(first: &str, second: &str) -> bool {
    let (first, second) = (first.trim(), second.trim());
    match (first.parse::<i128>(), second.parse::<i128>()) {
        (Ok(first), Ok(second)) => first == second,
        _ => first == second,
    }
}

/// Upper bound on the references one part may have projected, so a hostile
/// part cannot turn one frame into thousands of resolutions.
const MAX_PROJECTED_REFERENCES: usize = 256;

/// Renders safely resolvable caches from live cells, retaining authored caches otherwise.
/// For fixed part bytes and theme, [`ChartRefreshPlan`] permits memoizing the result
/// against its refresh value without changing the saved source bytes.
pub fn preserved_chart_space(
    part: &[u8],
    workbook: &xlsx_model::Workbook,
    owner: &str,
    theme: &Theme,
) -> Option<ChartSpace> {
    let plan = ChartRefreshPlan::new(part);
    let refresh = plan.refresh(workbook, owner);
    plan.chart_space(&refresh, part, theme)
}

/// Renders an edited part the way a save writes it back: every cache rebuilt
/// from the cells it reads now, empty and sparse ones included, so a preview
/// never shows values the saved file no longer holds.
pub fn edited_chart_space(
    part: &[u8],
    workbook: &xlsx_model::Workbook,
    owner: &str,
    theme: &Theme,
) -> Option<ChartSpace> {
    let references = chart_references(part).ok()?;
    let plan = ChartRefreshPlan::new(part);
    if plan.sites.iter().any(|site| site.display_cache.is_some()) {
        return plan.chart_space(&plan.refresh(workbook, owner), part, theme);
    }
    let refreshed = plan
        .save_refresh(workbook, workbook)
        .edited(true)
        .refresh_changed(owner, owner, &references);
    chart_space(refreshed.as_deref().unwrap_or(part), theme)
}

/// The workbook-independent half of [`preserved_chart_space`]. Anything that
/// puts the reference vocabulary itself in doubt (ChartEx, a pivot or external
/// source, a filtered-series `sqref`) leaves it with no sites: authored values.
#[doc(hidden)]
pub struct ChartRefreshPlan {
    source: Option<Part>,
    sites: Vec<RefSite>,
    /// whether the part stored the points of its own file's cells, asked once.
    came_in_current: OnceLock<bool>,
}

#[derive(Clone, PartialEq, Eq, Debug)]
#[doc(hidden)]
pub struct ChartRefresh(Vec<(Range<usize>, String)>);

impl ChartRefreshPlan {
    pub fn new(part: &[u8]) -> Self {
        #[cfg(feature = "test-counters")]
        CHART_PLAN_BUILDS.set(CHART_PLAN_BUILDS.get().wrapping_add(1));
        let refreshable = (|| {
            if names_a_foreign_vocabulary(part) {
                return None;
            }
            let source = Part::decode(part).ok()?;
            let root = source.tree().ok()?;
            if !root.is(NS_CHART, "chartSpace") || unsupported_reference_form(&root, 0) {
                return None;
            }
            let sites = collect_ref_sites(&root, !has_authored_cache(&root)).ok()?;
            if sites.len() > MAX_PROJECTED_REFERENCES {
                return None;
            }
            Some((source, sites))
        })();
        match refreshable {
            Some((source, sites)) => Self {
                source: Some(source),
                sites,
                came_in_current: OnceLock::new(),
            },
            None => Self {
                source: None,
                sites: Vec::new(),
                came_in_current: OnceLock::new(),
            },
        }
    }

    #[doc(hidden)]
    pub fn references_moved(&self, refs: &[ChartRef]) -> bool {
        self.sites.len() == refs.len()
            && self
                .sites
                .iter()
                .zip(refs)
                .any(|(site, reference)| site.formula != reference.formula)
    }

    pub fn refresh(&self, workbook: &xlsx_model::Workbook, owner: &str) -> ChartRefresh {
        self.refresh_with_file(self, workbook, owner, || None)
    }

    /// The caches to draw in place of the stored ones. `opened` is the plan of the chart's part in
    /// the file, and `file` is asked only for a chart with a cache that cannot be rebuilt on its
    /// own, see [`Self::updated_with_gaps`].
    #[doc(hidden)]
    pub fn refresh_with_file<'a>(
        &self,
        opened: &Self,
        workbook: &'a xlsx_model::Workbook,
        owner: &str,
        file: impl FnOnce() -> Option<ChartFile<'a>>,
    ) -> ChartRefresh {
        let mut rebuild = CacheRebuild::displayed();
        // A chart that stores no points has none to keep where its cells leave a gap.
        rebuild.keeps_authored = self.sites.iter().all(|site| site.display_cache.is_none());
        let mut gapped = false;
        let mut declined = std::collections::HashSet::new();
        let mut edits = Vec::new();
        let mut projected_bytes = self.source.as_ref().map_or(0, |source| source.text().len());
        for site in &self.sites {
            let Some(cache) = site.cache.as_ref().or(site.display_cache.as_deref()) else {
                continue;
            };
            rebuild.gapped = false;
            let rebuilt = regenerated_cache(cache, &site.formula, workbook, owner, &mut rebuild);
            gapped |= (rebuilt.is_err() || rebuild.gapped) && cache.can_be_rebuilt();
            let refreshed = cache.span.clone().zip(rebuilt.ok());
            match refreshed {
                Some((span, markup)) => {
                    let markup = if site.display_cache.is_some() {
                        let tag = format!("{}{}", cache.prefix, cache.local);
                        let bytes = projected_bytes + markup.len() + 2 * tag.len() + 5;
                        if bytes > crate::MAX_TREE_BYTES {
                            if !rebuild.gapped {
                                return ChartRefresh(Vec::new());
                            }
                            declined.extend(site.series);
                            continue;
                        }
                        projected_bytes = bytes;
                        format!("<{tag}>{markup}</{tag}>")
                    } else {
                        markup
                    };
                    edits.push((site.series, (span, markup)));
                }
                None => {
                    declined.extend(site.series);
                }
            }
        }
        // a chart that moved stores its cells anew, so it cannot tell whether one was edited
        if gapped
            && !(std::ptr::eq(self, opened) && self.shows_stored_points(workbook, owner))
            && let Some(updated) =
                file().and_then(|file| self.updated_with_gaps(opened, workbook, owner, file))
        {
            return ChartRefresh(updated);
        }
        // A renderer pairs a series' values with its categories slot by slot, so
        // refreshing one of them while the other keeps authored values would draw a
        // pairing no version of the file ever held. A series is projected whole or
        // left alone.
        let mut edits = edits
            .into_iter()
            .filter(|(series, _)| series.is_none_or(|series| !declined.contains(&series)))
            .map(|(_, edit)| edit)
            .collect::<Vec<_>>();
        if gapped && self.fits_projection() {
            edits.extend(self.values_with_words(&declined, workbook, owner));
        }
        edits.sort_by_key(|(span, _)| span.start);
        ChartRefresh(edits)
    }

    /// The values of each series that keeps what the file stores, where that has no point for a
    /// word or an error: with it, so that only an empty cell is drawn as one. Its other values, and
    /// the positions and sizes in a scatter or bubble chart, must be those of the cells.
    fn values_with_words(
        &self,
        kept: &std::collections::HashSet<usize>,
        workbook: &xlsx_model::Workbook,
        owner: &str,
    ) -> Vec<(Range<usize>, String)> {
        let values = |site: &RefSite| {
            let cache = site.cache.as_ref().filter(|cache| cache.drawn)?;
            site.series.filter(|series| kept.contains(series))?;
            let limit = crate::MAX_PROJECTED_CACHE_POINTS;
            let shape = ReferenceShape::OneDimensional;
            let cells = reference_inputs(&site.formula, workbook, owner, limit, shape).ok()?;
            let stored = cache.stored_points(self.source.as_ref()?.text())?;
            let left_out = |(index, (value, _)): (usize, &(CellValue, &str))| {
                *value != CellValue::Empty && !stored.contains_key(&index)
            };
            let mut series = self
                .sites
                .iter()
                .filter(|other| other.series == site.series);
            if !cells.iter().enumerate().any(left_out)
                || !series.all(|other| self.stores_numbers_of(other, workbook, owner))
            {
                return None;
            }
            let fidelity = CacheFidelity::Persisted;
            let markup = regenerated_cache_inputs(cache, &cells, workbook, fidelity, None, false);
            Some((cache.span.clone()?, markup.ok()?))
        };
        self.sites.iter().filter_map(values).collect()
    }

    /// Whether the values, positions or sizes stored for `site` are those of its cells. Labels are
    /// not asked: a word has its place among them whatever they say.
    fn stores_numbers_of(
        &self,
        site: &RefSite,
        workbook: &xlsx_model::Workbook,
        owner: &str,
    ) -> bool {
        let places = site.is_position || site.kind == ChartRefKind::BubbleSize;
        let asked = |cache: &&CacheSite| cache.numeric && (cache.drawn || places);
        let Some(cache) = site.cache.as_ref().filter(asked) else {
            return true;
        };
        let limit = crate::MAX_PROJECTED_CACHE_POINTS;
        let shape = ReferenceShape::OneDimensional;
        let source = self.source.as_ref();
        let stored = source.and_then(|source| cache.stored_points(source.text()));
        reference_inputs(&site.formula, workbook, owner, limit, shape).is_ok_and(|cells| {
            stored.is_some_and(|stored| cache.stores(stored, &cells, workbook.date_system, false))
        })
    }

    /// Whether all ranges together stay within what one drawing may read.
    fn fits_projection(&self) -> bool {
        let cells = self
            .sites
            .iter()
            .filter_map(|site| reference_shape(&site.formula))
            .map(|(rows, cols)| u64::from(rows) * u64::from(cols))
            .sum::<u64>();
        cells <= crate::MAX_PROJECTED_CACHE_POINTS as u64
    }

    /// Whether the cells give what the chart stores, number formats included, so that an update
    /// would change nothing. Asked before the file, which a workbook may have to read again. A
    /// chart too large to update needs no look at the file either.
    fn shows_stored_points(&self, workbook: &xlsx_model::Workbook, owner: &str) -> bool {
        let draws_cells = self.sites.iter().any(|site| site.display_cache.is_some());
        !self.fits_projection() || !draws_cells && self.stores_points_of(workbook, owner, true)
    }

    /// Whether the caches store the points of these cells, none missing and none left over, and
    /// if `exact` their number formats too.
    fn stores_points_of(&self, workbook: &xlsx_model::Workbook, owner: &str, exact: bool) -> bool {
        let Some(source) = &self.source else {
            return false;
        };
        let limit = crate::MAX_PROJECTED_CACHE_POINTS;
        let shape = ReferenceShape::OneDimensional;
        self.sites.iter().all(|site| {
            let Some(cache) = &site.cache else {
                return true;
            };
            let Ok(cells) = reference_inputs(&site.formula, workbook, owner, limit, shape) else {
                return true;
            };
            let Some(stored) = cache.stored_points(source.text()) else {
                return false;
            };
            cache.stores(stored, &cells, workbook.date_system, exact)
        })
    }

    /// Whether the chart stored the points of the file's own cells when it was opened. One that
    /// came in with others does not say where its values belong, so it is never updated.
    fn came_in_current(
        &self,
        workbook: &xlsx_model::Workbook,
        owner: &str,
        (package, origins, _): ChartFile<'_>,
    ) -> bool {
        let sheets = &workbook.sheets;
        let index = sheets.iter().position(|sheet| sheet.name == owner);
        let origin = index.and_then(|index| *origins.get(index)?);
        let original = &package.original_workbook;
        let Some(sheet) = origin.and_then(|origin| original.sheets.get(origin)) else {
            return false;
        };
        let current =
            || self.fits_projection() && self.stores_points_of(original, &sheet.name, false);
        if self.owner_dependent() {
            return current();
        }
        *self.came_in_current.get_or_init(current)
    }

    /// The caches of an edited chart with a gap between its points, for the screen and the save
    /// alike. Labels are drawn once for all series and stand beside the values by their place, so
    /// every range is rebuilt from its cells or none is. `None` for a chart without a gap or an
    /// edit, for one with a range that cannot be read or rebuilt, and for one that did not store
    /// the points of its cells when it was opened.
    fn updated_with_gaps<'a>(
        &self,
        opened: &Self,
        workbook: &'a xlsx_model::Workbook,
        owner: &str,
        file: ChartFile<'a>,
    ) -> Option<Vec<(Range<usize>, String)>> {
        if !self.fits_projection() {
            return None;
        }
        let source = self.source.as_ref()?.text();
        let mut bytes = crate::MAX_TREE_BYTES.checked_sub(source.len())?;
        let (mut edited, mut gapped) = (false, false);
        let mut rebuilt = Vec::new();
        for site in &self.sites {
            let Some(cache) = site.cache.as_ref().or(site.display_cache.as_deref()) else {
                continue;
            };
            let cells = chart_cells(&site.formula, workbook, owner, file).ok()??;
            let gives_point = |cell: &ChartCell<'_>| cache.gives_point(cell.value);
            let last = cells.iter().rposition(gives_point);
            gapped |= last.is_some_and(|last| !cells[..last].iter().all(gives_point));
            let changed = cells.iter().any(ChartCell::is_edited);
            edited |= changed;
            let emptied = cells.iter().all(|cell| *cell.value == CellValue::Empty);
            // a cache of numbers has no place for a word among the labels
            let worded = site.kind == ChartRefKind::Categories
                && cells
                    .iter()
                    .any(|cell| *cell.value != CellValue::Empty && !gives_point(cell));
            if !cache.can_be_rebuilt()
                || (emptied && cache.authored_points > 0)
                || worded
                || (changed && cells.iter().any(|cell| cell.uncalculated))
            {
                return None;
            }
            let longest = |cell: &ChartCell<'_>| {
                let text = match cell.value {
                    CellValue::Text { value } => value.len(),
                    _ => cell.format.len(),
                };
                text.saturating_mul(7).saturating_add(64)
            };
            // one by one, since their sum may not fit the 32 bits of a browser
            let mut costs = cells.iter().map(longest);
            bytes = costs.try_fold(bytes, usize::checked_sub)?;
            rebuilt.push((cache, cells, site.display_cache.is_some()));
        }
        if !edited || !gapped || !opened.came_in_current(workbook, owner, file) {
            return None;
        }
        let mut edits = rebuilt
            .into_iter()
            .map(|(cache, cells, inserted)| {
                let format = cells.iter().find_map(|cell| {
                    let (_, before) = cell.before?;
                    (cell.format != before && matches!(cell.value, CellValue::Number { .. }))
                        .then_some(cell.format)
                });
                let inputs = cells
                    .iter()
                    .map(|cell| (cell.value.clone(), cell.format))
                    .collect::<Vec<_>>();
                let fidelity = CacheFidelity::Persisted;
                let markup =
                    regenerated_cache_inputs(cache, &inputs, workbook, fidelity, format, false)
                        .ok()?;
                let tag = format!("{}{}", cache.prefix, cache.local);
                let markup = if inserted {
                    format!("<{tag}>{markup}</{tag}>")
                } else {
                    markup
                };
                Some((cache.span.clone()?, markup))
            })
            .collect::<Option<Vec<_>>>()?;
        edits.sort_by_key(|(span, _)| span.start);
        Some(edits)
    }

    /// The part a save writes for an edited chart with a gap, as [`Self::refresh`] draws it. A
    /// chart that stores no caches gets none.
    pub(crate) fn saved_with_gaps(
        &self,
        opened: &Self,
        workbook: &xlsx_model::Workbook,
        owner: &str,
        file: ChartFile<'_>,
    ) -> Option<Vec<u8>> {
        if self.sites.iter().any(|site| site.display_cache.is_some()) {
            return None;
        }
        let edits = self
            .updated_with_gaps(opened, workbook, owner, file)?
            .into_iter()
            .map(|(span, markup)| (span, Replacement::Markup(markup)))
            .collect::<Vec<_>>();
        self.source.as_ref()?.splice(&edits).ok()
    }

    pub(crate) fn save_refresh<'a>(
        &'a self,
        workbook: &'a xlsx_model::Workbook,
        original: &'a xlsx_model::Workbook,
    ) -> ChartSaveRefresh<'a> {
        ChartSaveRefresh {
            plan: self,
            workbook,
            original,
            current_inputs: ChartInputs::new(),
            original_inputs: ChartInputs::new(),
            rebuilt: HashMap::new(),
            changes: HashMap::new(),
            remaining: crate::MAX_PROJECTED_CACHE_POINTS,
            edited: false,
        }
    }

    pub(crate) fn owner_dependent(&self) -> bool {
        self.sites.iter().any(|site| {
            split_qualifier(site.formula.trim()).is_some_and(|(sheet, _)| sheet.is_none())
        })
    }

    pub fn chart_space(
        &self,
        refresh: &ChartRefresh,
        part: &[u8],
        theme: &Theme,
    ) -> Option<ChartSpace> {
        if !refresh.0.is_empty()
            && let Some(source) = &self.source
        {
            let edits = refresh
                .0
                .iter()
                .map(|(span, markup)| (span.clone(), Replacement::Markup(markup.clone())))
                .collect::<Vec<_>>();
            if let Ok(refreshed) = source.splice(&edits) {
                return chart_space(&refreshed, theme).or_else(|| chart_space(part, theme));
            }
        }
        chart_space(part, theme)
    }
}

/// The package a chart was read from, and where each of its sheets, rows and columns is now.
pub(crate) type ChartFile<'a> = (
    &'a PreservedPackage,
    &'a [Option<usize>],
    &'a [Option<SheetAxes>],
);

/// A cell a chart reads, beside the same cell in the file.
struct ChartCell<'a> {
    value: &'a CellValue,
    format: &'a str,
    /// whether it holds a formula nothing has calculated yet.
    uncalculated: bool,
    /// its value and format in the file, `None` for a cell put in since.
    before: Option<(&'a CellValue, &'a str)>,
}

impl ChartCell<'_> {
    fn is_edited(&self) -> bool {
        match self.before {
            Some((before, _)) => self.value != before,
            None => *self.value != CellValue::Empty,
        }
    }
}

/// The cells of one reference. `None` where the record of a sheet's rows and columns is lost.
fn chart_cells<'a>(
    formula: &str,
    workbook: &'a xlsx_model::Workbook,
    owner: &str,
    (package, origins, axes): ChartFile<'a>,
) -> Result<Option<Vec<ChartCell<'a>>>, ParseError> {
    let original = &package.original_workbook;
    let read = |workbook: &'a xlsx_model::Workbook, sheet: &'a xlsx_model::Sheet, at| {
        let value = sheet.cell(at).map_or(&CellValue::Empty, |cell| &cell.value);
        (value, format_at(workbook, sheet, at))
    };
    let mut source = None;
    let mut recorded = true;
    let limit = crate::MAX_PROJECTED_CACHE_POINTS;
    let shape = ReferenceShape::OneDimensional;
    let cells = resolve_reference_with(formula, workbook, owner, limit, shape, |sheet, at| {
        let (before, axes) = *source.get_or_insert_with(|| {
            let sheets = &workbook.sheets;
            let index = sheets.iter().position(|other| std::ptr::eq(other, sheet));
            let origin = index.and_then(|index| origins.get(index).copied().flatten());
            (
                origin.and_then(|origin| original.sheets.get(origin)),
                index.and_then(|index| axes.get(index)?.as_ref()),
            )
        });
        recorded &= before.is_none() || axes.is_some();
        let before = before.zip(axes).and_then(|(before, axes)| {
            let row = axes.rows.source(at.row)?;
            let at = CellRef::new(row, axes.cols.source(at.col)?);
            Some(read(original, before, at))
        });
        let (value, format) = read(workbook, sheet, at);
        let formula = sheet.cell(at).is_some_and(|cell| cell.formula.is_some());
        ChartCell {
            value,
            format,
            uncalculated: formula && *value == CellValue::Empty,
            before,
        }
    })?;
    Ok(recorded.then_some(cells))
}

type CacheInputs<'a> = Vec<(CellValue, &'a str)>;
type InputKey = (String, String);
type ChangeKey = (usize, String, String, String);

struct ChartInputs<'a> {
    remaining: usize,
    resolved: HashMap<InputKey, Option<CacheInputs<'a>>>,
}

impl<'a> ChartInputs<'a> {
    fn new() -> Self {
        Self {
            remaining: crate::MAX_PROJECTED_CACHE_POINTS,
            resolved: HashMap::new(),
        }
    }

    fn get(
        &mut self,
        formula: &str,
        workbook: &'a xlsx_model::Workbook,
        owner: &str,
    ) -> Option<&CacheInputs<'a>> {
        let key = (formula.to_owned(), reference_owner(formula, owner));
        self.resolved
            .entry(key)
            .or_insert_with(|| {
                let inputs = reference_inputs(
                    formula,
                    workbook,
                    owner,
                    self.remaining,
                    ReferenceShape::OneDimensional,
                )
                .ok()?;
                self.remaining -= inputs.len();
                #[cfg(feature = "test-counters")]
                CHART_SAVE_INPUTS.set(CHART_SAVE_INPUTS.get() + inputs.len());
                Some(inputs)
            })
            .as_ref()
    }
}

pub(crate) struct ChartSaveRefresh<'a> {
    plan: &'a ChartRefreshPlan,
    workbook: &'a xlsx_model::Workbook,
    original: &'a xlsx_model::Workbook,
    current_inputs: ChartInputs<'a>,
    original_inputs: ChartInputs<'a>,
    rebuilt: HashMap<(usize, String, Option<String>), Option<String>>,
    changes: HashMap<ChangeKey, (bool, Option<String>)>,
    remaining: usize,
    /// an edited part's caches were written against the workbook at edit
    /// time, so every one is rebuilt from the cells it reads now.
    edited: bool,
}

impl ChartSaveRefresh<'_> {
    pub(crate) fn edited(mut self, edited: bool) -> Self {
        self.edited = edited;
        self
    }

    pub(crate) fn refresh_changed(
        &mut self,
        owner: &str,
        original_owner: &str,
        original_refs: &[ChartRef],
    ) -> Option<Vec<u8>> {
        if self.plan.sites.len() != original_refs.len() {
            return None;
        }
        let changed = self
            .plan
            .sites
            .iter()
            .zip(original_refs)
            .enumerate()
            .map(|(index, (site, reference))| {
                let key = (
                    index,
                    reference_owner(&site.formula, owner),
                    reference.formula.clone(),
                    reference_owner(&reference.formula, original_owner),
                );
                self.changes
                    .entry(key)
                    .or_insert_with(|| {
                        let current = self.current_inputs.get(&site.formula, self.workbook, owner);
                        let original = self.original_inputs.get(
                            &reference.formula,
                            self.original,
                            original_owner,
                        );
                        let format = current.zip(original).and_then(|(current, original)| {
                            current
                                .iter()
                                .zip(original)
                                .find_map(|((value, code), (_, before))| {
                                    (code != before && matches!(value, CellValue::Number { .. }))
                                        .then(|| (*code).to_owned())
                                })
                        });
                        (
                            self.edited || site.formula != reference.formula || current != original,
                            format,
                        )
                    })
                    .clone()
            })
            .collect::<Vec<_>>();
        let changed_series = self
            .plan
            .sites
            .iter()
            .zip(&changed)
            .filter(|(_, (changed, _))| *changed)
            .filter_map(|(site, _)| site.series)
            .collect::<std::collections::HashSet<_>>();
        let mut declined = std::collections::HashSet::new();
        let mut edits = Vec::new();
        for (index, (site, (changed, format))) in self.plan.sites.iter().zip(changed).enumerate() {
            if !changed
                && !site
                    .series
                    .is_some_and(|series| changed_series.contains(&series))
            {
                continue;
            }
            let Some(cache) = &site.cache else { continue };
            let key = (index, reference_owner(&site.formula, owner), format.clone());
            let markup = self.rebuilt.entry(key).or_insert_with(|| {
                let cells = self
                    .current_inputs
                    .get(&site.formula, self.workbook, owner)?;
                if cells.len() > self.remaining {
                    return None;
                }
                self.remaining -= cells.len();
                #[cfg(feature = "test-counters")]
                CHART_SAVE_REBUILDS.set(CHART_SAVE_REBUILDS.get() + 1);
                regenerated_cache_inputs(
                    cache,
                    cells,
                    self.workbook,
                    CacheFidelity::Persisted,
                    format.as_deref(),
                    !self.edited,
                )
                .ok()
            });
            match cache.span.clone().zip(markup.as_ref()) {
                Some((span, markup)) => edits.push((site.series, (span, markup.clone()))),
                None => declined.extend(site.series),
            }
        }
        let mut edits = edits
            .into_iter()
            .filter(|(series, _)| series.is_none_or(|series| !declined.contains(&series)))
            .map(|(_, (span, markup))| (span, Replacement::Markup(markup)))
            .collect::<Vec<_>>();
        edits.sort_by_key(|(span, _)| span.start);
        match &self.plan.source {
            Some(source) if !edits.is_empty() => source.splice(&edits).ok(),
            _ => None,
        }
    }
}

fn reference_owner(formula: &str, owner: &str) -> String {
    split_qualifier(formula.trim())
        .and_then(|(sheet, _)| sheet)
        .unwrap_or_else(|| owner.to_owned())
        .to_ascii_lowercase()
}

/// Whether the raw bytes name a reference vocabulary this crate does not read,
/// checked before the part is decoded so a pivot or ChartEx chart pays nothing
/// per frame. Only ever causes a fall back to authored values, so a false match
/// costs freshness rather than correctness; [`unsupported_reference_form`] is
/// still the authority once a part is decoded.
fn names_a_foreign_vocabulary(part: &[u8]) -> bool {
    let Ok(text) = std::str::from_utf8(part) else {
        return false;
    };
    ["pivotSource", "externalData", "sqref", "chartex"]
        .iter()
        .any(|needle| text.contains(needle))
}

/// A chart element with the workbook theme bound to it, so scheme colors
/// resolve against this workbook rather than the Office defaults.
pub(crate) struct ChartNode<'a> {
    element: &'a Element,
    theme: &'a DrawingTheme,
    /// The part `element` is read from, for an element read as markup.
    source: Option<&'a Part>,
    children: Vec<ChartNode<'a>>,
}

impl<'a> ChartNode<'a> {
    fn new(element: &'a Element, theme: &'a DrawingTheme) -> Self {
        Self::within(element, theme, None)
    }

    pub(crate) fn within(
        element: &'a Element,
        theme: &'a DrawingTheme,
        source: Option<&'a Part>,
    ) -> Self {
        Self {
            element,
            theme,
            source,
            children: element
                .child_elements()
                .map(|child| ChartNode::within(child, theme, source))
                .collect(),
        }
    }

    pub(crate) fn element(&self) -> &'a Element {
        self.element
    }

    /// An `a:srgbClr`, `a:schemeClr`, `a:sysClr` or `a:prstClr` with its
    /// transforms in document order.
    fn color_value(&self) -> Option<ColorValue> {
        let value = self.attribute(None, "val");
        let mut color = match self.local_name() {
            "srgbClr" => parse_color_value(value, None, None, None),
            "schemeClr" => parse_color_value(None, value.map(scheme_slot), None, None),
            "sysClr" => parse_color_value(
                self.attribute(None, "lastClr").or(match value {
                    Some("windowText") => Some("000000"),
                    Some("window") => Some("FFFFFF"),
                    _ => None,
                }),
                None,
                None,
                None,
            ),
            "prstClr" => parse_color_value(value.and_then(preset_color), None, None, None),
            _ => return None,
        };
        color.transforms = self
            .children
            .iter()
            .filter_map(|transform| {
                ColorTransform::from_xml(transform.local_name(), transform.attribute(None, "val"))
            })
            .collect();
        Some(color)
    }
}

impl ChartXml for ChartNode<'_> {
    fn local_name(&self) -> &str {
        self.element.local_name()
    }

    fn attribute(&self, prefix: Option<&str>, name: &str) -> Option<&str> {
        self.element.attribute(prefix, name)
    }

    fn child_elements(&self) -> impl Iterator<Item = &Self> {
        self.children.iter()
    }

    fn descendant_text(&self) -> String {
        self.element.text_content()
    }

    /// `#RRGGBB`, or `#RRGGBBAA` when the colour is translucent.
    fn solid_fill_hex(&self) -> Option<String> {
        let color = self.children.iter().find_map(ChartNode::color_value)?;
        if resolve_color_value_alpha(&color) < 1.0 {
            resolve_color_value_to_rgba_hex(Some(&color), Some(self.theme))
        } else {
            resolve_color_value_to_hex_with_theme(Some(&color), Some(self.theme))
        }
    }

    fn formula(&self, size_pt: f64) -> Option<ShapeFormula> {
        let math = self.element.child_elements().next()?;
        let markup = self.source?.element_markup(math).ok()?;
        let layout = ooxml_text::math::layout_omml(&markup, size_pt as f32, true)?;
        Some(ShapeFormula {
            width: layout.width.into(),
            ascent: layout.ascent.into(),
            depth: layout.depth.into(),
            items: layout
                .items
                .into_iter()
                .map(|item| match item {
                    MathItem::Glyph {
                        text,
                        x,
                        y,
                        size,
                        width,
                        italic,
                        bold,
                    } => ShapeFormulaItem::Text {
                        text,
                        x: x.into(),
                        y: y.into(),
                        size: size.into(),
                        width: width.into(),
                        italic,
                        bold,
                    },
                    MathItem::Rule { x, y, w, h } => ShapeFormulaItem::Rule {
                        x: x.into(),
                        y: y.into(),
                        w: w.into(),
                        h: h.into(),
                    },
                })
                .collect(),
        })
    }
}

fn preset_color(name: &str) -> Option<&'static str> {
    match name {
        "black" => Some("000000"),
        "white" => Some("FFFFFF"),
        "red" => Some("FF0000"),
        "green" => Some("008000"),
        "blue" => Some("0000FF"),
        "yellow" => Some("FFFF00"),
        "cyan" => Some("00FFFF"),
        "magenta" => Some("FF00FF"),
        _ => None,
    }
}

/// `tx1`/`bg1` and friends name the slots the theme stores as `dk1`/`lt1`.
fn scheme_slot(slot: &str) -> &str {
    match slot {
        "tx1" => "dk1",
        "bg1" => "lt1",
        "tx2" => "dk2",
        "bg2" => "lt2",
        other => other,
    }
}

pub(crate) fn drawing_theme(theme: &Theme) -> DrawingTheme {
    const SLOTS: [&str; 12] = [
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6", "hlink", "folHlink",
    ];
    let mut drawing = DrawingTheme::default();
    for (slot, value) in SLOTS.iter().zip(&theme.colors) {
        drawing
            .color_scheme
            .set(slot, value.trim_start_matches('#').to_ascii_uppercase());
    }
    drawing
}

/// The charts a sheet anchors, followed from its drawing relationships. Both
/// worksheets and chartsheets carry drawings, so both are walked. A drawing or
/// chart part that is missing, or that this crate cannot read, is skipped
/// rather than failing the parse: the workbook opens without that chart, and
/// the part itself is still carried through a save untouched.
///
/// A drawing is skipped whole, never anchor by anchor, because `anchor_index`
/// names a position in the part's anchor list and a partial list would rename
/// the anchors a later save patches.
///
/// Every part skipped is appended to `declined`: this is the only place that
/// knows one was, and a part no save rewrites has to veto the structural edits
/// that would move what it names. A chart target is recorded as the drawing
/// relationship resolved it, which catches one outside the conventional layout
/// and one the package does not hold — neither of which a walk over the parts
/// can see.
pub(crate) fn parse_sheet_charts(
    parts: &[(String, Vec<u8>)],
    sheet_path: &str,
    declined: &mut Vec<String>,
) -> Result<Vec<SheetChart>, ParseError> {
    let mut charts = Vec::new();
    for (drawing_path, drawing_xml) in sheet_drawings(parts, sheet_path)? {
        let drawing_rels = find_part(parts, &relationship_part_path(&drawing_path))
            .map(parse_relationships)
            .transpose()?
            .unwrap_or_default();
        let drawing_dir = directory_of(&drawing_path).to_owned();
        let Ok(drawing_root) = parse_tree(drawing_xml) else {
            declined.push(drawing_path);
            continue;
        };
        let Ok(anchors) = read_anchors(&drawing_root) else {
            declined.push(drawing_path);
            continue;
        };
        for (index, anchor) in anchors.into_iter().enumerate() {
            let rel_id = match &anchor.chart {
                AnchorChart::None => continue,
                AnchorChart::Unrelated => {
                    declined.push(drawing_path.clone());
                    continue;
                }
                AnchorChart::Related(id) => id.as_str(),
            };
            let Some(part) = relationship_target(&drawing_rels, rel_id, TYPE_CHART)
                .map(|target| resolve_part_path(&drawing_dir, target))
            else {
                declined.push(drawing_path.clone());
                continue;
            };
            let Some((own, chart_xml)) = find_entry(parts, &part) else {
                declined.push(part);
                continue;
            };
            let part = in_own_case(own, part);
            let Ok(root) = parse_tree(chart_xml) else {
                declined.push(part);
                continue;
            };
            if !root.is(NS_CHART, "chartSpace") {
                declined.push(part);
                continue;
            }
            let Ok(refs) = chart_refs(&root) else {
                declined.push(part);
                continue;
            };
            if charts.len() >= MAX_CHART_ANCHORS {
                return Err(ParseError::TooManyCharts);
            }
            charts.push(SheetChart {
                raw_xml: None,
                part,
                drawing: drawing_path.clone(),
                anchor_index: index,
                anchor: anchor.anchor,
                refs,
            });
        }
    }
    Ok(charts)
}

/// Every drawing part a sheet relates to, with its bytes. A part two
/// relationships both name is one drawing, and following it twice would emit
/// every anchor twice, so it is walked once.
pub(crate) fn sheet_drawings<'a>(
    parts: &'a [(String, Vec<u8>)],
    sheet_path: &str,
) -> Result<Vec<(String, &'a [u8])>, ParseError> {
    let Some(rels) = find_part(parts, &relationship_part_path(sheet_path)) else {
        return Ok(Vec::new());
    };
    let mut drawings: Vec<(String, &[u8])> = Vec::new();
    for path in sheet_drawing_paths(rels, sheet_path)? {
        if let Some((path, bytes)) = find_entry(parts, &path) {
            drawings.push((path.to_owned(), bytes));
        }
    }
    Ok(drawings)
}

/// The drawing parts a sheet's relationship part names, each once, resolved against the sheet.
pub(crate) fn sheet_drawing_paths(
    rels: &[u8],
    sheet_path: &str,
) -> Result<Vec<String>, ParseError> {
    let sheet_dir = directory_of(sheet_path);
    Ok(parse_relationships(rels)?
        .iter()
        .filter(|(_, kind, _)| type_is(kind, TYPE_DRAWING))
        .map(|(_, _, target)| resolve_part_name(sheet_dir, target))
        .collect::<PartNames>()
        .into_vec())
}

struct DrawingAnchor {
    anchor: ChartAnchor,
    chart: AnchorChart,
}

/// What an anchor's graphic frame holds: no chart, a chart naming a
/// relationship, or a chart naming none — which is a frame this crate cannot
/// model and a save cannot move.
enum AnchorChart {
    None,
    Related(String),
    Unrelated,
}

/// Every `xdr:` anchor in a drawing part, in document order, so an index into
/// this list keeps naming the same anchor across a save.
fn read_anchors(root: &Element) -> Result<Vec<DrawingAnchor>, ParseError> {
    if !root.is(NS_SPREADSHEET_DRAWING, "wsDr") {
        return Ok(Vec::new());
    }
    let mut anchors = Vec::new();
    for child in root.child_elements().filter(is_anchor) {
        let anchor = anchor_geometry(child)?;
        if anchors.len() >= MAX_CHART_ANCHORS {
            return Err(ParseError::TooManyCharts);
        }
        anchors.push(DrawingAnchor {
            anchor,
            chart: anchor_chart(child, 0),
        });
    }
    Ok(anchors)
}

/// Where one `xdr:` anchor element sits on the grid.
pub(crate) fn anchor_geometry(anchor: &Element) -> Result<ChartAnchor, ParseError> {
    Ok(match anchor.local_name() {
        "twoCellAnchor" => ChartAnchor::TwoCell {
            from: anchor_cell(anchor.child("from"))?,
            to: anchor_cell(anchor.child("to"))?,
            edit_as: match anchor.attribute(None, "editAs") {
                Some(value) => AnchorEditAs::from_sml(value).ok_or_else(|| {
                    ParseError::Malformed(format!("invalid chart editAs value {value:?}"))
                })?,
                None => AnchorEditAs::default(),
            },
        },
        "oneCellAnchor" => ChartAnchor::OneCell {
            from: anchor_cell(anchor.child("from"))?,
            extent: anchor_extent(anchor.child("ext"))?,
        },
        _ => ChartAnchor::Absolute {
            pos: anchor_pos(anchor.child("pos"))?,
            extent: anchor_extent(anchor.child("ext"))?,
        },
    })
}

pub(crate) fn is_anchor(element: &&Element) -> bool {
    element.namespace() == Some(NS_SPREADSHEET_DRAWING)
        && matches!(
            element.local_name(),
            "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor"
        )
}

/// The `c:chart` under a graphic frame, searched depth-capped by expanded name
/// so an alternate prefix still resolves, and whether it names a relationship.
/// Whether an anchor holds a chart a sheet's model claims through a relationship.
pub(crate) fn holds_related_chart(anchor: &Element) -> bool {
    matches!(anchor_chart(anchor, 0), AnchorChart::Related(_))
}

fn anchor_chart(element: &Element, depth: usize) -> AnchorChart {
    if depth > MAX_DEPTH {
        return AnchorChart::None;
    }
    if element.is(NS_CHART, "chart") {
        return match element.attribute_ns(NS_RELATIONSHIPS, "id") {
            Some(id) => AnchorChart::Related(id.to_owned()),
            None => AnchorChart::Unrelated,
        };
    }
    for child in element.child_elements() {
        match anchor_chart(child, depth + 1) {
            AnchorChart::None => {}
            found => return found,
        }
    }
    AnchorChart::None
}

fn anchor_cell(element: Option<&Element>) -> Result<AnchorCell, ParseError> {
    let element =
        element.ok_or_else(|| ParseError::Malformed("chart anchor has no cell".into()))?;
    Ok(AnchorCell {
        col: child_index(element, "col", MAX_COLS)?,
        col_off: child_number(element, "colOff")?,
        row: child_index(element, "row", MAX_ROWS)?,
        row_off: child_number(element, "rowOff")?,
    })
}

fn anchor_extent(element: Option<&Element>) -> Result<AnchorExtent, ParseError> {
    let element =
        element.ok_or_else(|| ParseError::Malformed("chart anchor has no extent".into()))?;
    Ok(AnchorExtent {
        cx: attribute_number(element, "cx")?,
        cy: attribute_number(element, "cy")?,
    })
}

fn anchor_pos(element: Option<&Element>) -> Result<AnchorPos, ParseError> {
    let element = element
        .ok_or_else(|| ParseError::Malformed("absolute chart anchor has no position".into()))?;
    Ok(AnchorPos {
        x: attribute_number(element, "x")?,
        y: attribute_number(element, "y")?,
    })
}

/// Reads an in-grid chart anchor index.
fn child_index(element: &Element, local: &str, limit: u32) -> Result<u32, ParseError> {
    let value = element
        .child(local)
        .map(Element::text_content)
        .and_then(|text| text.trim().parse::<u32>().ok())
        .filter(|value| *value < limit)
        .ok_or_else(|| ParseError::Malformed(format!("invalid chart anchor {local}")))?;
    Ok(value)
}

fn child_number(element: &Element, local: &str) -> Result<i64, ParseError> {
    let Some(child) = element.child(local) else {
        return Ok(0);
    };
    child
        .text_content()
        .trim()
        .parse::<i64>()
        .map_err(|_| ParseError::Malformed(format!("invalid chart anchor {local}")))
}

fn attribute_number(element: &Element, name: &str) -> Result<i64, ParseError> {
    element
        .attribute(None, name)
        .and_then(|value| value.trim().parse::<i64>().ok())
        .ok_or_else(|| ParseError::Malformed(format!("invalid chart anchor {name}")))
}

/// The cache sitting beside a `c:f`: the points a consumer reads when it does
/// not recalculate. A reference that moves must take its cache with it.
struct CacheSite {
    /// `numCache`, `strCache` or `multiLvlStrCache`.
    local: String,
    /// Whether to discard non-numeric points. Formula-only categories may hold text.
    numeric: bool,
    /// Whether these are the numbers a series draws: a word among them stands for zero, and an
    /// error is stored as its text.
    drawn: bool,
    /// the authored prefix, so regenerated markup keeps the part's binding.
    prefix: String,
    span: Option<Range<usize>>,
    format_code: Option<String>,
    /// whether the cache carries content [`regenerated_cache`] does not
    /// re-emit, which it would therefore delete.
    unmodelled_content: bool,
    /// whether a point carries its own `formatCode`, as Excel writes for a
    /// point whose cell is formatted differently from the series, so a
    /// rebuild writes one for every such point.
    point_formats: bool,
    /// the points the file was authored with, so a rebuild that would empty a
    /// populated cache can be recognized and declined.
    authored_points: usize,
    /// the stored points by their index, read on first use.
    stored: OnceLock<Option<StoredPoints>>,
}

/// The text of each stored point, and its number format where it has one of its own.
type StoredPoints = HashMap<usize, (String, Option<String>)>;

impl CacheSite {
    fn can_be_rebuilt(&self) -> bool {
        self.local != "multiLvlStrCache" && !self.unmodelled_content
    }

    /// The stored points by their index, from the part's `text`.
    fn stored_points(&self, text: &str) -> Option<&StoredPoints> {
        let read = || {
            let content = text.get(self.span.clone()?)?;
            let name = format!("{}{}", self.prefix, self.local);
            let namespace = match self.prefix.strip_suffix(':') {
                Some(prefix) => format!("xmlns:{prefix}"),
                None => "xmlns".to_owned(),
            };
            let cache = format!(r#"<{name} {namespace}="{NS_CHART}">{content}</{name}>"#);
            let cache = parse_tree(cache.as_bytes()).ok()?;
            let points = cache
                .child_elements()
                .filter(|child| child.is(NS_CHART, "pt"));
            points
                .map(|point| {
                    let index = point.attribute(None, "idx")?.parse().ok()?;
                    let value = crate::read::unescape_name(&point.child("v")?.text_content());
                    let format = point.attribute(None, "formatCode");
                    Some((index, (value, format.map(crate::read::unescape_name))))
                })
                .collect()
        };
        self.stored.get_or_init(read).as_ref()
    }

    /// Whether a number is stored with the format of its cell, `own` being that of its point.
    fn has_format(&self, value: &CellValue, code: &str, own: Option<&str>) -> bool {
        let format = own.or(self.format_code.as_deref()).unwrap_or("General");
        !self.numeric || !matches!(value, CellValue::Number { .. }) || format == code
    }

    /// Whether `stored` are the points of these cells, none missing and none left over, and if
    /// `exact` their number formats too.
    fn stores(
        &self,
        stored: &StoredPoints,
        cells: &[(CellValue, &str)],
        dates: xlsx_model::DateSystem,
        exact: bool,
    ) -> bool {
        cells.iter().enumerate().all(|(index, (value, code))| {
            let stored = stored.get(&index);
            let text = stored.map(|(text, _)| text.as_str());
            let format = stored.and_then(|(_, format)| format.as_deref());
            self.is_stored(value, code, text, dates)
                && (!exact || self.has_format(value, code, format))
        }) && stored.keys().all(|index| *index < cells.len())
    }

    /// Whether `stored` is the point of a cell with this value, or neither has one.
    fn is_stored(
        &self,
        value: &CellValue,
        code: &str,
        stored: Option<&str>,
        dates: xlsx_model::DateSystem,
    ) -> bool {
        let fidelity = CacheFidelity::Persisted;
        let point = self.point(value, fidelity, code, dates);
        match (point, stored, value) {
            (None, None, _) => true,
            // not every program stores a point for a word or an error
            (Some(_), None, value) => self.drawn && !matches!(value, CellValue::Number { .. }),
            (Some(_), Some(stored), CellValue::Number { value })
                if self.numeric && stored.trim().parse() == Ok(*value) =>
            {
                true
            }
            (Some(point), Some(stored), _) => point == stored,
            (None, Some(stored), CellValue::Error { value }) => stored == value.as_str(),
            _ => false,
        }
    }

    /// Whether a cell with this value has a number or a text of its own to show.
    fn gives_point(&self, value: &CellValue) -> bool {
        match value {
            CellValue::Empty => false,
            CellValue::Number { .. } => true,
            _ => !self.numeric,
        }
    }

    /// The point a cache holds for a cell with this value.
    fn point(
        &self,
        value: &CellValue,
        fidelity: CacheFidelity,
        code: &str,
        dates: xlsx_model::DateSystem,
    ) -> Option<String> {
        match value {
            CellValue::Text { .. } | CellValue::Bool { .. } if self.drawn => Some("0".to_owned()),
            CellValue::Error { value } if self.drawn => Some(value.as_str().to_owned()),
            _ => cache_point(value, self.numeric, fidelity, code, dates),
        }
    }
}

/// One `c:f` found in a chart part: what it references and where its content
/// sits, so the same walk serves both the model and the writer.
struct RefSite {
    kind: ChartRefKind,
    /// Whether these are the positions of a scatter or bubble chart, not labels.
    is_position: bool,
    formula: String,
    span: Option<Range<usize>>,
    cache: Option<CacheSite>,
    /// A formula without saved points can still be drawn from local cells.
    /// Keep the insertion site separate so no writer sees an authored cache.
    display_cache: Option<Box<CacheSite>>,
    /// the `c:ser` this reference sits in, by document order. a series is the
    /// unit a renderer pairs values and categories within, so it is the unit a
    /// projection has to accept or decline whole.
    series: Option<usize>,
}

fn chart_refs(root: &Element) -> Result<Vec<ChartRef>, ParseError> {
    Ok(ref_sites(root)?
        .into_iter()
        .map(|site| ChartRef {
            kind: site.kind,
            formula: site.formula,
        })
        .collect())
}

pub(crate) fn extension_formula_reference(
    part: &[u8],
    affected: impl Fn(&str) -> bool,
) -> Result<bool, ParseError> {
    fn matches(element: &Element, in_extension: bool, affected: &impl Fn(&str) -> bool) -> bool {
        let name = element.local_name();
        let in_extension = in_extension || name == "extLst";
        (matches!(name, "f" | "formula" | "sqref")
            && (in_extension || !element.is(NS_CHART, "f"))
            && affected(element.text_content().trim()))
            || element
                .child_elements()
                .any(|child| matches(child, in_extension, affected))
    }

    Ok(matches(&parse_tree(part)?, false, &affected))
}

fn ref_sites(root: &Element) -> Result<Vec<RefSite>, ParseError> {
    collect_ref_sites(root, false)
}

fn has_authored_cache(element: &Element) -> bool {
    let local = element.local_name();
    local.ends_with("Cache")
        || local.ends_with("Lit")
        || element.child_elements().any(has_authored_cache)
}

fn collect_ref_sites(root: &Element, generate: bool) -> Result<Vec<RefSite>, ParseError> {
    let mut sites = Vec::new();
    let mut series = Series {
        current: None,
        next: 0,
    };
    walk_refs(
        root,
        ChartRefKind::Other,
        &mut series,
        generate,
        0,
        &mut sites,
    )?;
    Ok(sites)
}

/// Which `c:ser` a walk is inside, and the ordinal the next one takes.
struct Series {
    current: Option<usize>,
    next: usize,
}

fn walk_refs(
    element: &Element,
    inherited: ChartRefKind,
    series: &mut Series,
    generate: bool,
    depth: usize,
    out: &mut Vec<RefSite>,
) -> Result<(), ParseError> {
    if depth > MAX_DEPTH {
        return Err(ParseError::DepthExceeded);
    }
    let kind = slot_kind(element.local_name()).unwrap_or(inherited);
    if element.is(NS_CHART, "f") {
        if out.len() >= MAX_CHART_REFS {
            return Err(ParseError::TooManyCharts);
        }
        out.push(RefSite {
            kind,
            is_position: false,
            formula: element.text_content().trim().to_owned(),
            span: element.splice_target(),
            cache: None,
            display_cache: None,
            series: series.current,
        });
        return Ok(());
    }
    let enclosing = series.current;
    if element.is(NS_CHART, "ser") {
        series.current = Some(series.next);
        series.next += 1;
    }
    let series_path = generate
        && element.namespace() == Some(NS_CHART)
        && match (depth, element.local_name()) {
            (0, "chartSpace") | (1, "chart") | (2, "plotArea") | (4, "ser") => true,
            (3, plot) => plot.ends_with("Chart"),
            _ => false,
        };
    let slot = generate
        && depth == 5
        && matches!(
            element.local_name(),
            "tx" | "cat" | "val" | "xVal" | "yVal" | "bubbleSize"
        )
        && element.namespace() == Some(NS_CHART);
    let before = out.len();
    for child in element.child_elements() {
        let start = out.len();
        walk_refs(child, kind, series, series_path, depth + 1, out)?;
        if slot && out.len() == start + 1 {
            out[start].display_cache =
                display_cache(child, element.is(NS_CHART, "cat"), kind).map(Box::new);
        }
    }
    if element.is(NS_CHART, "xVal") {
        for site in &mut out[before..] {
            site.is_position = true;
        }
    }
    series.current = enclosing;
    if out.len() == before + 1
        && element
            .child(FORMULA_LOCAL)
            .is_some_and(|child| child.is(NS_CHART, FORMULA_LOCAL))
        && let Some(cache) = cache_site(element, kind)
    {
        out[before].cache = Some(cache);
    }
    Ok(())
}

const FORMULA_LOCAL: &str = "f";

/// Insert points only into a plain series reference containing just a formula.
/// Some producers use numRef for category labels even when the cells hold text.
fn display_cache(reference: &Element, category: bool, kind: ChartRefKind) -> Option<CacheSite> {
    let mut children = reference.child_elements();
    if !children.next()?.is(NS_CHART, FORMULA_LOCAL) || children.next().is_some() {
        return None;
    }
    let local = if reference.is(NS_CHART, "numRef") {
        "numCache"
    } else if reference.is(NS_CHART, "strRef") {
        "strCache"
    } else {
        return None;
    };
    let end = reference.splice_target()?.end;
    Some(CacheSite {
        local: local.to_owned(),
        numeric: local == "numCache" && !category,
        drawn: local == "numCache" && kind == ChartRefKind::Values,
        prefix: reference
            .name
            .rsplit_once(':')
            .map(|(prefix, _)| format!("{prefix}:"))
            .unwrap_or_default(),
        span: Some(end..end),
        format_code: None,
        unmodelled_content: false,
        point_formats: false,
        authored_points: 0,
        stored: OnceLock::new(),
    })
}

fn cache_site(reference: &Element, kind: ChartRefKind) -> Option<CacheSite> {
    let cache = reference.child_elements().find(|child| {
        child.namespace() == Some(NS_CHART)
            && matches!(
                child.local_name(),
                "numCache" | "strCache" | "multiLvlStrCache"
            )
    })?;
    Some(CacheSite {
        local: cache.local_name().to_owned(),
        numeric: cache.local_name() == "numCache",
        drawn: cache.local_name() == "numCache" && kind == ChartRefKind::Values,
        prefix: cache
            .name
            .rsplit_once(':')
            .map(|(prefix, _)| format!("{prefix}:"))
            .unwrap_or_default(),
        span: cache.splice_target(),
        format_code: cache
            .child("formatCode")
            .map(|element| crate::read::unescape_name(&element.text_content())),
        unmodelled_content: !cache_is_fully_modelled(cache),
        point_formats: cache
            .child_elements()
            .any(|child| child.is(NS_CHART, "pt") && child.attribute(None, "formatCode").is_some()),
        authored_points: cache
            .child_elements()
            .filter(|child| child.is(NS_CHART, "pt"))
            .count(),
        stored: OnceLock::new(),
    })
}

/// Whether every byte of a cache's content is something the regenerator can
/// write back. A numeric point's `formatCode` (`CT_NumVal`) is rebuilt from
/// the number format of the cell it reads. `extLst`, and anything else, is
/// legal cache content this crate does not model, so a cache carrying it is
/// left alone rather than rebuilt without it.
fn cache_is_fully_modelled(cache: &Element) -> bool {
    let numeric = cache.local_name() == "numCache";
    cache.child_elements().all(|child| {
        child.namespace() == Some(NS_CHART)
            && match child.local_name() {
                "formatCode" => child.attributes.is_empty(),
                "ptCount" => child.attributes.iter().all(|value| value.name == "val"),
                "pt" => {
                    child
                        .attributes
                        .iter()
                        .all(|value| value.name == "idx" || (numeric && value.name == "formatCode"))
                        && child
                            .child_elements()
                            .all(|value| value.is(NS_CHART, "v") && value.attributes.is_empty())
                }
                _ => false,
            }
    })
}

fn slot_kind(local: &str) -> Option<ChartRefKind> {
    match local {
        "tx" => Some(ChartRefKind::SeriesName),
        "cat" | "xVal" => Some(ChartRefKind::Categories),
        "val" | "yVal" => Some(ChartRefKind::Values),
        "bubbleSize" => Some(ChartRefKind::BubbleSize),
        "title" => Some(ChartRefKind::Title),
        "dLbls" => Some(ChartRefKind::DataLabels),
        _ => None,
    }
}

/// Upper bound on the points one regenerated cache may carry. Excel plots
/// 32,000 per series; a reference longer than this is refused rather than
/// turned into megabytes of markup.
pub(crate) const MAX_CACHE_POINTS: u32 = 65_536;

/// Write `refs` back into their `c:f` elements and regenerate the caches
/// beside them from `workbook`, leaving every other byte alone. A cache that
/// cannot be rebuilt is kept verbatim when its moved reference keeps its
/// shape and still names cells of `workbook`, as a sheet rename or a row or
/// column shift does: it then stands for the same cells it did before the
/// move, as stale or as current as the cache of a reference that never moved.
/// Refuses when the part no longer holds the references the model was built
/// from, or when a moved reference changed shape or names no cells and its
/// cache cannot be rebuilt, rather than leaving a reference pointing at one
/// range while its cache still holds another's values.
/// Why a chart reference cannot be written: it holds a character xml 1.0
/// cannot carry, and `c:f` is plain text with no escape for one. Only a file
/// that already wrote such a reference can hold it; an edit that would write
/// it anew is refused with this reason, and a save keeps the part as authored.
pub(crate) const UNWRITABLE_REFERENCE: &str =
    "chart reference contains a character xml cannot carry";

/// Whether `error` is a chart part refused for [`UNWRITABLE_REFERENCE`], which
/// a save answers by keeping that part as authored.
pub fn is_unwritable_chart_reference(error: &ParseError) -> bool {
    matches!(error, ParseError::UnsupportedEdit(reason) if reason == UNWRITABLE_REFERENCE)
}

pub(crate) fn patch_chart_refs(
    part: &[u8],
    path: &str,
    refs: &[ChartRef],
    workbook: &xlsx_model::Workbook,
    owner: &str,
) -> Result<Vec<u8>, ParseError> {
    let source = Part::decode(part)?;
    let sites = ref_sites(&source.tree()?)?;
    if sites.len() != refs.len() {
        return Err(ParseError::UnsupportedEdit(format!(
            "chart part holds {} references but the model carries {}",
            sites.len(),
            refs.len()
        )));
    }
    let mut edits: Vec<Edit> = Vec::new();
    for (site, reference) in sites.iter().zip(refs) {
        if site.formula == reference.formula {
            continue;
        }
        if crate::tree::escape_text(&reference.formula).is_err() {
            return Err(ParseError::UnsupportedEdit(UNWRITABLE_REFERENCE.into()));
        }
        let Some(span) = site.span.clone() else {
            return Err(ParseError::UnsupportedEdit(
                "a self-closing c:f cannot take a rewritten reference".into(),
            ));
        };
        edits.push((span, Replacement::Text(reference.formula.clone())));
        let Some(cache) = &site.cache else {
            continue;
        };
        let Some(cache_span) = cache.span.clone() else {
            return Err(ParseError::UnsupportedEdit(
                "a self-closing chart cache cannot be regenerated".into(),
            ));
        };
        let markup = match regenerated_cache(
            cache,
            &reference.formula,
            workbook,
            owner,
            &mut CacheRebuild::persisted(),
        ) {
            Ok(markup) => markup,
            Err(_)
                if reference_shape(&site.formula)
                    .is_some_and(|shape| reference_shape(&reference.formula) == Some(shape))
                    && reference_inputs(
                        &reference.formula,
                        workbook,
                        owner,
                        MAX_CACHE_POINTS as usize,
                        ReferenceShape::Rectangular,
                    )
                    .is_ok() =>
            {
                continue;
            }
            Err(ParseError::UnsupportedEdit(reason)) => {
                return Err(ParseError::UnsupportedEdit(match site.series {
                    Some(series) => format!("chart {path} series {}: {reason}", series + 1),
                    None => format!("chart {path}: {reason}"),
                }));
            }
            Err(error) => return Err(error),
        };
        edits.push((cache_span, Replacement::Markup(markup)));
    }
    if edits.is_empty() {
        return Ok(part.to_vec());
    }
    edits.sort_by_key(|(span, _)| span.start);
    source.splice(&edits)
}

/// The rows and columns a single-area reference spans.
fn reference_shape(formula: &str) -> Option<(u32, u32)> {
    split_qualifier(formula.trim())
        .and_then(|(_, area)| parse_area(area))
        .map(|(start, end)| (end.row - start.row + 1, end.col - start.col + 1))
}

/// What a rebuilt cache must be able to stand behind, and how many points the
/// caller still allows.
struct CacheRebuild {
    fidelity: CacheFidelity,
    /// the most cells any one reference may resolve to.
    limit: usize,
    /// what is left for the whole part, where the caller bounds it.
    budget: usize,
    /// whether the points a file stores stand where the cells leave a gap.
    keeps_authored: bool,
    /// whether the last range had a cell without a point before its last point.
    gapped: bool,
}

/// Whether a rebuilt cache is written back into a package or only read by a
/// renderer. A save must express exactly what the authored cache did; a render
/// only has to put a readable value on the screen.
#[derive(Clone, Copy, PartialEq, Eq)]
enum CacheFidelity {
    Persisted,
    Displayed,
}

impl CacheRebuild {
    /// A save: bounded per reference by what one cache may already carry, the
    /// way this crate has always written one back.
    fn persisted() -> Self {
        Self {
            fidelity: CacheFidelity::Persisted,
            limit: MAX_CACHE_POINTS as usize,
            budget: usize::MAX,
            keeps_authored: false,
            gapped: false,
        }
    }

    /// A render: bounded across the whole part, because it runs every frame.
    fn displayed() -> Self {
        Self {
            fidelity: CacheFidelity::Displayed,
            limit: crate::MAX_PROJECTED_CACHE_POINTS,
            budget: crate::MAX_PROJECTED_CACHE_POINTS,
            keeps_authored: true,
            gapped: false,
        }
    }
}

/// The content of a cache rebuilt from the current workbook. Refused when the
/// authored cache holds anything the rebuild would not write back.
fn regenerated_cache(
    cache: &CacheSite,
    formula: &str,
    workbook: &xlsx_model::Workbook,
    owner: &str,
    rebuild: &mut CacheRebuild,
) -> Result<String, ParseError> {
    if cache.local == "multiLvlStrCache" {
        return Err(ParseError::UnsupportedEdit(
            "a multi-level category cache cannot be regenerated".into(),
        ));
    }
    if cache.unmodelled_content {
        return Err(ParseError::UnsupportedEdit(
            "a chart cache carrying content this crate does not model cannot be regenerated".into(),
        ));
    }
    let limit = rebuild.limit.min(rebuild.budget);
    let cells = if rebuild.fidelity == CacheFidelity::Persisted {
        reference_inputs(
            formula,
            workbook,
            owner,
            limit,
            ReferenceShape::OneDimensional,
        )?
    } else {
        resolve_reference_with(
            formula,
            workbook,
            owner,
            limit,
            ReferenceShape::OneDimensional,
            |sheet, at| {
                (
                    sheet
                        .cell(at)
                        .map(|cell| cell.value.clone())
                        .unwrap_or_default(),
                    "General",
                )
            },
        )?
    };
    rebuild.budget -= cells.len();
    let gives_point = |cell: &(CellValue, &str)| cache.gives_point(&cell.0);
    let last = cells.iter().rposition(gives_point);
    rebuild.gapped = last.is_some_and(|last| !cells[..last].iter().all(gives_point));
    regenerated_cache_inputs(
        cache,
        &cells,
        workbook,
        rebuild.fidelity,
        None,
        rebuild.keeps_authored,
    )
}

fn regenerated_cache_inputs(
    cache: &CacheSite,
    cells: &[(CellValue, &str)],
    workbook: &xlsx_model::Workbook,
    fidelity: CacheFidelity,
    format_override: Option<&str>,
    preserve_authored: bool,
) -> Result<String, ParseError> {
    if cache.local == "multiLvlStrCache" || cache.unmodelled_content {
        return Err(ParseError::UnsupportedEdit(
            "chart cache content cannot be regenerated".into(),
        ));
    }
    // A populated cache over cells the grid reads as empty — including a
    // reference that names none at all, such as `#REF!` — is the file speaking
    // for data the workbook does not hold; emptying the chart would be a worse
    // answer than a stale one.
    if preserve_authored
        && cache.authored_points > 0
        && cells.iter().all(|(value, _)| *value == CellValue::Empty)
    {
        return Err(ParseError::UnsupportedEdit(
            "a chart cache over cells the grid reads as empty keeps its authored values".into(),
        ));
    }
    let points = cells
        .iter()
        .map(|(value, code)| cache.point(value, fidelity, code, workbook.date_system))
        .collect::<Vec<_>>();
    // A cache omits the points a consumer cannot read, and the shared parser
    // collects what remains positionally rather than by `@idx`. A hole before
    // the last surviving point would therefore slide every later value into an
    // earlier slot, under another point's category. A trailing hole shifts
    // nothing, so only an interior one declines.
    let gives_point = |(value, _): &(CellValue, &str)| cache.gives_point(value);
    if preserve_authored
        && let Some(last) = cells.iter().rposition(gives_point)
        && !cells[..last].iter().all(gives_point)
    {
        return Err(ParseError::UnsupportedEdit(
            "a chart cache with a gap between points keeps its authored values".into(),
        ));
    }
    let prefix = &cache.prefix;
    let mut out = String::new();
    let series_format = format_override
        .filter(|_| cache.numeric)
        .or(cache.format_code.as_deref());
    if let Some(format_code) = series_format {
        out.push_str(&format!(
            "<{prefix}formatCode>{}</{prefix}formatCode>",
            format_code_text(format_code)
        ));
    }
    let point_formats =
        cache.numeric && cache.point_formats && fidelity == CacheFidelity::Persisted;
    out.push_str(&format!("<{prefix}ptCount val=\"{}\"/>", cells.len()));
    for (index, (text, (_, code))) in points.iter().zip(cells).enumerate() {
        let Some(text) = text else {
            continue;
        };
        let format = if point_formats && *code != series_format.unwrap_or("General") {
            format!(" formatCode=\"{}\"", xstring_attribute_value(code))
        } else {
            String::new()
        };
        out.push_str(&format!(
            "<{prefix}pt idx=\"{index}\"{format}><{prefix}v>{}</{prefix}v></{prefix}pt>",
            cache_point_text(text)
        ));
    }
    Ok(out)
}

/// A cache point's `c:v` text, which never fails: the value is an
/// `ST_Xstring`, so a character xml 1.0 cannot carry is written as `_xHHHH_`,
/// the form Excel writes, an underscore that would start such an escape as
/// `_x005F_`, and no cell text can keep a cache from being saved.
pub(crate) fn cache_point_text(value: &str) -> String {
    let bytes = value.as_bytes();
    let mut out = String::with_capacity(value.len());
    for (index, ch) in value.char_indices() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '\r' => out.push_str("&#13;"),
            '_' if bytes
                .get(index + 1)
                .is_some_and(|b| matches!(b, b'x' | b'X'))
                && bytes.get(index + 6) == Some(&b'_')
                && bytes
                    .get(index + 2..index + 6)
                    .is_some_and(|hex| hex.iter().all(u8::is_ascii_hexdigit)) =>
            {
                out.push_str("_x005F_");
            }
            '\t' | '\n' => out.push(ch),
            _ if ch < ' ' || ch == '\u{fffe}' || ch == '\u{ffff}' => {
                out.push_str(&format!("_x{:04X}_", ch as u32));
            }
            _ => out.push(ch),
        }
    }
    out
}

/// One cached point, or `None` for a cell a cache omits.
fn cache_point(
    value: &CellValue,
    numeric: bool,
    fidelity: CacheFidelity,
    code: &str,
    date_system: xlsx_model::DateSystem,
) -> Option<String> {
    match (value, numeric) {
        (CellValue::Empty, _) => None,
        (CellValue::Number { value }, true) => Some(format_number(*value)),
        (_, true) => None,
        (CellValue::Text { value }, false) => Some(value.clone()),
        (_, false) if fidelity == CacheFidelity::Persisted => {
            Some(format_value(value, code, date_system).text)
        }
        (CellValue::Number { value }, false) => Some(format_number(*value)),
        (CellValue::Bool { value }, false) => {
            Some(if *value { "TRUE" } else { "FALSE" }.to_owned())
        }
        (CellValue::Error { value }, false) => Some(value.as_str().to_owned()),
    }
}

fn format_number(value: f64) -> String {
    if value.is_finite() {
        format!("{value}")
    } else {
        "0".to_owned()
    }
}

#[derive(Clone, Copy)]
enum ReferenceShape {
    OneDimensional,
    Rectangular,
}

impl ReferenceShape {
    fn accepts(self, rows: u32, cols: u32) -> bool {
        matches!(self, Self::Rectangular) || rows == 1 || cols == 1
    }
}

fn reference_inputs<'a>(
    formula: &str,
    workbook: &'a xlsx_model::Workbook,
    owner: &str,
    limit: usize,
    shape: ReferenceShape,
) -> Result<CacheInputs<'a>, ParseError> {
    resolve_reference_with(formula, workbook, owner, limit, shape, |sheet, at| {
        (
            sheet
                .cell(at)
                .map(|cell| cell.value.clone())
                .unwrap_or_default(),
            format_at(workbook, sheet, at),
        )
    })
}

/// The values of the cells `formula` names, row by row. `formula` is the text of the source file:
/// one area, looked up where the edits in `axes`, one entry for each sheet, moved it, or a
/// defined name for one. `owner` is the sheet an unqualified area is on, and `sheet_named` gives
/// the place a sheet of that file has now. Empty when the cells were deleted.
pub fn reference_values(
    formula: &str,
    workbook: &xlsx_model::Workbook,
    owner: xlsx_model::SheetId,
    axes: &[Option<crate::axis::SheetAxes>],
    sheet_named: impl Fn(&str) -> Option<usize>,
) -> Option<Vec<CellValue>> {
    let formula = formula.trim();
    let owner_name = &workbook.sheet(owner)?.name;
    let moved;
    let formula = if let Some(defined) = workbook.defined_name(owner, formula) {
        defined.formula.as_str()
    } else {
        let (name, area) = split_qualifier(formula)?;
        let (start, end) = parse_area(area)?;
        let index = match &name {
            Some(name) => sheet_named(name)?,
            None => owner.0 as usize,
        };
        let name = &workbook.sheets.get(index)?.name;
        let range = match axes.get(index).and_then(Option::as_ref) {
            Some(axes) => {
                let hull = |axis: &crate::axis::AxisMap, first: u32, last: u32| {
                    let ranges = axis.current_ranges(first..last + 1);
                    let first = ranges.iter().map(|range| range.start).min()?;
                    let last = ranges.iter().map(|range| range.end).max()? - 1;
                    Some((first, last))
                };
                let (Some((top, bottom)), Some((left, right))) = (
                    hull(&axes.rows, start.row, end.row),
                    hull(&axes.cols, start.col, end.col),
                ) else {
                    return Some(Vec::new());
                };
                CellRange::new(CellRef::new(top, left), CellRef::new(bottom, right))
            }
            None => CellRange::new(start, end),
        };
        moved = format!("'{}'!{}", name.replace('\'', "''"), range.to_a1());
        moved.as_str()
    };
    resolve_reference_with(
        formula,
        workbook,
        owner_name,
        MAX_CACHE_POINTS as usize,
        ReferenceShape::Rectangular,
        |sheet, at| {
            sheet
                .cell(at)
                .map(|cell| cell.value.clone())
                .unwrap_or_default()
        },
    )
    .ok()
}

fn format_at<'a>(
    workbook: &'a xlsx_model::Workbook,
    sheet: &xlsx_model::Sheet,
    at: CellRef,
) -> &'a str {
    let style = sheet.effective_style(at);
    match workbook.styles.resolved_format(style).number_format {
        FormatCode::Custom(code) => code,
        FormatCode::Builtin(id) => builtin_format_code(id).unwrap_or("General"),
    }
}

fn resolve_reference_with<'a, T>(
    formula: &str,
    workbook: &'a xlsx_model::Workbook,
    owner: &str,
    limit: usize,
    shape: ReferenceShape,
    mut read: impl FnMut(&'a xlsx_model::Sheet, CellRef) -> T,
) -> Result<Vec<T>, ParseError> {
    let trimmed = formula.trim();
    if trimmed.is_empty() || trimmed == ErrorValue::Ref.as_str() {
        return Ok(Vec::new());
    }
    let refused =
        |reason: &str| ParseError::UnsupportedEdit(format!("chart reference {trimmed} {reason}"));
    let (sheet_name, area) =
        split_qualifier(trimmed).ok_or_else(|| refused("is not a single same-workbook area"))?;
    let sheet_name = sheet_name.unwrap_or_else(|| owner.to_owned());
    let Some(sheet) = workbook
        .sheets
        .iter()
        .find(|sheet| sheet.name.eq_ignore_ascii_case(&sheet_name))
    else {
        return Err(refused("names a sheet this workbook does not hold"));
    };
    let (start, end) = parse_area(area).ok_or_else(|| refused("is not a cell range"))?;
    let (rows, cols) = (end.row - start.row + 1, end.col - start.col + 1);
    if !shape.accepts(rows, cols) {
        return Err(refused("spans more than one row and column"));
    }
    let count = u64::from(rows) * u64::from(cols);
    if count > limit as u64 {
        return Err(refused("would hold more points than a chart can carry"));
    }
    let mut values = Vec::with_capacity(count as usize);
    for row in start.row..=end.row {
        for col in start.col..=end.col {
            values.push(read(sheet, CellRef::new(row, col)));
        }
    }
    Ok(values)
}

/// Splits `Sheet!$A$1:$A$5` into its sheet name and its area. `None` when the
/// reference carries anything else: a union, an external book, a defined name.
/// A quoted sheet name may hold commas and parentheses; only what follows it
/// is checked for them.
fn split_qualifier(source: &str) -> Option<(Option<String>, &str)> {
    let expression = |text: &str| text.contains([',', '(', '[']);
    let local_sheet =
        |name: &str| !name.is_empty() && !name.contains([':', '[']) && !is_path_qualifier(name);
    let Some(rest) = source.strip_prefix('\'') else {
        if expression(source) {
            return None;
        }
        return match source.split_once('!') {
            Some((name, area)) if local_sheet(name) => Some((Some(name.to_owned()), area)),
            Some(_) => None,
            None => Some((None, source)),
        };
    };
    let mut name = String::new();
    let mut cursor = 0;
    let bytes = rest.as_bytes();
    while cursor < bytes.len() {
        if bytes[cursor] == b'\'' {
            if bytes.get(cursor + 1) == Some(&b'\'') {
                name.push('\'');
                cursor += 2;
                continue;
            }
            let area = rest.get(cursor + 1..)?.strip_prefix('!')?;
            return (local_sheet(&name) && !expression(area)).then_some((Some(name), area));
        }
        let character = rest[cursor..].chars().next()?;
        name.push(character);
        cursor += character.len_utf8();
    }
    None
}

/// `$A$1:$A$5` or `$A$1` as an inclusive corner pair.
pub(crate) fn parse_area(source: &str) -> Option<(CellRef, CellRef)> {
    let (start, end) = match source.split_once(':') {
        Some((start, end)) => (start, end),
        None => (source, source),
    };
    let start = CellRef::parse_a1(start).ok()?;
    let end = CellRef::parse_a1(end).ok()?;
    Some((
        CellRef::new(start.row.min(end.row), start.col.min(end.col)),
        CellRef::new(start.row.max(end.row), start.col.max(end.col)),
    ))
}

/// Write moved anchors back into their drawing part. A grid-anchored marker is
/// written whole — `col`, `colOff`, `row` and `rowOff` — so a two-cell anchor
/// may be re-placed and resized by moving its corners. An anchor whose kind,
/// `editAs` mode, one-cell extent or absolute position also changed is refused,
/// because none of that is written back.
///
/// With `axes`, every anchor no chart claims follows the sheet's row and column
/// edits too, by the rules chart anchors follow.
pub(crate) fn patch_drawing_anchors(
    part: &[u8],
    anchors: &[(usize, ChartAnchor)],
    axes: Option<&crate::axis::SheetAxes>,
    pictures: Option<&crate::write::pictures::Patch>,
) -> Result<Vec<u8>, ParseError> {
    let source = Part::decode(part)?;
    let root = source.tree()?;
    let indexed = anchor_elements(&root);
    let mut edits: Vec<Edit> = Vec::new();
    if !anchors.is_empty() {
        let authored = read_anchors(&root)?;
        for (index, anchor) in anchors {
            let (Some(element), Some(authored)) = (indexed.get(*index), authored.get(*index))
            else {
                return Err(ParseError::UnsupportedEdit(
                    "a chart anchor no longer exists in its drawing part".into(),
                ));
            };
            if !only_grid_position_moved(&authored.anchor, anchor) {
                return Err(ParseError::UnsupportedEdit(
                    "a chart anchor changed more than the grid position a save writes back".into(),
                ));
            }
            push_anchor_edits(element, anchor, &mut edits)?;
        }
    }
    if let Some(pictures) = pictures {
        for (&index, anchor) in &pictures.anchors {
            let element = indexed.get(index).ok_or_else(|| {
                ParseError::UnsupportedEdit("The picture is missing or has changed.".into())
            })?;
            let Some(anchor) = anchor else {
                edits.push((
                    source.element_range(element)?,
                    Replacement::Markup(String::new()),
                ));
                continue;
            };
            push_anchor_edits(element, anchor, &mut edits)?;
            if let ChartAnchor::OneCell { extent, .. } = anchor
                && let Some(ext) = element.child("ext")
            {
                let old = anchor_extent(Some(ext))?;
                if old == *extent {
                    continue;
                }
                let mut markup = source.element_markup(ext)?;
                if old.cx != extent.cx {
                    source.set_markup_attribute(ext, &mut markup, "cx", &extent.cx.to_string())?;
                }
                if old.cy != extent.cy {
                    source.set_markup_attribute(ext, &mut markup, "cy", &extent.cy.to_string())?;
                }
                edits.push((source.element_range(ext)?, Replacement::Markup(markup)));
            }
        }
        if !pictures.additions.is_empty() {
            let (span, xml) = if let Some(content) = root.splice_target() {
                (content.end..content.end, pictures.additions.clone())
            } else {
                (
                    source.element_range(&root)?,
                    source.element_with_content(&root, &pictures.additions)?,
                )
            };
            edits.push((span, Replacement::Markup(xml)));
        }
    }
    if let Some(axes) = axes {
        for (index, element) in indexed.iter().enumerate() {
            if holds_related_chart(element)
                || anchors.iter().any(|(claimed, _)| *claimed == index)
                || pictures.is_some_and(|patch| patch.anchors.contains_key(&index))
            {
                continue;
            }
            let authored = anchor_geometry(element)?;
            let moved = crate::drawing_anchors::followed(&authored, axes).ok_or_else(|| {
                ParseError::UnsupportedEdit("a drawing anchor would leave the grid".into())
            })?;
            if moved != authored {
                push_anchor_edits(element, &moved, &mut edits)?;
            }
        }
        for wrapper in root.child_elements().filter(|child| {
            child.is(
                crate::drawing_anchors::NS_MARKUP_COMPATIBILITY,
                "AlternateContent",
            )
        }) {
            for anchor in crate::drawing_anchors::alternate_anchors(wrapper)? {
                let authored = anchor_geometry(anchor)?;
                let moved = crate::drawing_anchors::followed(&authored, axes).ok_or_else(|| {
                    ParseError::UnsupportedEdit("a drawing anchor would leave the grid".into())
                })?;
                if moved != authored {
                    push_anchor_edits(anchor, &moved, &mut edits)?;
                }
            }
        }
    }
    if edits.is_empty() {
        return Ok(part.to_vec());
    }
    sort_by_shared(&mut edits, |(left, _), (right, _)| {
        left.start.cmp(&right.start)
    });
    source.splice(&edits)
}

fn push_anchor_edits(
    element: &Element,
    anchor: &ChartAnchor,
    edits: &mut Vec<Edit>,
) -> Result<(), ParseError> {
    match anchor {
        ChartAnchor::TwoCell { from, to, .. } => {
            push_cell_edits(element.child("from"), *from, edits)?;
            push_cell_edits(element.child("to"), *to, edits)?;
        }
        ChartAnchor::OneCell { from, .. } => {
            push_cell_edits(element.child("from"), *from, edits)?;
        }
        ChartAnchor::Absolute { .. } => {}
    }
    Ok(())
}

/// The anchor elements [`read_anchors`] modelled, in the same order, so an
/// index selects the same anchor in both.
fn anchor_elements(root: &Element) -> Vec<&Element> {
    if !root.is(NS_SPREADSHEET_DRAWING, "wsDr") {
        return Vec::new();
    }
    root.child_elements().filter(is_anchor).collect()
}

/// Whether the model's anchor differs from the authored one only in what
/// [`push_cell_edits`] writes: the markers, cell and offset alike. The corners
/// themselves are unconstrained, so a two-cell anchor may also have been
/// resized. What is refused is what no marker carries — a different anchor
/// kind, a different `editAs` mode, a one-cell extent (which lives in
/// `xdr:ext`) and an absolute position (which lives in attributes).
fn only_grid_position_moved(authored: &ChartAnchor, moved: &ChartAnchor) -> bool {
    match (authored, moved) {
        (
            ChartAnchor::TwoCell { edit_as, .. },
            ChartAnchor::TwoCell {
                edit_as: moved_edit_as,
                ..
            },
        ) => edit_as == moved_edit_as,
        (
            ChartAnchor::OneCell { extent, .. },
            ChartAnchor::OneCell {
                extent: moved_extent,
                ..
            },
        ) => extent == moved_extent,
        (ChartAnchor::Absolute { .. }, ChartAnchor::Absolute { .. }) => authored == moved,
        _ => false,
    }
}

/// Writes a moved marker back. A child the drawing already carries is patched
/// in place, so the rest of the part survives byte for byte. A drawing that
/// omitted `colOff`/`rowOff` — which [`child_number`] reads as zero — has no
/// span to splice a non-zero offset into, so the whole marker is regenerated
/// rather than dropping the offset silently.
fn push_cell_edits(
    element: Option<&Element>,
    cell: AnchorCell,
    out: &mut Vec<Edit>,
) -> Result<(), ParseError> {
    let Some(element) = element else {
        return Ok(());
    };
    let mut patches = Vec::new();
    let mut moved = false;
    let mut absent = false;
    for (local, value) in marker_values(cell) {
        let Some(child) = element.child(local) else {
            moved |= value != 0;
            absent |= value != 0;
            continue;
        };
        let authored = child
            .text_content()
            .trim()
            .parse::<i64>()
            .map_err(|_| ParseError::Malformed(format!("invalid chart anchor {local}")))?;
        if authored == value {
            continue;
        }
        moved = true;
        let span = child.splice_target().ok_or_else(|| {
            ParseError::UnsupportedEdit("a self-closing anchor marker cannot be moved".into())
        })?;
        patches.push((span, Replacement::Text(value.to_string())));
    }
    if !moved {
        return Ok(());
    }
    if absent {
        let span = element.splice_target().ok_or_else(|| {
            ParseError::UnsupportedEdit("a self-closing chart anchor cannot be moved".into())
        })?;
        out.push((span, Replacement::Markup(marker_markup(element, cell))));
        return Ok(());
    }
    out.append(&mut patches);
    Ok(())
}

/// The four elements `CT_Marker` sequences, in schema order.
fn marker_values(cell: AnchorCell) -> [(&'static str, i64); 4] {
    [
        ("col", i64::from(cell.col)),
        ("colOff", cell.col_off),
        ("row", i64::from(cell.row)),
        ("rowOff", cell.row_off),
    ]
}

/// A whole marker body in schema order, carrying the prefix the drawing binds
/// the marker itself with.
pub(crate) fn marker_markup(element: &Element, cell: AnchorCell) -> String {
    let prefix = element
        .name
        .rsplit_once(':')
        .map(|(prefix, _)| format!("{prefix}:"))
        .unwrap_or_default();
    marker_values(cell)
        .iter()
        .map(|(local, value)| format!("<{prefix}{local}>{value}</{prefix}{local}>"))
        .collect()
}

/// content types that carry workbook references in a chart vocabulary. the
/// style and colour-style parts under `xl/charts/` carry none.
pub(crate) const CHART_CONTENT_TYPES: [&str; 2] = [
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    "application/vnd.ms-office.chartex+xml",
];

/// A chart part in the package that the model does not fully cover: one no
/// sheet claims, one that is not a classic `c:chartSpace`, one carrying a
/// reference form the remapper cannot rewrite, or one whose cache sits beside
/// a reference this crate cannot rebuild it from. Structural edits that would
/// move what such a part names are refused, because nothing rewrites it.
///
/// Each part comes with the sheet an unqualified reference in it resolves
/// against: the one sheet claiming it, absent when no sheet or several do.
pub(crate) fn unmodelled_chart_parts(
    parts: &[(String, Vec<u8>)],
    content_types: &[PartContentType],
    workbook: &xlsx_model::Workbook,
) -> Result<Vec<UnmodelledChart>, ParseError> {
    let mut claims: std::collections::HashMap<&str, Vec<&str>> = std::collections::HashMap::new();
    for sheet in &workbook.sheets {
        for chart in &sheet.charts {
            claims
                .entry(normalize_part_path(&chart.part))
                .or_default()
                .push(sheet.name.as_str());
        }
    }
    let mut unmodelled = Vec::new();
    for (path, bytes) in parts {
        if !is_chart_part(path, content_types) {
            continue;
        }
        let owners = claims.get(normalize_part_path(path));
        let claimed = owners.is_some();
        if claimed {
            let root = parse_tree(bytes)?;
            if names_are_resolvable(&root)
                && !unsupported_reference_form(&root, 0)
                && !holds_an_unrebuildable_cache(&root)?
            {
                continue;
            }
        }
        unmodelled.push(UnmodelledChart {
            path: path.clone(),
            owner: owners
                .filter(|owners| owners.len() == 1)
                .map(|owners| owners[0].to_owned()),
            claimed,
        });
    }
    Ok(unmodelled)
}

/// A chart part no save rewrites, with the sheet its unqualified references
/// resolve against.
pub(crate) struct UnmodelledChart {
    pub(crate) path: String,
    pub(crate) owner: Option<String>,
    /// whether a sheet anchors it. A part nothing anchors is one this crate
    /// has not read the shape of, so what it names is not resolved from it.
    pub(crate) claimed: bool,
}

/// The areas a chart part names, or `None` when one of its references is not a
/// form this crate reads and every cell has to be assumed named. `owner` is the
/// sheet an unqualified reference resolves against.
pub(crate) fn chart_reference_areas(
    part: &[u8],
    owner: Option<&str>,
) -> Result<Option<Vec<(String, CellRef)>>, ParseError> {
    let root = parse_tree(part)?;
    if !names_are_resolvable(&root) || unreadable_reference_form(&root, 0) {
        return Ok(None);
    }
    let mut formulas = ref_sites(&root)?
        .into_iter()
        .map(|site| site.formula)
        .collect::<Vec<_>>();
    extension_reference_texts(&root, 0, &mut formulas);
    let mut areas = Vec::new();
    for formula in &formulas {
        let formula = formula.trim();
        if formula.is_empty()
            || formula == ErrorValue::Ref.as_str()
            || is_string_literal(formula)
            || is_external_area(formula)
        {
            continue;
        }
        let Some((qualifier, area)) = split_qualifier(formula) else {
            return Ok(None);
        };
        let Some(sheet) = qualifier.or_else(|| owner.map(str::to_owned)) else {
            return Ok(None);
        };
        if area == ErrorValue::Ref.as_str() {
            areas.push((sheet, CellRef::new(0, 0)));
            continue;
        }
        let Some((_, end)) = parse_area(area) else {
            return Ok(None);
        };
        areas.push((sheet, end));
    }
    Ok(Some(areas))
}

/// Whether a cache sits beside a reference this crate could not rebuild it
/// from. Such a reference survives a structural edit unchanged — a defined
/// name resolves somewhere else afterwards, and the remapper never touches the
/// literal formula — so the save would keep a cache holding pre-edit values.
fn holds_an_unrebuildable_cache(root: &Element) -> Result<bool, ParseError> {
    Ok(ref_sites(root)?.iter().any(|site| {
        site.cache.as_ref().is_some_and(|cache| {
            let shape = if cache.local == "multiLvlStrCache" {
                ReferenceShape::Rectangular
            } else {
                ReferenceShape::OneDimensional
            };
            !is_direct_range(&site.formula, shape)
        })
    }))
}

/// Whether a reference is a bounded contiguous area of the required shape.
fn is_direct_range(formula: &str, shape: ReferenceShape) -> bool {
    let trimmed = formula.trim();
    if trimmed.is_empty() || trimmed == ErrorValue::Ref.as_str() {
        return true;
    }
    let Some((_, area)) = split_qualifier(trimmed) else {
        return false;
    };
    let Some((start, end)) = parse_area(area) else {
        return false;
    };
    let (rows, cols) = (end.row - start.row + 1, end.col - start.col + 1);
    shape.accepts(rows, cols) && u64::from(rows) * u64::from(cols) <= u64::from(MAX_CACHE_POINTS)
}

fn normalize_part_path(path: &str) -> &str {
    path.trim_start_matches('/')
}

/// Whether a part holds a chart. Monotonic over the blanket veto the way
/// pivot discovery is: the conventional layout always answers, and conforming
/// typing may only add parts beside it. Typing that cannot be read must never
/// take a chart away, because a chart nobody looks at vetoes nothing.
fn is_chart_part(path: &str, content_types: &[PartContentType]) -> bool {
    let normalized = normalize_part_path(path).to_ascii_lowercase();
    (normalized.starts_with("xl/charts/chart")
        && normalized.ends_with(".xml")
        && !normalized.contains("/_rels/"))
        || content_types.iter().any(|part| {
            part.path == normalized
                && CHART_CONTENT_TYPES
                    .iter()
                    .any(|known| part.content_type.eq_ignore_ascii_case(known))
        })
}

/// Whether every anchor in a drawing claims at most one chart. The claim is
/// followed by taking the first `c:chart` descendant of an anchor, so a second
/// one lets two anchors swap which chart each is taken to hold — both still
/// claimed once, so nothing looks unknown, while an unqualified reference
/// resolves against the wrong sheet.
pub(crate) fn drawing_claims_are_unambiguous(root: &Element) -> bool {
    if !root.is(NS_SPREADSHEET_DRAWING, "wsDr") {
        return true;
    }
    root.child_elements()
        .filter(is_anchor)
        .all(|anchor| chart_claims(anchor, 0) <= 1)
}

/// How many claims an anchor could be read as carrying. A `c:chart` is one; so
/// is a second relationships-namespace `id` on it, since the claim is followed
/// by taking the first such attribute and either could answer.
fn chart_claims(element: &Element, depth: usize) -> usize {
    if depth > MAX_DEPTH {
        return usize::MAX;
    }
    let here = if element.is(NS_CHART, "chart") {
        element
            .attributes
            .iter()
            .filter(|attribute| {
                attribute.local_name() == "id"
                    && attribute.namespace.as_deref() == Some(NS_RELATIONSHIPS)
            })
            .count()
            .max(1)
    } else {
        0
    };
    here + element
        .child_elements()
        .map(|child| chart_claims(child, depth + 1))
        .sum::<usize>()
}

/// Whether a chart part carries a reference this crate cannot rewrite. Only a
/// classic `c:chartSpace` whose references are all `c:f` is covered; ChartEx,
/// pivot-sourced and externally-cached charts, and the `sqref` extension
/// references filtered series carry, are not.
/// [`unsupported_reference_form`] as the structural-edit guard reads it: the
/// 2012 extensions' `f` and `sqref` are no reason to assume every cell named,
/// since [`extension_reference_texts`] reads them as references of their own.
/// Nothing rewrites them, so an edit moving what they name is still refused.
fn unreadable_reference_form(element: &Element, depth: usize) -> bool {
    if depth == 0 && !element.is(NS_CHART, "chartSpace") {
        return true;
    }
    if depth > MAX_DEPTH {
        return true;
    }
    let extension =
        element.namespace() == Some(NS_CHART_2012) && matches!(element.local_name(), "f" | "sqref");
    let unsupported = !extension
        && (element.namespace() == Some(NS_CHART_EX)
            || element.local_name() == "sqref"
            || element.is(NS_CHART, "pivotSource")
            || element.is(NS_CHART, "externalData")
            || (element.local_name() == "f" && element.namespace() != Some(NS_CHART)));
    unsupported
        || element
            .child_elements()
            .any(|child| unreadable_reference_form(child, depth + 1))
}

/// The text of every 2012 extension `f` and `sqref`, each one reference.
fn extension_reference_texts(element: &Element, depth: usize, out: &mut Vec<String>) {
    if depth > MAX_DEPTH {
        return;
    }
    if element.namespace() == Some(NS_CHART_2012) && matches!(element.local_name(), "f" | "sqref") {
        out.push(element.text_content());
        return;
    }
    for child in element.child_elements() {
        extension_reference_texts(child, depth + 1, out);
    }
}

/// `"text"`, a doubled quote escaping one: series text written as a literal,
/// which names no cell.
fn is_string_literal(formula: &str) -> bool {
    formula.len() >= 2
        && formula.starts_with('"')
        && formula.ends_with('"')
        && !formula[1..formula.len() - 1]
            .replace("\"\"", "")
            .contains('"')
}

/// `[1]Sheet!$A$1` or `'[1]Sheet name'!$A$1`: an area in another workbook,
/// which names no sheet of this one.
fn is_external_area(formula: &str) -> bool {
    let (quoted, body) = match formula.strip_prefix('\'') {
        Some(rest) => (true, rest),
        None => (false, formula),
    };
    let Some((index, rest)) = body.strip_prefix('[').and_then(|body| body.split_once(']')) else {
        return false;
    };
    if index.is_empty() || !index.bytes().all(|byte| byte.is_ascii_digit()) {
        return false;
    }
    let local = if quoted {
        format!("'{rest}")
    } else {
        rest.to_owned()
    };
    matches!(split_qualifier(&local), Some((Some(_), area)) if parse_area(area).is_some())
}

fn unsupported_reference_form(element: &Element, depth: usize) -> bool {
    if depth == 0 && !element.is(NS_CHART, "chartSpace") {
        return true;
    }
    if depth > MAX_DEPTH {
        return true;
    }
    let unsupported = element.namespace() == Some(NS_CHART_EX)
        || element.local_name() == "sqref"
        || element.is(NS_CHART, "pivotSource")
        || element.is(NS_CHART, "externalData")
        || (element.local_name() == "f" && element.namespace() != Some(NS_CHART));
    unsupported
        || element
            .child_elements()
            .any(|child| unsupported_reference_form(child, depth + 1))
}

pub(crate) fn relationship_part_path(path: &str) -> String {
    match path.rsplit_once('/') {
        Some((directory, file)) => format!("{directory}/_rels/{file}.rels"),
        None => format!("_rels/{path}.rels"),
    }
}

pub(crate) fn directory_of(path: &str) -> &str {
    path.rsplit_once('/')
        .map(|(directory, _)| directory)
        .unwrap_or("")
}

pub(crate) fn type_is(kind: &str, suffix: &str) -> bool {
    kind.rsplit('/').next() == Some(suffix)
}

fn relationship_target<'a>(
    rels: &'a [(String, String, String)],
    id: &str,
    suffix: &str,
) -> Option<&'a str> {
    rels.iter()
        .find(|(rel_id, kind, _)| rel_id == id && type_is(kind, suffix))
        .map(|(_, _, target)| target.as_str())
}

/// `(Id, Type, Target)` for every internal relationship in a `.rels` part. The
/// `.rels` vocabulary has one element name, so an undeclared namespace is read
/// rather than treated as a different part shape.
pub(crate) fn parse_relationships(
    data: &[u8],
) -> Result<Vec<(String, String, String)>, ParseError> {
    Ok(relationships_of(&parse_tree(data)?))
}

/// [`parse_relationships`] over an already parsed `.rels` root.
pub(crate) fn relationships_of(root: &Element) -> Vec<(String, String, String)> {
    root.child_elements()
        .filter(|child| {
            child.local_name() == "Relationship"
                && matches!(child.namespace(), None | Some(NS_PACKAGE_RELATIONSHIPS))
        })
        .filter(|child| {
            !child
                .attribute_local("TargetMode")
                .is_some_and(|mode| mode.eq_ignore_ascii_case("external"))
        })
        .filter_map(|child| {
            Some((
                child.attribute_local("Id")?.to_owned(),
                child.attribute_local("Type").unwrap_or_default().to_owned(),
                child.attribute_local("Target")?.to_owned(),
            ))
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use ooxml_drawingml::chart::{
        ChartFill, ChartManualLayout, ChartShapeRun, ChartTextProperties, ChartUserShapeAnchor,
    };

    fn user_shapes_with(content: &str) -> Vec<ChartUserShape> {
        let part = format!(
            r#"<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing">
              <cdr:relSizeAnchor>
                <cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from>
                <cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to>
                {content}
              </cdr:relSizeAnchor>
            </c:userShapes>"#
        );
        chart_user_shapes(part.as_bytes(), &Theme::default())
    }

    #[test]
    fn user_shape_background_fill_indices_need_a_theme_fill_list() {
        for index in [1000, 1001] {
            let shapes = user_shapes_with(&format!(
                r#"<cdr:sp><cdr:style>
                  <a:fillRef idx="{index}"><a:schemeClr val="accent1"/></a:fillRef>
                </cdr:style></cdr:sp>"#
            ));
            assert_eq!(shapes.len(), 1);
            assert_eq!(shapes[0].fill, None);
        }
    }

    #[test]
    fn a_user_shape_group_can_use_only_its_child_transform() {
        let shapes = user_shapes_with(
            r#"<cdr:grpSp>
              <cdr:grpSpPr><a:xfrm>
                <a:chOff x="100" y="200"/><a:chExt cx="200" cy="100"/>
              </a:xfrm></cdr:grpSpPr>
              <cdr:sp><cdr:spPr><a:xfrm>
                <a:off x="150" y="250"/><a:ext cx="100" cy="25"/>
              </a:xfrm></cdr:spPr></cdr:sp>
            </cdr:grpSp>
            <cdr:grpSp>
              <cdr:grpSpPr><a:xfrm/></cdr:grpSpPr>
              <cdr:sp/>
            </cdr:grpSp>"#,
        );
        assert_eq!(shapes.len(), 1);
        assert_eq!(
            shapes[0].bounds,
            Some(ChartManualLayout {
                x: 0.25,
                y: 0.5,
                w: 0.5,
                h: 0.25,
            })
        );
    }

    #[test]
    fn user_shape_paragraphs_inherit_list_alignment() {
        let shapes = user_shapes_with(
            r#"<cdr:sp><cdr:txBody>
              <a:lstStyle><a:defPPr algn="l"/><a:lvl1pPr algn="ctr"/></a:lstStyle>
              <a:p><a:r><a:t>Centered</a:t></a:r></a:p>
              <a:p><a:pPr algn="r"/><a:r><a:t>Right</a:t></a:r></a:p>
              <a:p><a:pPr lvl="1"/><a:r><a:t>Left</a:t></a:r></a:p>
            </cdr:txBody></cdr:sp>"#,
        );
        let paragraphs = &shapes[0].text.as_ref().unwrap().paragraphs;
        assert_eq!(paragraphs[0].align.as_deref(), Some("ctr"));
        assert_eq!(paragraphs[1].align.as_deref(), Some("r"));
        assert_eq!(paragraphs[2].align.as_deref(), Some("l"));
    }

    #[test]
    fn user_shape_text_stops_at_its_character_budget() {
        let lines = "line\n".repeat(10_000);
        let shapes = user_shapes_with(&format!(
            r#"<cdr:sp><cdr:txBody>
              <a:p><a:r><a:t>{lines}</a:t></a:r><a:br/><a:r><a:t>more</a:t></a:r></a:p>
              <a:p><a:r><a:t>after</a:t></a:r></a:p>
            </cdr:txBody></cdr:sp>"#
        ));
        let paragraphs = &shapes[0].text.as_ref().unwrap().paragraphs;
        let chars: usize = paragraphs
            .iter()
            .flat_map(|paragraph| &paragraph.runs)
            .map(|run| run.text.chars().count())
            .sum();
        assert_eq!(chars, 8_192);
        assert!(paragraphs[0].runs[0].text.starts_with("line\nline\n"));
    }

    #[test]
    fn user_shape_paragraphs_inherit_run_properties_for_their_list_level() {
        let shapes = user_shapes_with(
            r#"<cdr:sp><cdr:txBody>
              <a:lstStyle>
                <a:defPPr><a:defRPr i="1"/></a:defPPr>
                <a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr>
                <a:lvl2pPr><a:defRPr sz="900"/></a:lvl2pPr>
              </a:lstStyle>
              <a:p><a:pPr lvl="1"/><a:r><a:t>Second level</a:t></a:r></a:p>
            </cdr:txBody></cdr:sp>"#,
        );
        let run = &shapes[0].text.as_ref().unwrap().paragraphs[0].runs[0];
        assert_eq!(run.style.size_pt, Some(9.0));
        assert_eq!(run.style.italic, Some(true));
    }

    #[test]
    fn user_shapes_read_their_anchors_groups_text_and_theme_colours() {
        let part = br#"<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing">
          <cdr:relSizeAnchor>
            <cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.8</cdr:y></cdr:from>
            <cdr:to><cdr:x>0.3</cdr:x><cdr:y>0.9</cdr:y></cdr:to>
            <cdr:sp macro="" textlink="Data!$A$1">
              <cdr:nvSpPr><cdr:cNvPr id="2" name="TextBox 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr>
              <cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></cdr:spPr>
              <cdr:txBody>
                <a:bodyPr wrap="square" lIns="0" anchor="ctr"/>
                <a:lstStyle><a:lvl1pPr><a:defRPr sz="1100"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></a:lstStyle>
                <a:p><a:pPr algn="ctr"/><a:fld id="{1}" type="TxLink"><a:rPr sz="1200" b="1">
                  <a:solidFill><a:schemeClr val="bg1"><a:lumMod val="85000"/></a:schemeClr></a:solidFill>
                </a:rPr><a:pPr/><a:t>Low</a:t></a:fld><a:br/><a:r><a:t>end</a:t></a:r></a:p>
              </cdr:txBody>
            </cdr:sp>
          </cdr:relSizeAnchor>
          <cdr:absSizeAnchor>
            <cdr:from><cdr:x>0.5</cdr:x><cdr:y>0.5</cdr:y></cdr:from>
            <cdr:ext cx="952500" cy="476250"/>
            <cdr:grpSp>
              <cdr:nvGrpSpPr><cdr:cNvPr id="3" name="Group"/><cdr:cNvGrpSpPr/></cdr:nvGrpSpPr>
              <cdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200" cy="200"/>
                <a:chOff x="100" y="100"/><a:chExt cx="100" cy="100"/></a:xfrm></cdr:grpSpPr>
              <cdr:sp>
                <cdr:spPr><a:xfrm><a:off x="150" y="100"/><a:ext cx="50" cy="25"/></a:xfrm>
                  <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></cdr:spPr>
                <cdr:style>
                  <a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>
                  <a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef>
                  <a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>
                  <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
                </cdr:style>
              </cdr:sp>
            </cdr:grpSp>
          </cdr:absSizeAnchor>
          <cdr:relSizeAnchor>
            <cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from>
            <cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to>
            <cdr:pic/>
          </cdr:relSizeAnchor>
        </c:userShapes>"#;
        let shapes = chart_user_shapes(part, &Theme::default());
        assert_eq!(shapes.len(), 2);

        let label = &shapes[0];
        assert_eq!(
            label.anchor,
            ChartUserShapeAnchor::Relative {
                x: 0.1,
                y: 0.8,
                to_x: 0.3,
                to_y: 0.9
            }
        );
        assert_eq!(label.fill, Some(ChartFill::None));
        let text = label.text.as_ref().unwrap();
        assert_eq!(text.anchor.as_deref(), Some("ctr"));
        assert_eq!(text.insets_emu, [0.0, 45_720.0, 91_440.0, 45_720.0]);
        let paragraph = &text.paragraphs[0];
        assert_eq!(paragraph.align.as_deref(), Some("ctr"));
        let base = ChartTextProperties {
            size_pt: Some(11.0),
            ..ChartTextProperties::default()
        };
        assert_eq!(
            paragraph.runs,
            [
                ChartShapeRun {
                    text: "Low".to_owned(),
                    style: ChartTextProperties {
                        size_pt: Some(12.0),
                        bold: Some(true),
                        color: Some("#D9D9D9".to_owned()),
                        ..ChartTextProperties::default()
                    },
                    formula: None,
                },
                ChartShapeRun {
                    text: "\n".to_owned(),
                    style: base.clone(),
                    formula: None,
                },
                ChartShapeRun {
                    text: "end".to_owned(),
                    style: base,
                    formula: None,
                },
            ]
        );

        let grouped = &shapes[1];
        assert_eq!(
            grouped.anchor,
            ChartUserShapeAnchor::Absolute {
                x: 0.5,
                y: 0.5,
                cx_emu: 952_500.0,
                cy_emu: 476_250.0
            }
        );
        assert_eq!(
            grouped.bounds,
            Some(ChartManualLayout {
                x: 0.5,
                y: 0.0,
                w: 0.5,
                h: 0.25
            })
        );
        assert_eq!(grouped.geometry.as_deref(), Some("ellipse"));
        assert_eq!(
            grouped.fill,
            Some(ChartFill::Solid {
                color: "#ED7D31".to_owned()
            })
        );
        assert_eq!(
            grouped.line.as_ref().and_then(|line| line.color.as_deref()),
            Some("#4472C4")
        );
    }

    #[test]
    fn a_user_shapes_reference_requires_a_matching_relationship_type() {
        let chart = br#"<c:chartSpace
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <c:userShapes rel:id="rId2"/>
        </c:chartSpace>"#;
        let rels = br#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId2" Target="../drawings/drawing2.xml"
Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes"/>
        </Relationships>"#;
        assert_eq!(
            chart_user_shapes_path("/xl/charts/chart1.xml", chart, rels).as_deref(),
            Some("xl/drawings/drawing2.xml")
        );
        let rels = br#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Target="../drawings/drawing2.xml"
Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes"/>
            <Relationship Id="rId2" Target="colors1.xml"
              Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"/>
        </Relationships>"#;
        assert_eq!(
            chart_user_shapes_path("xl/charts/chart1.xml", chart, rels),
            None
        );
    }

    #[test]
    fn chart_path_qualifiers_never_reach_local_sheet_lookup() {
        for name in [r"\\server\Books\Data.xlsx", "/share/Data.xlsx"] {
            let workbook = xlsx_model::Workbook {
                sheets: vec![xlsx_model::Sheet::new(name)],
                ..Default::default()
            };
            for formula in [format!("'{name}'!$A$1:$A$3"), format!("{name}!$A$1:$A$3")] {
                let result: Result<Vec<()>, _> = resolve_reference_with(
                    &formula,
                    &workbook,
                    name,
                    10,
                    ReferenceShape::OneDimensional,
                    |_, _| panic!("read a local cell for {formula}"),
                );
                assert!(matches!(result, Err(ParseError::UnsupportedEdit(message))
                        if message.ends_with("is not a single same-workbook area")));
            }
        }
    }
}
