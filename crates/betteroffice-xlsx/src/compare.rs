//! Compares two workbooks into proposals on the original.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use ooxml_edit::{EditFailureCode, MAX_PENDING_PROPOSALS, MAX_PROPOSAL_EDITS};
use serde::Serialize;
use xlsx_model::{CellRef, FormatCode, SheetId, Workbook as WorkbookModel};

use crate::{
    CalculationOptions, Error, NumberFormatMutation, ProposalEditInput, ProposalRequest, Result,
    Workbook,
};

const MIB: usize = 1024 * 1024;

/// Every bound a comparison enforces. The defaults are the largest values allowed; callers may
/// tighten them.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CompareLimits {
    /// Bytes of each input package.
    pub max_input_bytes: usize,
    /// Stored cells of each input, every sheet counted.
    pub max_cells: usize,
    /// Changed cells.
    pub max_changes: usize,
    /// Proposals registered on the result.
    pub max_proposals: usize,
    /// Diagnostics kept; the rest are counted in `diagnostics_truncated`.
    pub max_diagnostics: usize,
}

const CEILINGS: CompareLimits = CompareLimits {
    max_input_bytes: 32 * MIB,
    max_cells: 1_000_000,
    max_changes: MAX_PENDING_PROPOSALS * MAX_PROPOSAL_EDITS,
    max_proposals: MAX_PENDING_PROPOSALS,
    max_diagnostics: 256,
};

impl Default for CompareLimits {
    fn default() -> Self {
        CEILINGS
    }
}

impl CompareLimits {
    fn validate(&self) -> Result<()> {
        let fields = [
            (
                "maxInputBytes",
                self.max_input_bytes,
                CEILINGS.max_input_bytes,
            ),
            ("maxCells", self.max_cells, CEILINGS.max_cells),
            ("maxChanges", self.max_changes, CEILINGS.max_changes),
            ("maxProposals", self.max_proposals, CEILINGS.max_proposals),
            (
                "maxDiagnostics",
                self.max_diagnostics,
                CEILINGS.max_diagnostics,
            ),
        ];
        for (name, value, ceiling) in fields {
            if value == 0 || value > ceiling {
                return Err(Error::InvalidRequest(format!(
                    "limits.{name} must be 1 to {ceiling}"
                )));
            }
        }
        Ok(())
    }
}

/// How [`compare_xlsx`] attributes and bounds a comparison.
#[derive(Clone, Debug, PartialEq)]
#[non_exhaustive]
pub struct CompareOptions {
    /// The `agent_id` of every proposal. Must not be blank or contain control characters.
    pub author: String,
    /// The note of every proposal.
    pub note: Option<String>,
    /// Also propose number format differences. On by default.
    pub number_formats: bool,
    /// The calculation the proposals preview with.
    pub calculation: CalculationOptions,
    pub limits: CompareLimits,
}

impl CompareOptions {
    pub fn new(author: impl Into<String>) -> Self {
        Self {
            author: author.into(),
            note: None,
            number_formats: true,
            calculation: CalculationOptions::default(),
            limits: CompareLimits::default(),
        }
    }
}

/// A difference the cell proposals do not carry. Sheets are named as in the original unless
/// only the revised workbook has them.
#[derive(Clone, Debug, Eq, PartialEq, Serialize)]
#[serde(
    tag = "code",
    rename_all = "kebab-case",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum CompareDiagnostic {
    SheetAdded {
        sheet: String,
        index: usize,
    },
    SheetRemoved {
        sheet: String,
        index: usize,
    },
    /// An unmatched sheet of each workbook at the same position; its cells are not compared.
    SheetRenamed {
        from: String,
        to: String,
        index: usize,
    },
    SheetOrderChanged {
        sheets: Vec<String>,
    },
    /// Rows whose content moved to another row, as inserted or deleted rows do. The cell
    /// proposals still reproduce the revised inputs, but not as a row operation.
    RowsShifted {
        sheet: String,
        rows: usize,
    },
    ColumnsShifted {
        sheet: String,
        columns: usize,
    },
    MergedCellsChanged {
        sheet: String,
    },
    HyperlinksChanged {
        sheet: String,
    },
    /// Charts added, removed, moved, re-pointed or changed in their part XML; cached values
    /// are ignored.
    ChartsChanged {
        sheet: String,
        original: usize,
        revised: usize,
    },
    DefinedNamesChanged {
        names: Vec<String>,
    },
    /// A changed cell the workbook refuses to propose, such as a locked cell.
    CellRefused {
        sheet: String,
        cell: String,
        message: String,
    },
}

/// The original workbook with the differences registered as pending proposals.
pub struct XlsxCompare {
    pub workbook: Workbook,
    /// Ids of the proposals the comparison registered, in sheet and row order.
    pub proposals: Vec<String>,
    pub diagnostics: Vec<CompareDiagnostic>,
    /// Diagnostics dropped past `limits.max_diagnostics`.
    pub diagnostics_truncated: usize,
}

struct Diagnostics {
    kept: Vec<CompareDiagnostic>,
    dropped: usize,
    max: usize,
}

impl Diagnostics {
    fn push(&mut self, diagnostic: CompareDiagnostic) {
        if self.kept.len() < self.max {
            self.kept.push(diagnostic);
        } else {
            self.dropped += 1;
        }
    }
}

fn limit_exceeded(name: &str, message: String) -> Error {
    Error::Refused {
        code: EditFailureCode::LimitExceeded,
        message: format!("limits.{name}: {message}"),
    }
}

fn validate_author(author: &str) -> Result<()> {
    if author.trim().is_empty() || author.chars().any(char::is_control) {
        return Err(Error::InvalidRequest(
            "author must not be blank or contain control characters".into(),
        ));
    }
    Ok(())
}

/// The code of the builtin Text number format, under which input stays text.
const TEXT_FORMAT: &str = "@";

/// Packs each cell's edits into proposals of at most [`MAX_PROPOSAL_EDITS`], never splitting a cell.
fn pack(cells: Vec<Vec<ProposalEditInput>>) -> Vec<Vec<Vec<ProposalEditInput>>> {
    let mut chunks: Vec<Vec<Vec<ProposalEditInput>>> = Vec::new();
    let mut size = 0;
    for cell in cells {
        if chunks.is_empty() || size + cell.len() > MAX_PROPOSAL_EDITS {
            chunks.push(Vec::new());
            size = 0;
        }
        size += cell.len();
        chunks.last_mut().expect("a chunk was pushed").push(cell);
    }
    chunks
}

/// One stored cell's comparable state.
#[derive(Clone, Debug, Eq, PartialEq)]
struct CellInput {
    input: String,
    format: String,
}

fn format_code(model: &WorkbookModel, sheet: SheetId, cell: CellRef) -> String {
    let style = model
        .sheet(sheet)
        .and_then(|sheet| sheet.effective_style(cell))
        .unwrap_or(0);
    match model.styles.format_code_for(style) {
        FormatCode::Custom(code) => code.to_owned(),
        FormatCode::Builtin(id) => xlsx_model::numfmt::builtin_format_code(id)
            .map_or_else(|| format!("#builtin:{id}"), str::to_owned),
    }
}

fn format_mutation(model: &WorkbookModel, sheet: SheetId, cell: CellRef) -> NumberFormatMutation {
    let style = model
        .sheet(sheet)
        .and_then(|sheet| sheet.effective_style(cell))
        .unwrap_or(0);
    match model.styles.format_code_for(style) {
        FormatCode::Builtin(0) => NumberFormatMutation::Automatic,
        FormatCode::Custom(code) => NumberFormatMutation::Custom {
            pattern: code.to_owned(),
        },
        FormatCode::Builtin(id) => xlsx_model::numfmt::builtin_format_code(id).map_or(
            NumberFormatMutation::Automatic,
            |code| NumberFormatMutation::Custom {
                pattern: code.to_owned(),
            },
        ),
    }
}

fn sheet_inputs(workbook: &Workbook, sheet: SheetId) -> Result<BTreeMap<(u32, u32), CellInput>> {
    let model = workbook.model();
    let stored = model.sheet(sheet).ok_or(Error::SheetOutOfRange(sheet))?;
    let mut inputs = BTreeMap::new();
    for (at, _) in stored.iter_cells() {
        inputs.insert(
            (at.row, at.col),
            CellInput {
                input: workbook.cell(sheet, at)?.input,
                format: format_code(model, sheet, at),
            },
        );
    }
    Ok(inputs)
}

fn count_cells(workbook: &Workbook, which: &str, max: usize) -> Result<()> {
    let mut total = 0usize;
    for sheet in &workbook.model().sheets {
        total += sheet.iter_cells().take(max + 1).count();
        if total > max {
            return Err(limit_exceeded(
                "maxCells",
                format!("the {which} workbook stores more than {max} cells"),
            ));
        }
    }
    Ok(())
}

/// Lines (rows or columns) of non-empty inputs whose content sits at another line in `revised`.
fn shifted_lines(
    original: &BTreeMap<(u32, u32), CellInput>,
    revised: &BTreeMap<(u32, u32), CellInput>,
    by_column: bool,
) -> usize {
    fn signatures(
        cells: &BTreeMap<(u32, u32), CellInput>,
        by_column: bool,
    ) -> BTreeMap<u32, Vec<(u32, &str)>> {
        let mut lines: BTreeMap<u32, Vec<(u32, &str)>> = BTreeMap::new();
        for (&(row, col), cell) in cells {
            if cell.input.is_empty() {
                continue;
            }
            let (line, position) = if by_column { (col, row) } else { (row, col) };
            lines
                .entry(line)
                .or_default()
                .push((position, cell.input.as_str()));
        }
        for line in lines.values_mut() {
            line.sort_unstable();
        }
        lines
    }
    fn unique<'a>(
        lines: &'a BTreeMap<u32, Vec<(u32, &'a str)>>,
    ) -> HashMap<&'a [(u32, &'a str)], Option<u32>> {
        let mut seen: HashMap<&[(u32, &str)], Option<u32>> = HashMap::new();
        for (&line, signature) in lines {
            seen.entry(signature.as_slice())
                .and_modify(|at| *at = None)
                .or_insert(Some(line));
        }
        seen
    }
    let before = signatures(original, by_column);
    let after = signatures(revised, by_column);
    let before_unique = unique(&before);
    let after_unique = unique(&after);
    before
        .iter()
        .filter(|(line, signature)| {
            after.get(line) != Some(signature)
                && before_unique.get(signature.as_slice()) == Some(&Some(**line))
                && matches!(
                    after_unique.get(signature.as_slice()),
                    Some(Some(at)) if at != *line
                )
        })
        .count()
}

struct SheetPair {
    original: SheetId,
    revised: SheetId,
}

fn match_sheets(
    original: &WorkbookModel,
    revised: &WorkbookModel,
    diagnostics: &mut Diagnostics,
) -> Vec<SheetPair> {
    let mut pairs = Vec::new();
    let mut matched_revised = BTreeSet::new();
    let mut unmatched_original = Vec::new();
    for (index, sheet) in original.sheets.iter().enumerate() {
        match revised.sheet_by_name(&sheet.name) {
            Some((id, _)) if matched_revised.insert(id.0) => pairs.push(SheetPair {
                original: SheetId(index as u32),
                revised: id,
            }),
            _ => unmatched_original.push(index),
        }
    }
    let unmatched_revised: Vec<usize> = (0..revised.sheets.len())
        .filter(|index| !matched_revised.contains(&(*index as u32)))
        .collect();
    let renamed: BTreeSet<usize> = unmatched_original
        .iter()
        .copied()
        .filter(|index| unmatched_revised.contains(index))
        .collect();
    for index in unmatched_original {
        let from = original.sheets[index].name.clone();
        if renamed.contains(&index) {
            diagnostics.push(CompareDiagnostic::SheetRenamed {
                from,
                to: revised.sheets[index].name.clone(),
                index,
            });
        } else {
            diagnostics.push(CompareDiagnostic::SheetRemoved { sheet: from, index });
        }
    }
    for index in unmatched_revised {
        if !renamed.contains(&index) {
            diagnostics.push(CompareDiagnostic::SheetAdded {
                sheet: revised.sheets[index].name.clone(),
                index,
            });
        }
    }
    let order: Vec<u32> = pairs.iter().map(|pair| pair.revised.0).collect();
    if order.windows(2).any(|pair| pair[0] > pair[1]) {
        let mut moved: Vec<&SheetPair> = pairs.iter().collect();
        moved.sort_by_key(|pair| pair.revised.0);
        diagnostics.push(CompareDiagnostic::SheetOrderChanged {
            sheets: moved
                .into_iter()
                .map(|pair| original.sheets[pair.original.0 as usize].name.clone())
                .collect(),
        });
    }
    pairs
}

fn defined_names(original: &WorkbookModel, revised: &WorkbookModel, diagnostics: &mut Diagnostics) {
    let entries = |model: &WorkbookModel| -> BTreeMap<(String, Option<String>), String> {
        model
            .defined_names
            .iter()
            .map(|name| {
                let scope = name
                    .local_sheet
                    .and_then(|sheet| model.sheet(sheet))
                    .map(|sheet| sheet.name.to_lowercase());
                ((name.name.to_lowercase(), scope), name.formula.clone())
            })
            .collect()
    };
    let before = entries(original);
    let after = entries(revised);
    let names: BTreeSet<String> = before
        .iter()
        .filter(|(key, formula)| after.get(*key) != Some(*formula))
        .chain(
            after
                .iter()
                .filter(|(key, formula)| before.get(*key) != Some(*formula)),
        )
        .map(|((name, _), _)| name.clone())
        .collect();
    if !names.is_empty() {
        diagnostics.push(CompareDiagnostic::DefinedNamesChanged {
            names: names.into_iter().collect(),
        });
    }
}

/// Chart part XML by package path, with the cached values that follow cell data removed.
type ChartParts = HashMap<String, Vec<u8>>;

const NS_CHART: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/chart";

/// The chart XML re-encoded without the chart-namespace caches the chart reader refreshes.
fn without_caches(xml: &[u8]) -> std::result::Result<Vec<u8>, String> {
    use quick_xml::events::Event;
    use quick_xml::name::ResolveResult;

    let is_cache = |namespace: &ResolveResult<'_>, local: &[u8]| {
        matches!(namespace, ResolveResult::Bound(ns) if ns.as_ref() == NS_CHART)
            && matches!(local, b"numCache" | b"strCache" | b"multiLvlStrCache")
    };
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let mut writer = quick_xml::Writer::new(Vec::with_capacity(xml.len()));
    loop {
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| error.to_string())?;
        match event {
            Event::Eof => return Ok(writer.into_inner()),
            Event::Start(element) if is_cache(&namespace, element.local_name().as_ref()) => {
                reader
                    .read_to_end(element.name())
                    .map_err(|error| error.to_string())?;
            }
            Event::Empty(element) if is_cache(&namespace, element.local_name().as_ref()) => {}
            event => writer
                .write_event(event)
                .map_err(|error| error.to_string())?,
        }
    }
}

fn chart_parts(bytes: &[u8], model: &WorkbookModel) -> Result<ChartParts> {
    let wanted: BTreeSet<&str> = model
        .sheets
        .iter()
        .flat_map(|sheet| sheet.charts.iter().map(|chart| chart.part.as_str()))
        .collect();
    if wanted.is_empty() {
        return Ok(HashMap::new());
    }
    let parts = ooxml_opc::unzip_parts_where(bytes, u64::MAX, |name| {
        wanted.contains(name.trim_start_matches('/'))
    })
    .map_err(Error::Package)?;
    Ok(parts
        .into_iter()
        .map(|(name, bytes)| {
            let stripped = without_caches(&bytes).unwrap_or(bytes);
            (name.trim_start_matches('/').to_owned(), stripped)
        })
        .collect())
}

fn sheet_structure(
    (original, original_charts): (&WorkbookModel, &ChartParts),
    (revised, revised_charts): (&WorkbookModel, &ChartParts),
    pair: &SheetPair,
    diagnostics: &mut Diagnostics,
) {
    let (Some(before), Some(after)) = (original.sheet(pair.original), revised.sheet(pair.revised))
    else {
        return;
    };
    let sheet = before.name.clone();
    let mut merges_before = before.merges.clone();
    let mut merges_after = after.merges.clone();
    let key = |range: &xlsx_model::CellRange| {
        (
            range.start.row,
            range.start.col,
            range.end.row,
            range.end.col,
        )
    };
    merges_before.sort_by_key(key);
    merges_after.sort_by_key(key);
    if merges_before != merges_after {
        diagnostics.push(CompareDiagnostic::MergedCellsChanged {
            sheet: sheet.clone(),
        });
    }
    let links = |sheet: &xlsx_model::Sheet| {
        let mut links: Vec<_> = sheet
            .hyperlinks
            .iter()
            .map(|link| {
                (
                    key(&link.range),
                    link.external_target.clone(),
                    link.location.clone(),
                )
            })
            .collect();
        links.sort();
        links
    };
    if links(before) != links(after) {
        diagnostics.push(CompareDiagnostic::HyperlinksChanged {
            sheet: sheet.clone(),
        });
    }
    let charts = |sheet: &xlsx_model::Sheet, parts: &ChartParts| {
        sheet
            .charts
            .iter()
            .map(|chart| {
                (
                    format!("{:?} {:?}", chart.anchor, chart.refs),
                    parts.get(&chart.part).cloned(),
                )
            })
            .collect::<Vec<_>>()
    };
    if charts(before, original_charts) != charts(after, revised_charts) {
        diagnostics.push(CompareDiagnostic::ChartsChanged {
            sheet,
            original: before.charts.len(),
            revised: after.charts.len(),
        });
    }
}

/// Opens `original`, compares every sheet `revised` has under the same name, and registers the
/// cell input differences as proposals by `options.author`, at most
/// [`MAX_PROPOSAL_EDITS`] edits each and one sheet per proposal. A cell whose input and number
/// format both change sets the format first, unless the revised format is Text, so it keeps the
/// revised type. Differences cells cannot carry are diagnostics. Proposals that read each
/// other's cells are accepted with `force`.
pub fn compare_xlsx(
    original: &[u8],
    revised: &[u8],
    options: &CompareOptions,
) -> Result<XlsxCompare> {
    validate_author(&options.author)?;
    options.limits.validate()?;
    let limits = options.limits;
    for (which, bytes) in [("original", original), ("revised", revised)] {
        if bytes.len() > limits.max_input_bytes {
            return Err(limit_exceeded(
                "maxInputBytes",
                format!(
                    "the {which} package is {} bytes, more than {}",
                    bytes.len(),
                    limits.max_input_bytes
                ),
            ));
        }
    }
    let mut workbook = Workbook::open(original)?;
    let other = Workbook::open_for_read(revised)?;
    count_cells(&workbook, "original", limits.max_cells)?;
    count_cells(&other, "revised", limits.max_cells)?;

    let mut diagnostics = Diagnostics {
        kept: Vec::new(),
        dropped: 0,
        max: limits.max_diagnostics,
    };
    let pairs = match_sheets(workbook.model(), other.model(), &mut diagnostics);
    let original_charts = chart_parts(original, workbook.model())?;
    let revised_charts = chart_parts(revised, other.model())?;
    defined_names(workbook.model(), other.model(), &mut diagnostics);

    let mut sheets = Vec::new();
    let mut changes = 0usize;
    for pair in &pairs {
        sheet_structure(
            (workbook.model(), &original_charts),
            (other.model(), &revised_charts),
            pair,
            &mut diagnostics,
        );
        let before = sheet_inputs(&workbook, pair.original)?;
        let after = sheet_inputs(&other, pair.revised)?;
        let name = workbook.model().sheets[pair.original.0 as usize]
            .name
            .clone();
        let rows = shifted_lines(&before, &after, false);
        if rows > 0 {
            diagnostics.push(CompareDiagnostic::RowsShifted {
                sheet: name.clone(),
                rows,
            });
        }
        let columns = shifted_lines(&before, &after, true);
        if columns > 0 {
            diagnostics.push(CompareDiagnostic::ColumnsShifted {
                sheet: name.clone(),
                columns,
            });
        }
        let addresses: BTreeSet<(u32, u32)> = before.keys().chain(after.keys()).copied().collect();
        let mut edits = Vec::new();
        for (row, col) in addresses {
            let cell = CellRef::new(row, col);
            let old = before
                .get(&(row, col))
                .cloned()
                .unwrap_or_else(|| CellInput {
                    input: String::new(),
                    format: format_code(workbook.model(), pair.original, cell),
                });
            let new = after
                .get(&(row, col))
                .cloned()
                .unwrap_or_else(|| CellInput {
                    input: String::new(),
                    format: format_code(other.model(), pair.revised, cell),
                });
            let format_changed = options.number_formats && old.format != new.format;
            if old.input == new.input && !format_changed {
                continue;
            }
            changes += 1;
            if changes > limits.max_changes {
                return Err(limit_exceeded(
                    "maxChanges",
                    format!("more than {} cells differ", limits.max_changes),
                ));
            }
            let number_format =
                format_changed.then(|| format_mutation(other.model(), pair.revised, cell));
            let edit = |input: String, number_format| ProposalEditInput {
                sheet: pair.original,
                cell,
                input,
                number_format,
            };
            edits.push(
                if format_changed && old.input != new.input && new.format != TEXT_FORMAT {
                    vec![edit(old.input, number_format), edit(new.input, None)]
                } else {
                    vec![edit(new.input, number_format)]
                },
            );
        }
        if !edits.is_empty() {
            sheets.push((name, edits));
        }
    }
    let sheets: Vec<_> = sheets
        .into_iter()
        .map(|(name, cells)| (name, pack(cells)))
        .collect();
    let proposal_count: usize = sheets.iter().map(|(_, chunks)| chunks.len()).sum();
    if proposal_count > limits.max_proposals {
        return Err(limit_exceeded(
            "maxProposals",
            format!(
                "the differences need {proposal_count} proposals, more than {}",
                limits.max_proposals
            ),
        ));
    }

    let request = |cells: &[Vec<ProposalEditInput>]| ProposalRequest {
        agent_id: options.author.clone(),
        note: options.note.clone(),
        edits: cells.concat(),
    };
    let mut proposals = Vec::new();
    for (name, chunks) in sheets {
        for chunk in chunks {
            let mut refused = |cell: &[ProposalEditInput], message: String| {
                diagnostics.push(CompareDiagnostic::CellRefused {
                    sheet: name.clone(),
                    cell: cell[0].cell.to_a1(),
                    message,
                });
            };
            let chunk = match workbook.staged_proposal(request(&chunk), options.calculation) {
                Ok(_) => chunk,
                Err(_) => {
                    let mut accepted = Vec::new();
                    for cell in chunk {
                        match workbook.staged_proposal(
                            request(std::slice::from_ref(&cell)),
                            options.calculation,
                        ) {
                            Ok(_) => accepted.push(cell),
                            Err(error) => refused(&cell, error.to_string()),
                        }
                    }
                    accepted
                }
            };
            if chunk.is_empty() {
                continue;
            }
            match workbook.propose(request(&chunk), options.calculation) {
                Ok(proposal) => proposals.push(proposal.id),
                Err(error) => {
                    for cell in &chunk {
                        refused(cell, error.to_string());
                    }
                }
            }
        }
    }
    Ok(XlsxCompare {
        workbook,
        proposals,
        diagnostics: diagnostics.kept,
        diagnostics_truncated: diagnostics.dropped,
    })
}
