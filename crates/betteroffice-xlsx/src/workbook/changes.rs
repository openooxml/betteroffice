use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::sync::{Arc, PoisonError};

use ooxml_edit::{
    ChangeItem, ChangeItemKind, ChangeSummary, SummaryBuilder, SummaryOptions, changed_span,
};
use serde::{Deserialize, Serialize};
use xlsx_model::{CellValue, Workbook as WorkbookModel};

use super::Workbook;
use super::batch::{DocumentVersion, EditFailureCode, EditRefusal, failure, refusal};
use crate::Result;

const MAX_BATCHES: u64 = 8;
const MAX_SNAPSHOT_CELLS: usize = 1_000_000;

/// Where a change is: a sheet, and a cell of it unless the sheet itself changed.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellAnchor {
    pub sheet: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell: Option<String>,
}

#[derive(Clone, Debug, PartialEq)]
struct CellSnap {
    formula: Option<String>,
    value: CellValue,
}

impl CellSnap {
    fn input(&self) -> String {
        match &self.formula {
            Some(formula) => format!("={formula}"),
            None => value_text(&self.value),
        }
    }

    fn derived_from(&self, other: &Self) -> bool {
        self.formula.is_some() && self.formula == other.formula
    }
}

fn value_text(value: &CellValue) -> String {
    match value {
        CellValue::Empty => String::new(),
        CellValue::Number { value } => value.to_string(),
        CellValue::Text { value } => value.clone(),
        CellValue::Bool { value } => value.to_string().to_uppercase(),
        CellValue::Error { value } => serde_json::to_value(value)
            .ok()
            .and_then(|value| value.as_str().map(str::to_owned))
            .unwrap_or_default(),
    }
}

/// An array formula's anchor, first and last cell.
type Spill = ((u32, u32), (u32, u32), (u32, u32));

struct SheetSnap {
    id: String,
    key: String,
    name: String,
    cells: BTreeMap<(u32, u32), CellSnap>,
    spills: Vec<Spill>,
}

impl SheetSnap {
    fn follows_array(&self, at: (u32, u32)) -> bool {
        self.spills.iter().any(|(anchor, start, end)| {
            at != *anchor && (start.0..=end.0).contains(&at.0) && (start.1..=end.1).contains(&at.1)
        })
    }
}

/// The sheets and cells of one committed state, as a summary reads them.
pub(super) struct Projection {
    sheets: Vec<SheetSnap>,
}

impl Projection {
    fn of(model: &WorkbookModel, ids: &[String], keys: &[String]) -> Option<Self> {
        let cells: usize = model
            .sheets
            .iter()
            .map(|sheet| sheet.iter_cells().count())
            .sum();
        if cells > MAX_SNAPSHOT_CELLS {
            return None;
        }
        Some(Self {
            sheets: model
                .sheets
                .iter()
                .enumerate()
                .map(|(index, sheet)| SheetSnap {
                    id: ids
                        .get(index)
                        .cloned()
                        .unwrap_or_else(|| sheet.name.clone()),
                    key: keys.get(index).cloned().unwrap_or_default(),
                    name: sheet.name.clone(),
                    spills: sheet
                        .array_formulas()
                        .map(|(anchor, range)| {
                            (
                                (anchor.row, anchor.col),
                                (range.start.row, range.start.col),
                                (range.end.row, range.end.col),
                            )
                        })
                        .collect(),
                    cells: sheet
                        .iter_cells()
                        .map(|(at, cell)| {
                            (
                                (at.row, at.col),
                                CellSnap {
                                    formula: cell.formula.clone(),
                                    value: cell.value.clone(),
                                },
                            )
                        })
                        .collect(),
                })
                .collect(),
        })
    }
}

/// The states around the last `MAX_BATCHES` applied batches, newest last, each with the newest
/// batch that used it.
#[derive(Default)]
pub(super) struct ChangeLog {
    batches: u64,
    snapshots: VecDeque<(DocumentVersion, Arc<Projection>, u64)>,
}

impl ChangeLog {
    fn holds(&self, version: &DocumentVersion) -> bool {
        self.snapshots.iter().any(|(held, ..)| held == version)
    }

    fn touch(&mut self, version: &DocumentVersion) {
        let batch = self.batches;
        if let Some(held) = self.snapshots.iter_mut().find(|(held, ..)| held == version) {
            held.2 = batch;
        }
    }

    fn remember(&mut self, version: DocumentVersion, projection: Projection) {
        let batch = self.batches;
        self.snapshots
            .push_back((version, Arc::new(projection), batch));
    }

    fn retire(&mut self) {
        let batches = self.batches;
        self.snapshots
            .retain(|(_, _, batch)| batch + MAX_BATCHES > batches);
    }
}

fn sheet_ref(name: &str, cell: &str) -> String {
    let plain = name
        .chars()
        .all(|ch| ch.is_alphanumeric() || ch == '_' || ch == '.')
        && !name.is_empty();
    if plain {
        format!("{name}!{cell}")
    } else {
        format!("'{}'!{cell}", name.replace('\'', "''"))
    }
}

impl Workbook {
    fn change_ids(&self) -> Vec<String> {
        match &self.mode {
            super::WorkbookMode::Collaborative { structure } => structure.sheet_keys.clone(),
            super::WorkbookMode::Standalone => self
                .model
                .sheets
                .iter()
                .map(|sheet| sheet.name.clone())
                .collect(),
        }
    }

    /// Remembers the current state under its version, unless it is held or too large. Called
    /// around an applied batch, where the state and its version agree.
    pub(super) fn remember_version(&self, new_batch: bool) {
        let version = self.version();
        let mut log = self
            .change_log
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        log.batches += u64::from(new_batch);
        if log.holds(&version) {
            log.touch(&version);
        } else if let Some(projection) =
            Projection::of(&self.model, &self.change_ids(), &self.sheet_keys())
        {
            log.remember(version, projection);
        }
        log.retire();
    }

    /// The cell changes from the state at `version` to now, one item per cell whose input
    /// changed, with recalculated results counted as derived. The version must be the base or
    /// the result of one of the last 8 applied batches and the workbook within a million
    /// cells; otherwise the request is refused as stale.
    pub fn changes_since(
        &self,
        version: &DocumentVersion,
        options: &SummaryOptions,
    ) -> Result<std::result::Result<ChangeSummary<CellAnchor>, EditRefusal>> {
        let current = self.version();
        let before = {
            let log = self
                .change_log
                .lock()
                .unwrap_or_else(PoisonError::into_inner);
            log.snapshots
                .iter()
                .find(|(held, ..)| held == version)
                .map(|(_, projection, _)| Arc::clone(projection))
        };
        let Some(before) = before else {
            return Ok(Err(refusal(
                current,
                failure(
                    EditFailureCode::StaleVersion,
                    "the version is not one this workbook can summarise from".to_owned(),
                    None,
                ),
            )));
        };
        let Some(after) = Projection::of(&self.model, &self.change_ids(), &self.sheet_keys())
        else {
            return Ok(Err(refusal(
                current,
                failure(
                    EditFailureCode::LimitExceeded,
                    "the workbook is too large to summarise".to_owned(),
                    None,
                ),
            )));
        };
        Ok(Ok(diff(&before, &after, options)))
    }
}

fn diff(
    before: &Projection,
    after: &Projection,
    options: &SummaryOptions,
) -> ChangeSummary<CellAnchor> {
    let mut builder = SummaryBuilder::new(options);
    let old: BTreeMap<&str, &SheetSnap> = before
        .sheets
        .iter()
        .map(|sheet| (sheet.id.as_str(), sheet))
        .collect();
    let mut derived = 0;
    let after_ids: BTreeSet<&str> = after.sheets.iter().map(|sheet| sheet.id.as_str()).collect();
    let mut paired: BTreeSet<&str> = BTreeSet::new();
    for (index, sheet) in after.sheets.iter().enumerate() {
        let anchor = |cell: Option<String>| CellAnchor {
            sheet: sheet.key.clone(),
            cell,
        };
        let renamed = before
            .sheets
            .get(index)
            .filter(|candidate| !after_ids.contains(candidate.id.as_str()));
        if let Some(candidate) = renamed.filter(|_| !old.contains_key(sheet.id.as_str())) {
            paired.insert(candidate.id.as_str());
        }
        let Some(old) = old.get(sheet.id.as_str()).copied().or(renamed) else {
            builder.push(ChangeItem {
                kind: ChangeItemKind::Added,
                anchor: anchor(None),
                location: format!("Sheet {}", sheet.name),
                before: None,
                after: Some(sheet.name.clone()),
                author: None,
                client_id: None,
                tracked: false,
            });
            continue;
        };
        if old.name != sheet.name {
            builder.push(ChangeItem {
                kind: ChangeItemKind::Modified,
                anchor: anchor(None),
                location: format!("Sheet {}", sheet.name),
                before: Some(old.name.clone()),
                after: Some(sheet.name.clone()),
                author: None,
                client_id: None,
                tracked: false,
            });
        }
        let positions: BTreeSet<_> = old.cells.keys().chain(sheet.cells.keys()).collect();
        for position in positions {
            let (left, right) = (old.cells.get(position), sheet.cells.get(position));
            if left == right {
                continue;
            }
            let (kind, left_input, right_input) = match (left, right) {
                (None, Some(_)) if sheet.follows_array(*position) => {
                    derived += 1;
                    continue;
                }
                (Some(_), None) if old.follows_array(*position) => {
                    derived += 1;
                    continue;
                }
                (None, Some(right)) => (ChangeItemKind::Added, None, Some(right.input())),
                (Some(left), None) => (ChangeItemKind::Removed, Some(left.input()), None),
                (Some(left), Some(right))
                    if right.derived_from(left)
                        || (left.formula.is_none()
                            && right.formula.is_none()
                            && (sheet.follows_array(*position)
                                || old.follows_array(*position))) =>
                {
                    derived += 1;
                    continue;
                }
                (Some(left), Some(right)) => {
                    let (left, right) = (left.input(), right.input());
                    if left == right {
                        continue;
                    }
                    (ChangeItemKind::Modified, Some(left), Some(right))
                }
                (None, None) => continue,
            };
            let cell = xlsx_model::CellRef::new(position.0 as _, position.1 as _).to_a1();
            let (left_input, right_input) = match (&left_input, &right_input) {
                (Some(left), Some(right)) if !left.starts_with('=') && !right.starts_with('=') => {
                    let (a, b) = changed_span(left, right);
                    if a.is_empty() && b.is_empty() {
                        (left_input.clone(), right_input.clone())
                    } else {
                        (Some(a.to_owned()), Some(b.to_owned()))
                    }
                }
                _ => (left_input, right_input),
            };
            builder.push(ChangeItem {
                kind,
                location: sheet_ref(&sheet.name, &cell),
                anchor: anchor(Some(cell)),
                before: left_input,
                after: right_input,
                author: None,
                client_id: None,
                tracked: false,
            });
        }
    }
    for sheet in before.sheets.iter().filter(|sheet| {
        !after_ids.contains(sheet.id.as_str()) && !paired.contains(sheet.id.as_str())
    }) {
        builder.push(ChangeItem {
            kind: ChangeItemKind::Removed,
            anchor: CellAnchor {
                sheet: sheet.key.clone(),
                cell: None,
            },
            location: format!("Sheet {}", sheet.name),
            before: Some(sheet.name.clone()),
            after: None,
            author: None,
            client_id: None,
            tracked: false,
        });
    }
    builder.derived(derived);
    builder.finish()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sheet(cells: &[((u32, u32), Option<&str>, f64)], spill_end: u32) -> SheetSnap {
        SheetSnap {
            id: "Totals".to_owned(),
            key: "sheet:0".to_owned(),
            name: "Totals".to_owned(),
            cells: cells
                .iter()
                .map(|(at, formula, value)| {
                    (
                        *at,
                        CellSnap {
                            formula: formula.map(str::to_owned),
                            value: CellValue::Number { value: *value },
                        },
                    )
                })
                .collect(),
            spills: vec![((0, 3), (0, 3), (spill_end, 3))],
        }
    }

    fn summarise(before: SheetSnap, after: SheetSnap) -> ChangeSummary<CellAnchor> {
        diff(
            &Projection {
                sheets: vec![before],
            },
            &Projection {
                sheets: vec![after],
            },
            &SummaryOptions::default(),
        )
    }

    #[test]
    fn spill_followers_that_appear_or_vanish_are_derived() {
        let one = || sheet(&[((0, 3), Some("SEQUENCE(1)"), 1.0)], 0);
        let three = || {
            sheet(
                &[
                    ((0, 3), Some("SEQUENCE(1)"), 1.0),
                    ((1, 3), None, 2.0),
                    ((2, 3), None, 3.0),
                ],
                2,
            )
        };
        for summary in [summarise(one(), three()), summarise(three(), one())] {
            assert_eq!(summary.items, vec![]);
            assert_eq!(summary.counts.derived, 2);
        }
    }
}
