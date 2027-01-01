//! The prepared commit every staged mutation shares: the model change and the authority change
//! are both staged off the live state, and only then is either adopted.

use std::collections::{BTreeSet, HashSet};

use xlsx_model::{CellRef, SheetId, Workbook as WorkbookModel};
use xlsx_ops::{Op, OpError};

use super::{
    DeferredChange, PreservedStateHistory, StagedApply, Workbook, WorkbookMode, authority_error,
    reached_sheets, retain_array_formulas, retain_formula_caches, validate_collaboration_size,
    validate_collaboration_state,
};
use crate::Result;
use crate::authority::{LocalHistory, RangeFormatSync, StagedLocalUpdate, SyncOrigin};

/// Whether a commit enters undo history.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum CommitHistory {
    Separate,
    None,
}

/// A commit staged against the live state, ready to adopt.
pub(super) struct PreparedCommit {
    pub(super) ops: Vec<Op>,
    /// What the workbook holds once adopted: the staged model standalone, the authority's
    /// projection of it in collaboration.
    pub(super) model: WorkbookModel,
    inverse: Vec<Op>,
    refused_before: bool,
    authority: PreparedAuthority,
    history: CommitHistory,
}

enum PreparedAuthority {
    Staged(Box<StagedLocalUpdate>),
    RangeFormat(Box<RangeFormatSync>),
    /// Nothing staged: the change is logged for the deferred authority on adoption.
    Deferred {
        origin: SyncOrigin,
    },
}

impl PreparedCommit {
    /// Whether the ops rewrote formulas or names that refer to a table.
    pub(super) fn table_references_rewritten(&self) -> bool {
        self.inverse.iter().any(|op| {
            matches!(
                op,
                Op::RestoreTableColumn {
                    formulas,
                    defined_names,
                    ..
                } if !formulas.is_empty() || !defined_names.is_empty()
            )
        })
    }

    pub(super) fn rewritten_table_cells(&self) -> impl Iterator<Item = (SheetId, CellRef)> + '_ {
        self.inverse
            .iter()
            .filter_map(|op| match op {
                Op::RestoreTableColumn { formulas, .. } => Some(formulas),
                _ => None,
            })
            .flatten()
            .map(|(sheet, at, _)| (*sheet, *at))
    }

    pub(super) fn sheets_changed_by_rename(&self) -> BTreeSet<SheetId> {
        let mut sheets = reached_sheets(&self.inverse);
        for op in &self.inverse {
            let Op::SetDefinedNames { defined_names } = op else {
                continue;
            };
            let current: HashSet<_> = self
                .model
                .defined_names
                .iter()
                .map(|name| (name.local_sheet, name.name.as_str(), name.formula.as_str()))
                .collect();
            sheets.extend(defined_names.iter().filter_map(|name| {
                let key = (name.local_sheet, name.name.as_str(), name.formula.as_str());
                if current.contains(&key) {
                    None
                } else {
                    name.local_sheet
                }
            }));
        }
        sheets
    }

    pub(super) fn update(&self) -> Option<&[u8]> {
        match &self.authority {
            PreparedAuthority::Staged(authority) => Some(&authority.update),
            PreparedAuthority::RangeFormat(_) | PreparedAuthority::Deferred { .. } => None,
        }
    }
}

impl Workbook {
    /// Prepares the authority writes for `ops`, already applied to `staged`.
    pub(super) fn prepare_commit(
        &self,
        ops: Vec<Op>,
        staged: StagedApply,
        origin: SyncOrigin,
        history: CommitHistory,
        baseline: Option<&[u8]>,
    ) -> Result<PreparedCommit> {
        if !self.model.tables.is_empty()
            && staged.inverse.iter().any(|op| {
                matches!(
                    op,
                    Op::RestoreTableColumn { defined_names, .. } if !defined_names.is_empty()
                )
            })
            && staged.model.defined_names != self.model.defined_names
            && !ops.iter().any(|op| {
                matches!(
                    op,
                    Op::AddSheet { .. } | Op::RemoveSheet { .. } | Op::MoveSheet { .. }
                )
            })
            && let Some(package) = &self.source_package
        {
            xlsx_parse::validate_defined_name_edits(
                &staged.model,
                package.materialize()?,
                &self.preserved.origins,
            )
            .map_err(|error| OpError::TableHeaderUnsupported(error.to_string()))?;
        }
        if baseline.is_none() && self.defers_staging() {
            return Ok(PreparedCommit {
                ops,
                model: staged.model,
                inverse: staged.inverse,
                refused_before: staged.refused_before,
                authority: PreparedAuthority::Deferred { origin },
                history,
            });
        }
        if !self.is_collaborative()
            && baseline.is_none()
            && let Some(authority) = self.authority()?.prepare_range_format_sync(&ops, origin)
        {
            return Ok(PreparedCommit {
                ops,
                model: staged.model,
                inverse: staged.inverse,
                refused_before: staged.refused_before,
                authority: PreparedAuthority::RangeFormat(Box::new(authority)),
                history,
            });
        }
        let styles = &staged.model.styles;
        let built = self.authority()?;
        let mut authority = match &self.mode {
            WorkbookMode::Collaborative { structure } => built.stage_replica_ops_v1(
                &ops,
                origin,
                styles,
                baseline,
                (&self.model, &structure.sheet_keys),
            ),
            WorkbookMode::Standalone => {
                built.stage_standalone_ops_v1(&ops, origin, styles, baseline)
            }
        }
        .map_err(authority_error)?;
        let model = match &self.mode {
            WorkbookMode::Collaborative { structure } => {
                if !structure.allows_transition(&authority.structure) {
                    return Err(crate::Error::CollaborativeStructureChanged);
                }
                validate_collaboration_size(&authority.update)?;
                validate_collaboration_state(
                    authority.state_bytes,
                    authority.state_vector_entries,
                )?;
                let mut model = std::mem::take(&mut authority.model);
                retain_formula_caches(&self.model, &mut model);
                retain_array_formulas(&self.model, &mut model);
                if self.needs_alternate_preview() {
                    self.preview_replica_hidden_sizes(
                        &mut model,
                        &authority.structure,
                        Some(std::mem::take(&mut authority.hidden_sizes)),
                    );
                }
                model
            }
            WorkbookMode::Standalone => staged.model,
        };
        Ok(PreparedCommit {
            ops,
            model,
            inverse: staged.inverse,
            refused_before: staged.refused_before,
            authority: PreparedAuthority::Staged(Box::new(authority)),
            history,
        })
    }

    /// Adopts a prepared commit: the authority first, whose adoption fails before changing
    /// anything, then the model and history, which cannot fail. Returns the update to publish
    /// once the caller has recalculated.
    pub(super) fn commit_prepared(&mut self, prepared: PreparedCommit) -> Result<Option<Vec<u8>>> {
        self.adopt_prepared(prepared, false)
    }

    /// [`Self::commit_prepared`] for cell inputs written in place, after which screen frames
    /// may paint a cell's conditional result from before it until the cell is decided again, as
    /// after a direct edit of one cell. In collaboration they paint none, as every commit there.
    pub(super) fn commit_prepared_cell_inputs(
        &mut self,
        prepared: PreparedCommit,
    ) -> Result<Option<Vec<u8>>> {
        self.adopt_prepared(prepared, true)
    }

    fn adopt_prepared(
        &mut self,
        prepared: PreparedCommit,
        cell_inputs: bool,
    ) -> Result<Option<Vec<u8>>> {
        let PreparedCommit {
            ops,
            mut model,
            inverse,
            refused_before,
            mut authority,
            history,
        } = prepared;
        let collaborative = self.is_collaborative();
        let new_structure = match &authority {
            PreparedAuthority::Staged(authority) if collaborative => {
                Some(authority.structure.clone())
            }
            _ => None,
        };
        let alternate_preview = self.validate_prepared_alternate_preview(&model, &ops)?;
        let recorded = history == CommitHistory::Separate;
        let hidden_sizes = match &mut authority {
            PreparedAuthority::Staged(authority) => std::mem::take(&mut authority.hidden_sizes),
            _ => Default::default(),
        };
        let delta = self.geometry_delta(&ops);
        let preserved_before = (!collaborative && recorded).then(|| {
            let own = self.note_own_values(&ops, &inverse, &delta);
            (self.preserved.clone(), own)
        });
        let rebased = self.rebased_proposals(&ops);
        let proposals_before = rebased.as_ref().map(|_| self.proposals.list().to_vec());
        let names_before = self.sheet_names();
        let prior_styles = self.pre_edit_cell_styles(&ops);
        let local_history = match (recorded, collaborative) {
            (true, true) => LocalHistory::Undo,
            (true, false) => LocalHistory::SheetOrder,
            (false, _) => LocalHistory::None,
        };
        let update = match authority {
            PreparedAuthority::Deferred { origin } => {
                let deferred = match (
                    self.authority.built.get(),
                    self.authority.deferred.as_deref_mut(),
                ) {
                    (None, Some(deferred)) => deferred,
                    _ => {
                        return Err(crate::Error::CollaborativeState(
                            "prepared deferred commit is stale: the authority was built since"
                                .into(),
                        ));
                    }
                };
                let styles = deferred.shared_styles(&model.styles);
                deferred.changes.push(DeferredChange::Commit {
                    ops: ops.clone(),
                    origin,
                    styles,
                    history: local_history,
                });
                None
            }
            PreparedAuthority::Staged(authority) => self
                .authority
                .get_mut()?
                .adopt_local_update(*authority, local_history)
                .map_err(authority_error)?,
            PreparedAuthority::RangeFormat(authority) => self
                .authority
                .get_mut()?
                .commit_range_format_sync(*authority, local_history)
                .map_err(authority_error)?,
        };
        if self.authority.built.get().is_some() {
            self.authority.deferred = None;
        }
        if !alternate_preview && let Some(structure) = &new_structure {
            self.derive_replica_hidden_sizes(&mut model, structure, Some(hidden_sizes));
        }
        let columns = self.model.tables.iter().map(|table| &table.columns);
        let unrecorded = !collaborative && !recorded;
        let renamed = unrecorded && columns.ne(model.tables.iter().map(|table| &table.columns));
        self.install_model_with_delta(model, delta, cell_inputs && !collaborative)?;
        if unrecorded {
            self.close_shifting_steps(renamed);
        }
        self.adopt_rebased_proposals(rebased);
        if let Some(structure) = new_structure {
            self.mode = WorkbookMode::Collaborative {
                structure: Box::new(structure),
            };
        }
        self.update_sheet_info_cache(&ops, &prior_styles);
        if !collaborative && recorded {
            self.undo.record(inverse);
        }
        let written = self.apply_preserved_state_ops(&names_before, &ops);
        self.rebase_answers(&names_before, &ops);
        if let Some((before, own_values)) = preserved_before {
            self.preserved_undo.push(PreservedStateHistory {
                before,
                own_values,
                after: self.preserved.clone(),
                proposals_before,
                proposals_after: None,
                active_sheet: None,
                closed: false,
                refused_before,
                written,
            });
            self.preserved_redo.clear();
        }
        self.edited_since_open = true;
        Ok(update)
    }
}

#[cfg(test)]
mod tests {
    use std::sync::{Arc, Mutex};

    use xlsx_model::{CellRange, CellRef, CellValue, Sheet, SheetId, Workbook as WorkbookModel};
    use xlsx_ops::{CellState, Op, StylePatch};

    use super::super::{StagedApply, Workbook, edit_tests::workbook_bytes};
    use super::{CommitHistory, PreparedAuthority};
    use crate::authority::SyncOrigin;
    use crate::{CalculationOptions, Error, ProposalEditInput, ProposalRequest};

    fn model() -> WorkbookModel {
        let mut model = WorkbookModel::default();
        model.sheets.push(Sheet::new("Data"));
        model
    }

    #[test]
    fn ordinary_cell_and_name_ops_do_not_revalidate_the_source_in_prepare_commit() {
        let mut parts = ooxml_opc::unzip_parts(&workbook_bytes()).unwrap();
        let (_, xml) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/workbook.xml")
            .unwrap();
        *xml = std::str::from_utf8(xml)
            .unwrap()
            .replace("</workbook>", "<definedNames/><definedNames/></workbook>")
            .into_bytes();
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        assert!(workbook.model().tables.is_empty());
        let ops = vec![
            Op::SetCell {
                sheet: SheetId(0),
                at: CellRef::new(0, 0),
                cell: CellState {
                    value: CellValue::Number { value: 9.0 },
                    ..CellState::default()
                },
            },
            Op::SetDefinedName {
                name: "Amount".into(),
                refers_to: "Sheet1!$A$1".into(),
                scope: None,
                hidden: None,
            },
        ];
        let error = workbook
            .apply_ops(ops.clone(), CalculationOptions::default())
            .unwrap_err();
        assert!(matches!(
            error,
            Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(reason))
                if reason.contains("ambiguous defined name source layout")
        ));

        let mut preview = workbook.model().clone();
        let inverse = xlsx_ops::apply_ops(&mut preview, &ops).unwrap();
        workbook
            .prepare_commit(
                ops,
                StagedApply::new(preview, inverse),
                SyncOrigin::User,
                CommitHistory::Separate,
                None,
            )
            .unwrap();
    }

    #[test]
    fn a_stale_prepared_range_format_changes_nothing() {
        let mut workbook = Workbook::from_model(model()).unwrap();
        let op = Op::PatchRangeStyle {
            sheet: SheetId(0),
            range: CellRange::parse_a1("A1:C3").unwrap(),
            patch: StylePatch {
                bold: Some(true),
                ..StylePatch::default()
            },
        };
        let mut preview = workbook.model().clone();
        let inverse = xlsx_ops::apply_in_place(&mut preview, &op).unwrap().0;
        let prepared = workbook
            .prepare_commit(
                vec![op],
                StagedApply::new(preview, inverse),
                SyncOrigin::User,
                CommitHistory::Separate,
                None,
            )
            .unwrap();
        assert!(matches!(
            &prepared.authority,
            PreparedAuthority::RangeFormat(_)
        ));
        workbook
            .edit_cell(
                SheetId(0),
                CellRef::new(0, 0),
                "9",
                CalculationOptions::default(),
            )
            .unwrap();
        let model = workbook.model().clone();
        let state = workbook.encode_state_as_update_v1();
        let history = workbook.history_state();
        let version = workbook.version();
        let info = workbook.sheet_info().unwrap();
        assert!(workbook.commit_prepared(prepared).is_err());
        assert_eq!(workbook.model(), &model);
        assert_eq!(workbook.encode_state_as_update_v1(), state);
        assert_eq!(workbook.history_state(), history);
        assert_eq!(workbook.version(), version);
        assert_eq!(workbook.sheet_info().unwrap(), info);
    }

    #[test]
    fn a_failing_authority_adoption_changes_nothing() {
        for collaborative in [false, true] {
            let mut workbook = if collaborative {
                Workbook::from_model_collaborative(model(), 51)
            } else {
                Workbook::from_model(model())
            }
            .unwrap();
            let options = CalculationOptions::default();
            workbook
                .edit_cell(SheetId(0), CellRef::new(1, 0), "2", options)
                .unwrap();
            workbook
                .propose(
                    ProposalRequest {
                        agent_id: "agent".into(),
                        note: None,
                        edits: vec![ProposalEditInput {
                            sheet: SheetId(0),
                            cell: CellRef::new(0, 0),
                            input: "7".into(),
                            number_format: None,
                        }],
                    },
                    options,
                )
                .unwrap();
            let events = Arc::new(Mutex::new(0));
            let counted = Arc::clone(&events);
            let _subscription = workbook
                .observe_update_v1(move |_| *counted.lock().unwrap() += 1)
                .unwrap();
            let op = Op::SetCell {
                sheet: SheetId(0),
                at: CellRef::new(0, 0),
                cell: CellState {
                    value: CellValue::Number { value: 9.0 },
                    ..CellState::default()
                },
            };
            let mut preview = workbook.model().clone();
            let inverse = xlsx_ops::apply_in_place(&mut preview, &op).unwrap().0;
            let mut prepared = workbook
                .prepare_commit(
                    vec![op],
                    StagedApply::new(preview, inverse),
                    SyncOrigin::Agent,
                    CommitHistory::Separate,
                    None,
                )
                .unwrap();
            let PreparedAuthority::Staged(authority) = &mut prepared.authority else {
                panic!("set-cell commits must stage an update");
            };
            authority.update = vec![0xff, 0xff, 0xff];
            let model = workbook.model().clone();
            let state = workbook.encode_state_as_update_v1();
            let history = workbook.history_state();
            let proposals = workbook.proposals().to_vec();
            let version = workbook.version();

            assert!(workbook.commit_prepared(prepared).is_err());
            assert_eq!(workbook.model(), &model);
            assert_eq!(workbook.encode_state_as_update_v1(), state);
            assert_eq!(workbook.history_state(), history);
            assert_eq!(workbook.proposals(), proposals.as_slice());
            assert_eq!(workbook.version(), version);
            assert_eq!(*events.lock().unwrap(), 0);
            workbook.undo(options).unwrap();
            assert_eq!(
                workbook.cell(SheetId(0), CellRef::new(1, 0)).unwrap().input,
                ""
            );
        }
    }
}
