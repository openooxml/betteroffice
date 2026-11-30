use super::{
    CellRef, Op, Proposal, ProposedEdit, SheetId, Workbook, WorkbookModel, current_cell_state,
    rename_sheet_view,
};

pub(super) fn proposal_edit_is_stale(model: &WorkbookModel, edit: &ProposedEdit) -> bool {
    edit.stale == Some(true)
        || model.sheet(SheetId(edit.sheet)).is_none()
        || current_cell_state(model, SheetId(edit.sheet), CellRef::new(edit.row, edit.col))
            != edit.old_state
}

fn rebases_proposals(op: &Op) -> bool {
    // a move relocates the cells a pending edit is written against, so its
    // address and its formula have to move with them; a destination inside the
    // run is the applier's no-op, which relocates nothing
    if let Op::MoveRows {
        row, count, before, ..
    }
    | Op::MoveCols {
        col: row,
        count,
        before,
        ..
    } = op
    {
        return !super::move_is_noop(*row, *count, *before);
    }
    matches!(
        op,
        Op::InsertRows { .. }
            | Op::DeleteRows { .. }
            | Op::InsertCols { .. }
            | Op::DeleteCols { .. }
            | Op::AddSheet { .. }
            | Op::RemoveSheet { .. }
            | Op::MoveSheet { .. }
            | Op::RenameSheet { .. }
            | Op::RestoreSheet { .. }
    )
}

fn remap_address(sheet: &mut u32, row: &mut u32, col: &mut u32, op: &Op) -> bool {
    match *op {
        Op::InsertRows { sheet: target, .. }
        | Op::DeleteRows { sheet: target, .. }
        | Op::InsertCols { sheet: target, .. }
        | Op::DeleteCols { sheet: target, .. }
        // a move permutes addresses without dropping any, so an edit on its
        // sheet follows the cell it was written against; `remap_ref` returns
        // the moved address and the proposal never goes stale
        | Op::MoveRows { sheet: target, .. }
        | Op::MoveCols { sheet: target, .. }
            if *sheet == target.0 =>
        {
            let Some(at) = xlsx_ops::remap_ref(CellRef::new(*row, *col), op) else {
                return false;
            };
            *row = at.row;
            *col = at.col;
        }
        Op::AddSheet { index, .. } if *sheet >= index as u32 => *sheet += 1,
        Op::RemoveSheet { index } => {
            if *sheet == index as u32 {
                return false;
            }
            if *sheet > index as u32 {
                *sheet -= 1;
            }
        }
        Op::MoveSheet { from, to } => {
            let index = *sheet as usize;
            *sheet = if index == from {
                to
            } else if from < to && index > from && index <= to {
                index - 1
            } else if from > to && index >= to && index < from {
                index + 1
            } else {
                index
            } as u32;
        }
        _ => {}
    }
    true
}

fn rebase_edit(edit: &mut ProposedEdit, formula_input: bool, names: &[String], op: &Op) {
    if edit.stale == Some(true) {
        return;
    }
    let owner = SheetId(edit.sheet);
    if formula_input && let Some(source) = edit.input.strip_prefix('=') {
        match xlsx_ops::remap_proposal_formula(source, owner, names, op) {
            Some(formula) => edit.input = format!("={formula}"),
            None => edit.stale = Some(true),
        }
    }
    if let Some(source) = &edit.old_state.formula {
        match xlsx_ops::remap_proposal_formula(source, owner, names, op) {
            Some(formula) => edit.old_state.formula = Some(formula),
            None => edit.stale = Some(true),
        }
    }
    if !remap_address(&mut edit.sheet, &mut edit.row, &mut edit.col, op) {
        edit.stale = Some(true);
    }
    edit.a1 = CellRef::new(edit.row, edit.col).to_a1();
}

impl Workbook {
    /// `before` are the sheet names `ops` were applied against. the graph's
    /// answers follow their cells and formulas as a proposal's edits do.
    pub(super) fn rebase_answers(&self, before: &[String], ops: &[Op]) {
        let Some(graph) = &self.graph else {
            return;
        };
        Self::rebase_graph_answers(graph, before, ops);
    }

    pub(super) fn rebase_graph_answers(
        graph: &xlsx_calc::graph::DepGraph,
        before: &[String],
        ops: &[Op],
    ) {
        if !ops.iter().any(rebases_proposals) {
            return;
        }
        let mut names = before.to_vec();
        for op in ops {
            if rebases_proposals(op) {
                let sheets = xlsx_ops::ProposalSheets::new(&names);
                graph.rebase_answered(|sheet, cell, formula| {
                    let formula = sheets.remap(formula, sheet, op)?;
                    let (mut sheet, mut row, mut col) = (sheet.0, cell.row, cell.col);
                    remap_address(&mut sheet, &mut row, &mut col, op)
                        .then(|| (SheetId(sheet), CellRef::new(row, col), formula))
                });
            }
            rename_sheet_view(&mut names, op);
        }
    }

    pub(super) fn rebased_proposals(&self, ops: &[Op]) -> Option<Vec<Proposal>> {
        if !ops.iter().any(rebases_proposals) {
            return None;
        }
        let mut proposals = self.proposals.list().to_vec();
        let formula_inputs: Vec<Vec<bool>> = proposals
            .iter()
            .map(|proposal| {
                proposal
                    .edits
                    .iter()
                    .map(|edit| {
                        let owner = SheetId(edit.sheet);
                        let style = self.model.sheet(owner).and_then(|sheet| {
                            sheet.effective_style(CellRef::new(edit.row, edit.col))
                        });
                        let format = self
                            .model
                            .styles
                            .resolved_format(Some(style.unwrap_or(0)))
                            .number_format;
                        matches!(
                            xlsx_ops::parse_input_with_context(
                                &edit.input,
                                format,
                                self.model.date_system,
                                None,
                            )
                            .0,
                            xlsx_ops::ParsedInput::Formula(source)
                                if xlsx_ops::is_formula_source(&source)
                                    || xlsx_calc::parser::parse_formula_for_cell(
                                        &source, &self.model, owner,
                                    ).is_ok()
                        )
                    })
                    .collect()
            })
            .collect();
        let mut names = self.sheet_names();
        for op in ops {
            if rebases_proposals(op) {
                for (proposal, formulas) in proposals.iter_mut().zip(&formula_inputs) {
                    for (edit, formula_input) in proposal.edits.iter_mut().zip(formulas) {
                        rebase_edit(edit, *formula_input, &names, op);
                    }
                    proposal.ghosts.retain_mut(|ghost| {
                        remap_address(&mut ghost.sheet, &mut ghost.row, &mut ghost.col, op)
                    });
                }
            }
            rename_sheet_view(&mut names, op);
        }
        for proposal in &mut proposals {
            proposal
                .ghosts
                .sort_by_key(|ghost| (ghost.sheet, ghost.row, ghost.col));
        }
        Some(proposals)
    }

    pub(super) fn adopt_rebased_proposals(&mut self, proposals: Option<Vec<Proposal>>) {
        if let Some(proposals) = proposals {
            for proposal in proposals {
                if let Some(current) = self.proposals.get_mut(&proposal.id) {
                    *current = proposal;
                }
            }
        }
    }

    pub(super) fn restore_rebased_proposals(
        &mut self,
        rebased: Option<Vec<Proposal>>,
        restore: &Option<Vec<Proposal>>,
        reverse: &mut Option<Vec<Proposal>>,
    ) {
        let Some(mut rebased) = rebased else {
            return;
        };
        *reverse = Some(self.proposals.list().to_vec());
        if let Some(restore) = restore {
            for proposal in &mut rebased {
                if let Some(saved) = restore.iter().find(|saved| saved.id == proposal.id) {
                    *proposal = saved.clone();
                }
            }
        }
        self.adopt_rebased_proposals(Some(rebased));
    }
}
