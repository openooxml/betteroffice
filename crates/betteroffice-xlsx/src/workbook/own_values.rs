use super::*;

pub(super) type OwnValues = Vec<(SheetId, CellRef)>;

/// An array formula that gives its results up, with everything to put it back.
pub(super) struct Array {
    sheet: SheetId,
    anchor: CellRef,
    range: CellRange,
    results: Vec<(CellRef, CellValue)>,
    /// The results among them that the step writes back: the calculation's, not the step's.
    rewritten: Vec<CellRef>,
}

type Calculated = (WorkbookModel, DepGraph, RecalcResult);

fn formula(text: Option<&str>) -> Option<&str> {
    text.filter(|s| !s.trim().is_empty())
}

impl Workbook {
    #[inline]
    pub(super) fn note_own_values(
        &self,
        ops: &[Op],
        inverse: &[Op],
        delta: &geometry::GeometryDelta,
    ) -> Option<OwnValues> {
        if let [Op::SetCell { sheet, .. }] = ops {
            self.model.sheet(*sheet)?.array_formulas().next()?;
        } else {
            let sheets = delta.sheets().filter_map(|id| self.model.sheet(id));
            sheets.flat_map(Sheet::array_formulas).next()?;
        }
        self.overwritten_values(ops, inverse)
    }

    fn overwritten_values(&self, ops: &[Op], inverse: &[Op]) -> Option<OwnValues> {
        // Only the graph tells an array's results from content of the cells' own.
        self.graph.as_ref()?;
        let mut own = Vec::new();
        // Only a cell write is sure to have exactly one inverse.
        let paired = ops.iter().all(|op| matches!(op, Op::SetCell { .. }));
        let mut old = inverse.iter().rev().filter(|_| paired);
        for op in ops {
            let prior = old.next();
            let (&id, at, cell) = match op {
                Op::SetCell { sheet, at, cell } => (sheet, at, cell),
                Op::RestoreArrayFormula { .. }
                | Op::ClipArrayFormula { .. }
                | Op::ApplyRangeFormat { .. } => continue,
                _ => return None,
            };
            let (value, previous) = match prior {
                Some(Op::SetCell {
                    sheet,
                    at: pos,
                    cell,
                }) if *sheet == id && pos == at => (&cell.value, cell.formula.as_deref()),
                _ => cell_content(&self.model, id, *at),
            };
            let previous = formula(previous);
            let new = formula(cell.formula.as_deref());
            let changed = match previous {
                Some(f) => Some(f) != new,
                None => *value != CellValue::Empty && (new.is_some() || *value != cell.value),
            };
            if changed {
                own.push((id, CellRef::new(at.row, at.col)));
            }
        }
        let mut covered = Vec::new();
        self.visit_arrays(&own, |i, anchor| {
            if own[i].1 != anchor {
                covered.resize(own.len(), false);
                covered[i] = true;
            }
        });
        if !covered.is_empty() {
            let mut covered = covered.into_iter();
            own.retain(|_| !covered.next().unwrap());
        }
        Some(own)
    }

    /// The graph need not be current: every calculation brings its array ranges back in line.
    fn visit_arrays(&self, cells: &[(SheetId, CellRef)], mut hit: impl FnMut(usize, CellRef)) {
        let Some(graph) = &self.graph else {
            return;
        };
        let mut bounds = BTreeMap::new();
        if cells.len() > 1 {
            for &(id, at) in cells {
                let r = bounds.entry(id).or_insert(CellRange::new(at, at));
                r.start.row = r.start.row.min(at.row);
                r.start.col = r.start.col.min(at.col);
                r.end.row = r.end.row.max(at.row);
                r.end.col = r.end.col.max(at.col);
            }
            bounds.retain(|&id, r| graph.spill_anchors(id, *r).next().is_some());
            if bounds.is_empty() {
                return;
            }
        }
        for (i, &(id, at)) in cells.iter().enumerate() {
            if cells.len() == 1 || bounds.contains_key(&id) {
                for anchor in graph.spill_anchors(id, CellRange::new(at, at)) {
                    hit(i, anchor);
                }
            }
        }
    }

    /// The note of the step the other way.
    pub(super) fn note_replayed(
        &self,
        ops: &[Op],
        entry: Option<&PreservedStateHistory>,
        delta: &geometry::GeometryDelta,
    ) -> Option<OwnValues> {
        entry?.own_values.as_ref()?;
        self.note_own_values(ops, &[], delta)
    }

    /// The arrays that have to give up results before `ops` bring content back into their cells,
    /// and the workbook after that, calculated on a copy. Nothing where one of them cannot be
    /// calculated now: then the step runs without this.
    pub(super) fn make_room(
        &self,
        ops: &[Op],
        entry: Option<&PreservedStateHistory>,
        options: CalculationOptions,
    ) -> (Vec<Array>, Option<Calculated>) {
        let own = entry.and_then(|entry| entry.own_values.as_deref());
        let arrays = self.arrays_in_the_way(ops, own.unwrap_or_default());
        if arrays.is_empty() {
            return Default::default();
        }
        let mut model = self.model.clone();
        clear(&arrays, &mut model);
        let mut batch =
            xlsx_ops::InPlaceBatch::without_inverse(&mut model).with_cell_restoration(true);
        if ops.iter().any(|op| batch.apply(op).is_err()) {
            return Default::default();
        }
        for array in &arrays {
            let sheet = &mut model.sheets[array.sheet.0 as usize];
            for at in &array.rewritten {
                sheet.set_calculated_value(*at, CellValue::Empty);
            }
        }
        let (graph, mut recalc) = rebuild_and_recalc_all_after(
            &mut model,
            self.graph.as_ref(),
            options.now_serial,
            self.rand_seed,
        );
        let unevaluated = recalc.unevaluated_cells.iter().map(|c| (c.sheet, c.cell));
        let kept: HashSet<_> = unevaluated
            .chain(recalc.cycle_cells.iter().copied())
            .chain(recalc.limited_cells.iter().copied())
            .collect();
        if arrays.iter().any(|a| kept.contains(&(a.sheet, a.anchor))) {
            return Default::default();
        }
        for array in &arrays {
            let results = array.results.iter().map(|(at, _)| (array.sheet, *at));
            recalc.changed.extend(results);
        }
        recalc
            .changed
            .sort_unstable_by_key(|(id, at)| (*id, at.row, at.col));
        recalc.changed.dedup();
        (arrays, Some((model, graph, recalc)))
    }

    fn arrays_in_the_way(&self, ops: &[Op], own: &[(SheetId, CellRef)]) -> Vec<Array> {
        let mut hits = HashMap::<_, HashSet<_>>::new();
        self.visit_arrays(own, |i, anchor| {
            let (id, at) = own[i];
            hits.entry((id, anchor)).or_default().insert(at);
        });
        if hits.is_empty() {
            return Vec::new();
        }
        let mut written = HashMap::new();
        for op in ops {
            let (id, at, cell) = match op {
                Op::SetCell { sheet, at, cell } => {
                    let blank = cell.value == CellValue::Empty;
                    let formula = formula(cell.formula.as_deref()).is_some();
                    (sheet, at, (!blank || formula).then_some(formula))
                }
                Op::RestoreArrayFormula { sheet, anchor, .. }
                | Op::ClipArrayFormula { sheet, anchor, .. } => (sheet, anchor, None),
                _ => return Default::default(),
            };
            written.insert((*id, CellRef::new(at.row, at.col)), cell);
        }
        let mut arrays = Vec::new();
        'arrays: for ((id, anchor), mut cells) in hits {
            cells.retain(|at| matches!(written.get(&(id, *at)), Some(Some(_))));
            if cells.is_empty() || written.contains_key(&(id, anchor)) {
                continue;
            }
            let sheet = &self.model.sheets[id.0 as usize];
            let Some(range) = sheet.array_formula(anchor) else {
                continue;
            };
            let (mut results, mut rewritten) = (Vec::new(), Vec::new());
            for (at, cell) in sheet.cells_in_range(range) {
                let own_formula = at != anchor && formula(cell.formula.as_deref()).is_some();
                let content = written.get(&(id, at)).copied().flatten();
                match content.filter(|_| !cells.contains(&at)) {
                    _ if own_formula => continue 'arrays,
                    Some(true) => continue 'arrays,
                    Some(false) => rewritten.push(at),
                    None => {}
                }
                if at == anchor || cell.value != CellValue::Empty {
                    results.push((at, cell.value.clone()));
                }
            }
            arrays.push(Array {
                sheet: id,
                anchor,
                range,
                results,
                rewritten,
            });
        }
        arrays
    }
}

/// Takes the arrays back to their own cell and empties the rest of their results.
pub(super) fn clear(arrays: &[Array], model: &mut WorkbookModel) {
    for array in arrays {
        let sheet = &mut model.sheets[array.sheet.0 as usize];
        sheet.set_array_formula(array.anchor, CellRange::new(array.anchor, array.anchor));
        for (at, _) in &array.results {
            if *at != array.anchor {
                sheet.set_calculated_value(*at, CellValue::Empty);
            }
        }
    }
}

pub(super) fn put_back(arrays: &[Array], model: &mut WorkbookModel) {
    for array in arrays {
        let sheet = &mut model.sheets[array.sheet.0 as usize];
        sheet.set_array_formula(array.anchor, array.range);
        for (at, value) in &array.results {
            sheet.set_calculated_value(*at, value.clone());
        }
    }
}
