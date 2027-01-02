//! Formatting is addressed by cell story, independently of the atomic row list.
//! Insertions keep those entries separate so the author can still undo them.

use super::*;

const ROW: &str = "_rowFormat:";
/// What a style change did to each cell, by story. The table's `tblPr` holds the same key with the
/// id of that change, which [`CHANGE`] names here: a collaborator's change of the whole table that
/// wins over the style takes back what it did to the cells.
const CELLS: &str = "_cellStyles";
const CHANGE: &str = "";
/// In a stored change, the values it replaced. What a collaborator set instead of one stays.
const BEFORE: &str = "_before";
/// The cell that a cell was copied from, where `_sourceCellStory` names an older one.
const COPIED: &str = "_copiedCellStory";
const ORIGINAL: &str = "_originalFormatting";
const ROW_KEYS: &[&str] = &["height", "heightRule", "cantSplit"];
const CELL_KEYS: &[&str] = &[
    "borders",
    "shading",
    "backgroundColor",
    "_originalResolvedFill",
    "margins",
];

type Properties = HashMap<String, Any>;

pub(crate) fn private_key(key: &str) -> bool {
    key == CELLS || key.starts_with(ROW)
}

fn properties(value: &Any) -> Option<&Properties> {
    match value {
        Any::Map(values) => Some(values),
        _ => None,
    }
}

fn cells(row: &Any) -> Option<&[Any]> {
    match properties(row)?.get("cells")? {
        Any::Array(cells) => Some(cells),
        _ => None,
    }
}

fn text(value: &Any) -> Option<&str> {
    match value {
        Any::String(id) => Some(id),
        _ => None,
    }
}

fn row_anchors<T: ReadTxn>(table: &MapRef, txn: &T) -> HashSet<String> {
    table
        .keys(txn)
        .filter_map(|key| {
            key.strip_prefix(ROW)?
                .split_once(':')
                .map(|(_, id)| id.to_owned())
        })
        .collect()
}

/// Prefer the original anchor even if a new column precedes it.
/// A fully covered row follows its last row with a cell of its own.
fn row_keys(rows: &[Any], anchors: &HashSet<String>) -> impl Iterator<Item = String> {
    let mut anchor = "";
    let mut offset = 0;
    rows.iter().map(move |row| {
        if let Some(id) = cells(row)
            .unwrap_or_default()
            .iter()
            .filter_map(|cell| properties(cell)?.get("story").and_then(text))
            .min_by_key(|id| !anchors.contains(*id))
        {
            anchor = id;
            offset = 0;
        } else {
            offset += 1;
        }
        format!("{ROW}{offset}:{anchor}")
    })
}

fn delta(before: &Properties, after: &Properties, keys: &[&str]) -> Properties {
    let changed = || {
        keys.iter()
            .filter(|&&key| before.get(key) != after.get(key))
    };
    let mut patch: Properties = changed()
        .map(|&key| (key.to_owned(), after.get(key).cloned().unwrap_or(Any::Null)))
        .collect();
    let replaced: Properties = changed()
        .filter_map(|&key| Some((key.to_owned(), before.get(key)?.clone())))
        .collect();
    if !replaced.is_empty() {
        patch.insert(BEFORE.to_owned(), to_any_map(replaced));
    }
    patch
}

fn changes(before: &Properties, after: &Properties, keys: &[&str]) -> Properties {
    let mut patch = delta(before, after, keys);
    if before.get(ORIGINAL) != after.get(ORIGINAL) {
        let empty = Properties::new();
        let original = delta(
            before.get(ORIGINAL).and_then(properties).unwrap_or(&empty),
            after.get(ORIGINAL).and_then(properties).unwrap_or(&empty),
            keys,
        );
        if !original.is_empty() {
            patch.insert(ORIGINAL.to_owned(), to_any_map(original));
        }
    }
    patch
}

pub(super) fn write_row_formats(
    txn: &mut TransactionMut<'_>,
    table: &MapRef,
    data: &TableData,
    changed: &BTreeSet<usize>,
) {
    let Some(Out::Any(Any::Array(rows))) = table.get(txn, "rows") else {
        return;
    };
    let anchors = row_anchors(table, txn);
    for (index, key) in row_keys(&rows, &anchors).enumerate() {
        if !changed.contains(&index) {
            continue;
        }
        if let Some(before) = properties(&rows[index])
            .and_then(|row| row.get("trPr"))
            .and_then(properties)
        {
            let patch = changes(before, &data.rows[index].tr_pr, ROW_KEYS);
            if patch.is_empty() {
                table.remove(txn, &key);
            } else {
                table.insert(txn, key, to_any_map(patch));
            }
        }
    }
}

pub(super) fn write_cell_styles(
    txn: &mut TransactionMut<'_>,
    table: &MapRef,
    data: &mut TableData,
    change: String,
) {
    let Some(Out::Any(Any::Array(rows))) = table.get(txn, "rows") else {
        return;
    };
    let mut styles = HashMap::new();
    for (source, row) in rows.iter().zip(&data.rows) {
        for (original, cell) in cells(source).unwrap_or_default().iter().zip(&row.cells) {
            if let Some(before) = properties(original)
                .and_then(|cell| cell.get("tcPr"))
                .and_then(properties)
            {
                let patch = changes(before, &cell.tc_pr, CELL_KEYS);
                if !patch.is_empty() || before.contains_key("_sourceCellStory") {
                    styles.insert(cell.story.clone(), to_any_map(patch));
                }
            }
        }
    }
    if styles.is_empty() {
        table.remove(txn, CELLS);
        data.tbl_pr.remove(CELLS);
        return;
    }
    if let Some(mut current) = cell_styles(table, txn) {
        let current = Arc::make_mut(&mut current);
        current.remove(CHANGE);
        if *current == styles {
            return;
        }
    }
    let change = Any::from(change);
    data.tbl_pr.insert(CELLS.to_owned(), change.clone());
    styles.insert(CHANGE.to_owned(), change);
    table.insert(txn, CELLS, to_any_map(styles));
}

/// What the style change that the table shows did to its cells.
fn cell_styles<T: ReadTxn>(table: &MapRef, txn: &T) -> Option<Arc<Properties>> {
    let Out::Any(Any::Map(styles)) = table.get(txn, CELLS)? else {
        return None;
    };
    let Out::Any(tbl_pr) = table.get(txn, "tblPr")? else {
        return None;
    };
    (properties(&tbl_pr)?.get(CELLS) == styles.get(CHANGE)).then_some(styles)
}

/// Notes in `cell`, which was copied from that of `story`, where the style change to apply to it is.
pub(super) fn note_copied<T: ReadTxn>(table: &MapRef, txn: &T, story: &str, cell: &mut CellData) {
    let source = |tc_pr: &Properties| tc_pr.get("_sourceCellStory").and_then(text) == Some(story);
    // A cell added since that change follows the one it was copied from itself.
    let follows = cell_styles(table, txn).is_some_and(|styles| !styles.contains_key(story));
    if !source(&cell.tc_pr) && !(follows && cell.tc_pr.contains_key(COPIED)) {
        cell.tc_pr.insert(COPIED.to_owned(), Any::from(story));
    }
}

fn apply(target: &mut Any, field: &str, patch: &Properties, keys: &[&str]) {
    let Any::Map(parent) = target else {
        return;
    };
    let Some(Any::Map(values)) = Arc::make_mut(parent).get_mut(field) else {
        return;
    };
    apply_properties(Arc::make_mut(values), patch, keys);
}

pub(super) fn apply_template_format<T: ReadTxn>(
    table: &MapRef,
    txn: &T,
    index: usize,
    tr_pr: &mut Properties,
) {
    let anchors = row_anchors(table, txn);
    if !anchors.is_empty()
        && let Some(Out::Any(Any::Array(rows))) = table.get(txn, "rows")
        && let Some(key) = row_keys(&rows, &anchors).nth(index)
        && let Some(Out::Any(Any::Map(patch))) = table.get(txn, &key)
    {
        apply_properties(tr_pr, &patch, ROW_KEYS);
    }
}

fn apply_properties(values: &mut Properties, patch: &Properties, keys: &[&str]) {
    apply_delta(values, patch, keys);
    if let Some(original) = patch.get(ORIGINAL).and_then(properties) {
        let target = values
            .entry(ORIGINAL.to_owned())
            .or_insert_with(|| to_any_map(Properties::new()));
        if let Any::Map(target) = target {
            apply_delta(Arc::make_mut(target), original, keys);
        }
    }
}

fn apply_delta(values: &mut Properties, patch: &Properties, keys: &[&str]) {
    let before = patch.get(BEFORE).and_then(properties);
    for &key in keys {
        if values.get(key) != before.and_then(|before| before.get(key)) {
            continue;
        }
        match patch.get(key) {
            Some(Any::Null) => {
                values.remove(key);
            }
            Some(value) => {
                values.insert(key.to_owned(), value.clone());
            }
            None => {}
        }
    }
}

/// The cells that each cell without a style change of its own was copied from, nearest first.
fn copied_from(rows: &[Any], styles: &Properties) -> HashMap<String, Vec<String>> {
    rows.iter()
        .flat_map(|row| cells(row).unwrap_or_default())
        .filter_map(|cell| {
            let cell = properties(cell)?;
            let story = text(cell.get("story")?).filter(|story| !styles.contains_key(*story))?;
            let tc_pr = cell.get("tcPr").and_then(properties)?;
            let from: Vec<String> = [COPIED, "_sourceCellStory"]
                .into_iter()
                .filter_map(|key| tc_pr.get(key).and_then(text).map(str::to_owned))
                .collect();
            (!from.is_empty()).then(|| (story.to_owned(), from))
        })
        .collect()
}

/// The style change of the nearest cell that the one of `story` was copied from.
fn inherited<'a>(
    story: &str,
    copied: &HashMap<String, Vec<String>>,
    styles: &'a Properties,
) -> Option<&'a Any> {
    let mut at = story;
    for _ in 0..copied.len() {
        let from = copied.get(at)?;
        if let Some(patch) = styles.get(&from[0]) {
            return Some(patch);
        }
        at = &from[0];
        if !copied.contains_key(at) {
            break;
        }
    }
    styles.get(copied.get(story)?.last()?)
}

fn style_cells(row: &mut Any, styles: &Properties, copied: &HashMap<String, Vec<String>>) {
    let Any::Map(row) = row else { return };
    let Some(Any::Array(cells)) = Arc::make_mut(row).get_mut("cells") else {
        return;
    };
    for cell in Arc::make_mut(cells) {
        let Some(values) = properties(cell) else {
            continue;
        };
        let Some(story) = values.get("story").and_then(text).map(str::to_owned) else {
            continue;
        };
        if let Some(patch) = styles.get(&story).and_then(properties) {
            apply(cell, "tcPr", patch, CELL_KEYS);
        } else if let Some(patch) = inherited(&story, copied, styles).and_then(properties) {
            // The one it was copied from keeps the diagonals it draws to itself.
            let mut patch = patch.clone();
            if let Some(Any::Map(before)) = patch.get_mut(BEFORE) {
                clear_diagonals(Arc::make_mut(before));
            }
            apply(cell, "tcPr", &patch, CELL_KEYS);
            if let Any::Map(values) = cell
                && let Some(Any::Map(tc_pr)) = Arc::make_mut(values).get_mut("tcPr")
            {
                clear_diagonals(Arc::make_mut(tc_pr));
            }
        }
    }
}

pub(crate) fn project_rows<T: ReadTxn>(table: &MapRef, txn: &T, rows: &mut Any) {
    let Any::Array(rows) = rows else { return };
    let styles = cell_styles(table, txn);
    let anchors = row_anchors(table, txn);
    if !anchors.is_empty() {
        let original = Arc::clone(rows);
        for (row, key) in Arc::make_mut(rows)
            .iter_mut()
            .zip(row_keys(&original, &anchors))
        {
            if let Some(Out::Any(Any::Map(patch))) = table.get(txn, &key) {
                apply(row, "trPr", &patch, ROW_KEYS);
            }
        }
    }
    if let Some(styles) = styles {
        let copied = copied_from(rows, &styles);
        for row in Arc::make_mut(rows) {
            style_cells(row, &styles, &copied);
        }
    }
}

pub(crate) fn read_rows<T: ReadTxn>(table: &MapRef, txn: &T) -> Option<Out> {
    let mut value = table.get(txn, "rows")?;
    if let Out::Any(rows) = &mut value {
        project_rows(table, txn, rows);
    }
    Some(value)
}

pub(super) fn clear(txn: &mut TransactionMut<'_>, table: &MapRef) {
    let keys: Vec<String> = table
        .keys(txn)
        .filter(|key| private_key(key))
        .map(str::to_owned)
        .collect();
    for key in keys {
        table.remove(txn, &key);
    }
}
