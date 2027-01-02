//! Changing what a table's style draws: its `w:tblStyle` and `w:tblLook`.
//!
//! Seeding a package table writes the borders, shading and cell margins of its style into every
//! cell. The first change to the style takes those values back out, so that the cells hold only
//! their own formatting, and marks the table [`LIVE_STYLE`]: rendering then resolves the style as
//! it does for a table inserted in the session.

use super::*;
use crate::seed::{SourceMetadata, any_from_value, cell_margin_sides};

/// `tblPr` key of a package table whose cells no longer carry the values of its style.
pub(crate) const LIVE_STYLE: &str = "_liveStyle";

/// The `backgroundColor` of a cell that hides the fill of the table style and paints none.
pub(crate) const NO_FILL: &str = "auto";

/// `tblPr` key of a package table whose style was replaced: what its source cells drew over the old
/// one is gone, also for the cells copied from them.
const RESTYLED: &str = "_restyled";

const ORIGINAL: &str = "_originalFormatting";
const SIDES: [&str; 4] = ["top", "right", "bottom", "left"];
/// The named flags of `w:tblLook` with their bits in its legacy hex value.
const LOOK_FLAGS: [(&str, u32); 6] = [
    ("firstRow", 0x0020),
    ("lastRow", 0x0040),
    ("firstColumn", 0x0080),
    ("lastColumn", 0x0100),
    ("noHBand", 0x0200),
    ("noVBand", 0x0400),
];
/// The look of a table without a `w:tblLook`.
const DEFAULT_LOOK: u32 = 0x04a0;

type Properties = HashMap<String, Any>;

fn map(value: Option<&Any>) -> Option<&Properties> {
    match value {
        Some(Any::Map(map)) => Some(map),
        _ => None,
    }
}

/// Drops `keys` from the properties and from the original formatting they carry.
fn forget(properties: &mut Properties, keys: &[&str]) {
    for key in keys {
        properties.remove(*key);
    }
    if let Some(original) = map(properties.get(ORIGINAL))
        && keys.iter().any(|key| original.contains_key(*key))
    {
        let mut original = original.clone();
        for key in keys {
            original.remove(*key);
        }
        properties.insert(ORIGINAL.to_owned(), to_any_map(original));
    }
}

/// Whether the table's style shows through where a cell sets nothing of its own.
pub(super) fn paints_live(tbl_pr: &Properties) -> bool {
    style_id(tbl_pr).is_some()
        && (tbl_pr.contains_key(LIVE_STYLE) || !tbl_pr.contains_key(ORIGINAL))
}

pub(super) fn valid_look(value: &Any) -> bool {
    map(Some(value)).is_some_and(|flags| {
        !flags.is_empty()
            && flags.iter().all(|(key, value)| {
                LOOK_FLAGS.iter().any(|(flag, _)| flag == key) && matches!(value, Any::Bool(_))
            })
    })
}

/// The look a table has: its own, else that of its style.
fn effective_look(tbl_pr: &Properties, source: Option<&SourceMetadata>) -> Option<Any> {
    if let Some(own) = tbl_pr.get("look").filter(|look| map(Some(look)).is_some()) {
        return Some(own.clone());
    }
    let source = source?;
    let style = style_id(tbl_pr).filter(|_| !names_missing_style(tbl_pr, source));
    any_from_value(source.table_style_look(style)?).ok()
}

/// The bits of `look` and whether each of [`LOOK_FLAGS`] is on in it.
fn look_flags(look: Option<&Any>) -> (u32, [bool; LOOK_FLAGS.len()]) {
    let look = map(look);
    let flag = |key: &str| match look.and_then(|look| look.get(key)) {
        Some(Any::Bool(flag)) => Some(*flag),
        _ => None,
    };
    let named = LOOK_FLAGS.iter().any(|(key, _)| flag(key).is_some());
    let bits = match look.map(|look| look.get("value")) {
        None => DEFAULT_LOOK,
        Some(Some(Any::String(value))) => u32::from_str_radix(value.trim(), 16).unwrap_or(0),
        Some(_) => 0,
    };
    let flags = LOOK_FLAGS.map(|(key, bit)| {
        if named {
            flag(key) == Some(true)
        } else {
            bits & bit != 0
        }
    });
    (bits, flags)
}

/// Every style option of a table by name, as its own look or else that of its style sets it.
pub(super) fn table_look(tbl_pr: &Properties, source: Option<&SourceMetadata>) -> Value {
    let (_, flags) = look_flags(effective_look(tbl_pr, source).as_ref());
    LOOK_FLAGS
        .iter()
        .zip(flags)
        .map(|((key, _), on)| ((*key).to_owned(), Value::Bool(on)))
        .collect::<serde_json::Map<_, _>>()
        .into()
}

/// The look of a table with the flags of `patch` set.
pub(super) fn merged_look(
    tbl_pr: &Properties,
    patch: &Any,
    source: Option<&SourceMetadata>,
) -> Any {
    let (bits, flags) = look_flags(effective_look(tbl_pr, source).as_ref());
    let mut value = bits & !LOOK_FLAGS.iter().fold(0, |mask, (_, bit)| mask | bit);
    let mut look = HashMap::new();
    for ((key, bit), current) in LOOK_FLAGS.into_iter().zip(flags) {
        let on = match map(Some(patch)).and_then(|patch| patch.get(key)) {
            Some(Any::Bool(on)) => *on,
            _ => current,
        };
        if on {
            value |= bit;
        }
        look.insert(key.to_owned(), Any::Bool(on));
    }
    look.insert("value".to_owned(), Any::from(format!("{value:04X}")));
    to_any_map(look)
}

/// Whether the file names a style for the table that it does not define. Such a table keeps the
/// name but shows no style, even if it is that of a built-in one.
pub(crate) fn names_missing_style(tbl_pr: &Properties, source: &SourceMetadata) -> bool {
    map(tbl_pr.get(ORIGINAL))
        .and_then(style_id)
        .is_some_and(|id| !source.defines_table_style(id))
}

/// Clears the fill of a cell, and hides the one its table style gives it: a cell that sets no fill
/// shows that of the style.
pub(super) fn clear_fill(tc_pr: &mut Properties, tbl_pr: &Properties) {
    let text = |key: &str| matches!(tc_pr.get(key), Some(Any::String(_)));
    let own = map(tc_pr.get(ORIGINAL)).is_some_and(|own| own.contains_key("shading"));
    let seeded = text("_originalResolvedFill") && !own;
    let hides =
        paints_live(tbl_pr) || seeded || (style_id(tbl_pr).is_some() && text("backgroundColor"));
    if hides {
        tc_pr.insert("backgroundColor".to_owned(), Any::from(NO_FILL));
    } else {
        tc_pr.remove("backgroundColor");
    }
}

/// The styles that package tables but `table` name although the file does not define them.
fn missing_styles<T: ReadTxn>(
    txn: &T,
    table: &MapRef,
    source: &SourceMetadata,
) -> BTreeSet<String> {
    let Some(stories) = txn.get_map(crate::STORIES) else {
        return BTreeSet::new();
    };
    crate::live_stories(&stories, txn)
        .filter_map(|(_, story)| match story {
            Out::YText(story) => Some(story),
            _ => None,
        })
        .flat_map(|story| story.diff(txn, YChange::identity))
        .filter_map(|diff| match diff.insert {
            Out::YMap(map)
                if map != *table && map_string(&map, txn, KIND_KEY).as_deref() == Some("table") =>
            {
                match map.get(txn, "tblPr") {
                    Some(Out::Any(Any::Map(tbl_pr))) => Some(tbl_pr),
                    _ => None,
                }
            }
            _ => None,
        })
        .filter(|tbl_pr| names_missing_style(tbl_pr, source))
        .filter_map(|tbl_pr| style_id(map(tbl_pr.get(ORIGINAL))?).map(str::to_owned))
        .collect()
}

/// The cell margins the style of a table sets, top, right, bottom and left in twips.
pub(crate) fn style_cell_margins(tbl_pr: &Properties, source: &SourceMetadata) -> [Option<f64>; 4] {
    let style = style_id(tbl_pr).filter(|_| !names_missing_style(tbl_pr, source));
    source.table_cell_margins(style, tbl_pr.get("bidi") == Some(&Any::Bool(true)))
}

pub(super) fn style_id(properties: &Properties) -> Option<&str> {
    match properties.get("styleId") {
        Some(Any::String(id)) => Some(id),
        _ => None,
    }
}

/// Takes the values of the style a package table was seeded with out of its cells.
pub(super) fn release_style(data: &mut TableData, source: Option<&SourceMetadata>) -> OpResult<()> {
    let Some(mut original) = map(data.tbl_pr.get(ORIGINAL)).cloned() else {
        return Ok(());
    };
    if data.tbl_pr.contains_key(LIVE_STYLE) {
        return Ok(());
    }
    let source = source.ok_or_else(|| invalid("the styles of the document are not loaded"))?;
    if names_missing_style(&data.tbl_pr, source) {
        original.remove("styleId");
    }
    let seeded = seeded_borders(data, &original, source)?;
    let bidi = data.tbl_pr.get("bidi") == Some(&Any::Bool(true));
    let sides = |margins: Option<&Any>| {
        let margins = margins.and_then(|margins| serde_json::to_value(margins).ok());
        cell_margin_sides(margins.as_ref(), bidi)
    };
    let table_margins = sides(data.tbl_pr.get("cellMargins"));
    keep_own_margins(
        &mut data.tbl_pr,
        "cellMargins",
        sides(original.get("cellMargins")),
        source.table_cell_margins(style_id(&original), bidi),
        &sides,
    );
    let originals: HashMap<String, Any> = data
        .rows
        .iter()
        .flat_map(|row| &row.cells)
        .filter_map(|cell| Some((cell.story.clone(), cell.tc_pr.get(ORIGINAL)?.clone())))
        .collect();
    for cell in data.rows.iter_mut().flat_map(|row| &mut row.cells) {
        let own = cell.tc_pr.get(ORIGINAL).cloned().or_else(|| {
            match cell.tc_pr.get("_sourceCellStory") {
                Some(Any::String(story)) => originals.get(story.as_ref()).cloned(),
                _ => None,
            }
        });
        let own = map(own.as_ref());
        let own_property = |key: &str| own.and_then(|own| own.get(key));
        if let Some(live) = map(cell.tc_pr.get("borders")) {
            let own = map(own_property("borders"));
            let seeded = map(seeded.get(&cell.story));
            let draws = |borders: Option<&Properties>, side: &str, edge: &Any| {
                borders.and_then(|borders| borders.get(side)) == Some(edge)
            };
            let kept: Properties = live
                .iter()
                .filter(|(side, edge)| draws(own, side, edge) || !draws(seeded, side, edge))
                .map(|(side, edge)| (side.clone(), edge.clone()))
                .collect();
            if kept.is_empty() {
                cell.tc_pr.remove("borders");
            } else {
                cell.tc_pr.insert("borders".to_owned(), to_any_map(kept));
            }
        }
        let fill = |key: &str| matches!(cell.tc_pr.get(key), Some(Any::String(_)));
        if own_property("shading").is_some() {
            // The cells copied from one whose own shading paints nothing do not carry that shading.
            if !fill("backgroundColor") && !fill("_originalResolvedFill") {
                cell.tc_pr
                    .insert("backgroundColor".to_owned(), Any::from(NO_FILL));
            }
        } else {
            let seeded = cell.tc_pr.remove("_originalResolvedFill");
            if seeded.is_some() && cell.tc_pr.get("backgroundColor") == seeded.as_ref() {
                cell.tc_pr.remove("backgroundColor");
            }
        }
        keep_own_margins(
            &mut cell.tc_pr,
            "margins",
            sides(own_property("margins")),
            table_margins,
            &sides,
        );
    }
    data.tbl_pr.insert(LIVE_STYLE.to_owned(), Any::Bool(true));
    Ok(())
}

/// What `before`, the payload of a table as the file holds it, becomes when its style is taken
/// out of its cells, if that is how `after` holds the table.
pub(crate) fn released_payload(
    before: &Value,
    after: &Value,
    source: Option<&SourceMetadata>,
) -> Option<Value> {
    let live = |payload: &Value| payload["tblPr"].get(LIVE_STYLE).is_some();
    if live(before) || !live(after) {
        return None;
    }
    let part = |key: &str| any_from_value(before[key].clone()).ok();
    let mut data = table_data(&part("tblPr")?, &part("grid")?, &part("rows")?).ok()?;
    release_style(&mut data, source).ok()?;
    serde_json::to_value(HashMap::from([
        ("tblPr", to_any_map(data.tbl_pr.clone())),
        ("grid", to_any_array(data.grid.clone())),
        ("rows", to_any_array(row_values(&data.rows))),
    ]))
    .ok()
}

/// Drops the sides of the margins under `key` that equal `inherited` and are not `own`.
fn keep_own_margins(
    properties: &mut Properties,
    key: &str,
    own: [Option<f64>; 4],
    inherited: [Option<f64>; 4],
    sides: &impl Fn(Option<&Any>) -> [Option<f64>; 4],
) {
    let live = sides(properties.remove(key).as_ref());
    let kept: Properties = (0..SIDES.len())
        .filter(|&side| own[side].is_some() || live[side] != inherited[side])
        .filter_map(|side| Some((SIDES[side].to_owned(), Any::Number(live[side]?))))
        .collect();
    if !kept.is_empty() {
        properties.insert(key.to_owned(), to_any_map(kept));
    }
}

/// The borders the style and the borders of the table as it was seeded draw around each cell.
fn seeded_borders(
    data: &TableData,
    original: &Properties,
    source: &SourceMetadata,
) -> OpResult<HashMap<String, Any>> {
    let json = |value: Option<&Any>| {
        value.map_or(Ok(serde_json::json!({})), |value| {
            serde_json::to_value(value).map_err(|error| invalid(error.to_string()))
        })
    };
    let rows = data
        .rows
        .iter()
        .map(|row| {
            let cells: Vec<Value> = row
                .cells
                .iter()
                .map(|cell| Ok(serde_json::json!({ "formatting": { "gridSpan": span(cell)?.1 } })))
                .collect::<OpResult<_>>()?;
            Ok(serde_json::json!({ "formatting": json(row.tr_pr.get(ORIGINAL))?, "cells": cells }))
        })
        .collect::<OpResult<Vec<Value>>>()?;
    let widths: Vec<Option<f64>> = data
        .grid
        .iter()
        .map(|width| any_number(Some(width)))
        .collect();
    let style = source.unseeded_table_style(
        serde_json::json!({
            "formatting": json(Some(&to_any_map(original.clone())))?,
            "columnWidths": widths,
            "rows": rows,
        }),
        None,
    );
    let mut seeded = HashMap::new();
    for anchor in anchors(data)?.0 {
        let start = anchor.column - omitted_columns(&data.rows[anchor.row], "gridBefore")?;
        let (borders, _) = style.cell(anchor.row, start, start + anchor.colspan, anchor.rowspan);
        if let Some(borders) = borders {
            let borders = any_from_value(borders).map_err(invalid)?;
            seeded.insert(anchor.cell.story, borders);
        }
    }
    Ok(seeded)
}

/// Gives a table with a [released](release_style) style the style `style_id`, or none for a null.
/// The borders and shading set over the old style go with it, as in Word; other formatting stays.
/// A built-in style takes an id that no other table names without a definition, or adding its
/// definition to the file would change that table.
pub(super) fn change_style<T: ReadTxn>(
    data: &mut TableData,
    style_id: &Any,
    source: &SourceMetadata,
    (txn, table): (&T, &MapRef),
) -> OpResult<()> {
    let style = match style_id {
        Any::String(id) => Some(
            source
                .table_style_id(id, || missing_styles(txn, table, source))
                .ok_or_else(|| invalid(format!("there is no table style {id}")))?,
        ),
        _ => None,
    };
    let was_styled = self::style_id(&data.tbl_pr).is_some();
    forget(
        &mut data.tbl_pr,
        &["styleId", "styleCascade", "borders", "shading"],
    );
    for cell in data.rows.iter_mut().flat_map(|row| &mut row.cells) {
        let look = [
            "borders",
            "shading",
            "backgroundColor",
            "_originalResolvedFill",
        ];
        forget(&mut cell.tc_pr, &look);
    }
    if let Some(style) = style {
        data.tbl_pr.insert("styleId".to_owned(), Any::from(style));
    }
    if data.tbl_pr.contains_key(ORIGINAL) {
        data.tbl_pr.insert(RESTYLED.to_owned(), Any::Bool(true));
    }
    keep_normal_margins(&mut data.tbl_pr, was_styled, source);
    Ok(())
}

/// Gives a table whose style was cleared the cell margins of Word's Normal Table where the document
/// does not define that style, and takes them back once the table has a style again.
fn keep_normal_margins(tbl_pr: &mut Properties, was_styled: bool, source: &SourceMetadata) {
    if source.defines_normal_table() || source.table_cell_margins(None, false) != [None; 4] {
        return;
    }
    let normal = ["left", "right"].map(|side| (side.to_owned(), Any::Number(108.0)));
    let normal = to_any_map(HashMap::from(normal));
    let own = map(tbl_pr.get(ORIGINAL)).is_some_and(|own| own.contains_key("cellMargins"));
    let margins = map(tbl_pr.get("cellMargins")).is_some();
    if style_id(tbl_pr).is_none() {
        if was_styled && !margins {
            tbl_pr.insert("cellMargins".to_owned(), normal);
        }
    } else if !own && tbl_pr.get("cellMargins") == Some(&normal) {
        tbl_pr.remove("cellMargins");
    }
}
