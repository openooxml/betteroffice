use std::collections::{HashMap, HashSet};

use xlsx_model::numfmt::{builtin_format_code, format_value};
use xlsx_model::styles::FormatCode;
use xlsx_model::table_style::created_table_style;
use xlsx_model::{Cell, CellRange, CellRef, CellValue, CreatedTable, SheetId, Table, Workbook};

use crate::table_header::{MAX_TABLE_HEADER_CHARS, header_value_text};
use crate::{CellState, InvertedOp, Op, OpError, validate_defined_name};

const MAX_TABLES: usize = 65_536;

pub(crate) struct NewTable<'a> {
    pub sheet: SheetId,
    pub range: CellRange,
    pub name: &'a str,
    pub header_row: bool,
    pub totals_row: bool,
    pub style: Option<&'a str>,
}

/// Adds a table over existing cells. Its columns take their names from the header cells, which
/// become unique, non-empty text as in Excel.
pub(crate) fn add_table(
    workbook: &mut Workbook,
    new: &NewTable<'_>,
) -> Result<InvertedOp, OpError> {
    validate(workbook, new)?;
    let style = match new.style {
        Some(style) => created_table_style(style, &workbook.styles).ok_or_else(|| {
            OpError::InvalidTable(format!("{style:?} is not a built-in table style"))
        })?,
        None => Vec::new(),
    };
    let columns = column_names(workbook, new)?;
    let sheet = &mut workbook.sheets[new.sheet.0 as usize];
    let mut inverse = vec![Op::RestoreTable {
        name: new.name.to_owned(),
        index: workbook.tables.len(),
        table: None,
    }];
    if new.header_row {
        for (col, name) in (new.range.start.col..).zip(&columns) {
            let at = CellRef::new(new.range.start.row, col);
            let cell = sheet.cell(at);
            if matches_header(cell, name) {
                continue;
            }
            inverse.push(Op::SetCell {
                sheet: new.sheet,
                at,
                cell: cell.map(CellState::from).unwrap_or_default(),
            });
            sheet.set_cell(
                at,
                Cell {
                    value: CellValue::Text {
                        value: name.clone(),
                    },
                    style: sheet.effective_style(at),
                    formula: None,
                },
            );
        }
    }
    workbook.tables.push(Table {
        name: new.name.to_owned(),
        sheet: new.sheet,
        range: new.range,
        header_rows: u32::from(new.header_row),
        totals_rows: u32::from(new.totals_row),
        columns,
        style,
        filtered: false,
        created: Some(CreatedTable {
            style: new.style.map(str::to_owned),
        }),
    });
    Ok(InvertedOp(inverse))
}

fn matches_header(cell: Option<&Cell>, name: &str) -> bool {
    cell.is_some_and(|cell| {
        cell.formula.is_none() && matches!(&cell.value, CellValue::Text { value } if value == name)
    })
}

pub(crate) fn validate_restore(workbook: &Workbook, table: &Table) -> Result<(), OpError> {
    let Some(created) = &table.created else {
        return Ok(());
    };
    let new = NewTable {
        sheet: table.sheet,
        range: table.range,
        name: &table.name,
        header_row: table.header_rows != 0,
        totals_row: table.totals_rows != 0,
        style: created.style.as_deref(),
    };
    validate(workbook, &new).map_err(|error| OpError::TableHeaderUnsupported(error.to_string()))?;
    if new.header_row {
        let sheet = &workbook.sheets[new.sheet.0 as usize];
        for (col, name) in (new.range.start.col..).zip(&table.columns) {
            let at = CellRef::new(new.range.start.row, col);
            if !matches_header(sheet.cell(at), name) {
                return Err(OpError::TableHeaderUnsupported(format!(
                    "table {} needs header {name:?} at {}",
                    table.name,
                    at.to_a1()
                )));
            }
        }
    }
    Ok(())
}

fn validate(workbook: &Workbook, new: &NewTable<'_>) -> Result<(), OpError> {
    let sheet = workbook
        .sheet(new.sheet)
        .ok_or(OpError::SheetNotFound(new.sheet))?;
    let refuse = |message: String| Err(OpError::InvalidTable(message));
    let NewTable { range, name, .. } = *new;
    if range.start.row > range.end.row
        || range.start.col > range.end.col
        || range.end.row >= xlsx_model::MAX_ROWS
        || range.end.col >= xlsx_model::MAX_COLS
    {
        return refuse("the table range is outside the sheet".into());
    }
    let bands = u32::from(new.header_row) + u32::from(new.totals_row);
    if range.end.row - range.start.row < bands {
        return refuse(format!(
            "a table needs at least one data row; {} leaves none beside its header and totals rows",
            range.to_a1()
        ));
    }
    if workbook.tables.len() >= MAX_TABLES {
        return refuse("the workbook has too many tables".into());
    }
    let folded = name.to_lowercase();
    if workbook
        .tables
        .iter()
        .any(|table| table.name.to_lowercase() == folded)
    {
        return refuse(format!("a table named {name:?} already exists"));
    }
    if workbook
        .defined_names
        .iter()
        .any(|defined| defined.name.to_lowercase() == folded)
    {
        return refuse(format!("{name:?} is already a defined name"));
    }
    if folded == "true"
        || folded == "false"
        || validate_defined_name(workbook, name, None, true).is_err()
    {
        return refuse(format!(
            "{name:?} is not a valid table name: use letters, digits, `_` and `.`, start with a \
             letter or `_`, and avoid cell references, TRUE and FALSE"
        ));
    }
    if let Some(table) = workbook
        .tables
        .iter()
        .find(|table| table.sheet == new.sheet && table.range.overlaps(&range))
    {
        return refuse(format!("the range overlaps table {:?}", table.name));
    }
    if let Some(merged) = sheet.merges.iter().find(|merged| merged.overlaps(&range)) {
        return refuse(format!(
            "the range overlaps merged cells {}",
            merged.to_a1()
        ));
    }
    if let Some((_, spill)) = sheet
        .array_formulas()
        .find(|(_, spill)| spill.start != spill.end && spill.overlaps(&range))
    {
        return refuse(format!(
            "the range overlaps array formula {}",
            spill.to_a1()
        ));
    }
    if sheet
        .auto_filter
        .as_ref()
        .is_some_and(|filter| filter.range.overlaps(&range))
    {
        return refuse(
            "the range overlaps the sheet's auto filter; remove the filter first".into(),
        );
    }
    Ok(())
}

fn column_names(workbook: &Workbook, new: &NewTable<'_>) -> Result<Vec<String>, OpError> {
    let columns = new.range.start.col..=new.range.end.col;
    if !new.header_row {
        return Ok((1..=columns.count())
            .map(|index| format!("Column{index}"))
            .collect());
    }
    let sheet = &workbook.sheets[new.sheet.0 as usize];
    let captions = columns
        .map(|col| {
            let at = CellRef::new(new.range.start.row, col);
            let Some(cell) = sheet.cell(at) else {
                return Ok(String::new());
            };
            if cell.formula.is_some() {
                return Err(OpError::InvalidTable(format!(
                    "header cell {} holds a formula; table headers must be text",
                    at.to_a1()
                )));
            }
            Ok(caption(workbook, cell))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let authored = captions
        .iter()
        .map(|caption| caption.to_lowercase())
        .collect::<HashSet<_>>();
    let mut taken = HashSet::new();
    let mut suffixes = HashMap::<String, u32>::new();
    captions
        .into_iter()
        .enumerate()
        .map(|(index, caption)| {
            let folded = caption.to_lowercase();
            let name = if !caption.is_empty() && !taken.contains(&folded) {
                caption
            } else {
                let (base, first) = if caption.is_empty() {
                    ("Column", 1)
                } else {
                    (caption.as_str(), 2)
                };
                let suffix = suffixes.entry(folded).or_insert(first);
                loop {
                    let name = format!("{base}{suffix}");
                    *suffix += 1;
                    let folded = name.to_lowercase();
                    if !authored.contains(&folded) && !taken.contains(&folded) {
                        break name;
                    }
                }
            };
            if name.chars().count() > MAX_TABLE_HEADER_CHARS {
                return Err(OpError::InvalidTable(format!(
                    "header cell {} exceeds Excel's {MAX_TABLE_HEADER_CHARS}-character limit",
                    CellRef::new(new.range.start.row, new.range.start.col + index as u32).to_a1()
                )));
            }
            taken.insert(name.to_lowercase());
            Ok(name)
        })
        .collect()
}

/// A header's text as displayed, so a date header keeps its date.
fn caption(workbook: &Workbook, cell: &Cell) -> String {
    if let CellValue::Number { .. } = cell.value {
        let code = match workbook.styles.format_code_for(cell.style.unwrap_or(0)) {
            FormatCode::Custom(code) => code.to_owned(),
            FormatCode::Builtin(id) => builtin_format_code(id).unwrap_or("General").to_owned(),
        };
        let text = format_value(&cell.value, &code, workbook.date_system).text;
        if !text.is_empty() {
            return text;
        }
    }
    header_value_text(&cell.value)
}
