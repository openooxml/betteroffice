use std::collections::{HashMap, HashSet};

use quick_xml::Reader;
use quick_xml::events::Event;
use xlsx_calc::lexer::{
    TokKind, lex_for_rewrite, may_reference_table_column, rewrite_table_columns,
};
use xlsx_model::{CellRange, CellRef, CellValue, Table, Workbook};

use crate::ParseError;
use crate::axis::{AxisMap, SheetAxes};
use crate::package::{PreservedPackage, normalized_part_name};
use crate::xml::{
    collect_text, formula_text, next_event, reader, utf8_bom_len, xml_err, xstring_attribute_value,
};

use super::PartStore;

pub(super) fn changed_tables<'a>(
    workbook: &'a Workbook,
    package: &'a PreservedPackage,
    origins: &[Option<usize>],
) -> Vec<(&'a Table, &'a Table, &'a str)> {
    let originals = &package.original_workbook.tables;
    if originals.is_empty()
        || workbook.tables.is_empty()
        || (workbook.tables.len() == originals.len()
            && workbook
                .tables
                .iter()
                .zip(originals)
                .all(|(table, source)| {
                    origins.get(table.sheet.0 as usize).copied().flatten()
                        == Some(source.sheet.0 as usize)
                        && table.name == source.name
                        && table.columns == source.columns
                        && table.range == source.range
                }))
    {
        return Vec::new();
    }
    table_pairs(workbook, package, origins)
        .into_iter()
        .filter(|(table, source, _)| table.columns != source.columns || table.range != source.range)
        .collect()
}

fn table_pairs<'a>(
    workbook: &'a Workbook,
    package: &'a PreservedPackage,
    origins: &[Option<usize>],
) -> Vec<(&'a Table, &'a Table, &'a str)> {
    let mut sources = HashMap::<_, Vec<_>>::new();
    for (source, path) in package
        .original_workbook
        .tables
        .iter()
        .zip(&package.table_parts)
        .rev()
    {
        sources
            .entry((source.sheet.0 as usize, source.name.to_lowercase()))
            .or_default()
            .push((source, path.as_str()));
    }
    workbook
        .tables
        .iter()
        .filter(|table| table.created.is_none())
        .filter_map(|table| {
            let origin = origins.get(table.sheet.0 as usize).copied().flatten()?;
            let matches = sources.get_mut(&(origin, table.name.to_lowercase()))?;
            let same_range = matches
                .iter()
                .rposition(|(source, _)| source.range == table.range);
            let (source, path) = match same_range {
                Some(index) => matches.remove(index),
                None => matches.pop()?,
            };
            Some((table, source, path))
        })
        .collect()
}

impl PreservedPackage {
    #[doc(hidden)]
    pub fn validate_table_column_rename(
        &self,
        workbook: &Workbook,
        origins: &[Option<usize>],
        table: &Table,
        column: usize,
        caption: &str,
    ) -> Result<(), ParseError> {
        let pairs = table_pairs(workbook, self, origins);
        let (_, source, path) = pairs
            .iter()
            .copied()
            .find(|(target, _, _)| std::ptr::eq(*target, table))
            .ok_or_else(|| {
                ParseError::UnsupportedEdit(format!(
                    "cannot find source part for table {}",
                    table.name
                ))
            })?;
        let mut columns = table.columns.clone();
        *columns
            .get_mut(column)
            .ok_or_else(|| column_count_error(path))? = caption.to_owned();
        if columns != source.columns {
            let (path, bytes) =
                self.validate_table_change(workbook, table, source, path, &columns, Some(column))?;
            patch_names(path, bytes, &source.columns, &columns)?;
        }
        let renames = caption_renames(self, &pairs, Some((table, column, caption)));
        self.patch_table_formulas(&renames, |_, _| Ok(()))
    }

    fn validate_table_change(
        &self,
        workbook: &Workbook,
        table: &Table,
        source: &Table,
        path: &str,
        columns: &[String],
        proposed_column: Option<usize>,
    ) -> Result<(&str, &[u8]), ParseError> {
        let destination = self.table_part_destination(path, &table.name)?;
        let name = table.name.to_lowercase();
        let duplicate = |tables: &[Table]| {
            tables
                .iter()
                .filter(|table| table.name.to_lowercase() == name)
                .nth(1)
                .is_some()
        };
        if duplicate(&self.original_workbook.tables) || duplicate(&workbook.tables) {
            return Err(ParseError::UnsupportedEdit(format!(
                "cannot patch table {} in {path}: duplicate display name",
                table.name
            )));
        }
        if columns.len() != source.columns.len() {
            return Err(column_count_error(path));
        }
        validate_headers(workbook, table, columns, &source.columns, proposed_column)?;
        Ok(destination)
    }

    fn table_part_destination(&self, path: &str, table: &str) -> Result<(&str, &[u8]), ParseError> {
        reject_shared_part(self, path, table)?;
        let normalized = normalized_part_name(path);
        let mut destinations = self.parts.iter().filter(|(path, _)| {
            path.trim_start_matches('/')
                .eq_ignore_ascii_case(&normalized)
        });
        let (destination, bytes) = destinations
            .next()
            .ok_or_else(|| ParseError::MissingPart(path.to_owned()))?;
        if destinations.next().is_some() {
            return Err(ParseError::UnsupportedEdit(format!(
                "cannot patch table {table}: table part {path} has multiple destinations"
            )));
        }
        Ok((destination, bytes))
    }

    fn patch_table_formulas(
        &self,
        renames: &[CaptionRename<'_>],
        mut patched: impl FnMut(&str, Vec<u8>) -> Result<(), ParseError>,
    ) -> Result<(), ParseError> {
        if renames.is_empty() {
            return Ok(());
        }
        for (table, path) in self.original_workbook.tables.iter().zip(&self.table_parts) {
            let bytes = self
                .part_bytes(path)
                .ok_or_else(|| ParseError::MissingPart(path.clone()))?;
            if let Some(output) = patch_formulas(path, bytes, table, renames)? {
                let (destination, _) = self.table_part_destination(path, &table.name)?;
                patched(destination, output)?;
            }
        }
        Ok(())
    }
}

struct CaptionRename<'a> {
    table: &'a Table,
    sheet: &'a str,
    old: &'a str,
    new: &'a str,
}

fn caption_renames<'a>(
    package: &'a PreservedPackage,
    pairs: &[(&'a Table, &'a Table, &str)],
    proposal: Option<(&Table, usize, &'a str)>,
) -> Vec<CaptionRename<'a>> {
    let mut renames = Vec::new();
    for &(table, source, _) in pairs {
        let sheet = &package.original_workbook.sheets[source.sheet.0 as usize].name;
        for (index, (old, current)) in source.columns.iter().zip(&table.columns).enumerate() {
            let new = proposal
                .filter(|(target, column, _)| std::ptr::eq(table, *target) && *column == index)
                .map_or(current.as_str(), |(_, _, caption)| caption);
            if old.to_lowercase() != new.to_lowercase() {
                renames.push(CaptionRename {
                    table: source,
                    sheet,
                    old,
                    new,
                });
            }
        }
    }
    renames
}

impl PreservedPackage {
    /// The name of a table whose part [`table_names_cells`].
    #[doc(hidden)]
    pub fn table_with_cell_formula(&self) -> Option<&str> {
        let index = self.cell_formula_table.get_or_init(|| {
            let mut parts = self.table_parts.iter();
            parts.position(|path| self.part_bytes(path).is_some_and(table_names_cells))
        });
        let table = self.original_workbook.tables.get((*index)?)?;
        Some(&table.name)
    }
}

/// Whether a table part keeps a formula that names cells, or one that does not read. A save leaves
/// such a formula as it is.
#[doc(hidden)]
pub fn table_names_cells(part: &[u8]) -> bool {
    formulas_name_cells(part).unwrap_or(true)
}

fn formulas_name_cells(part: &[u8]) -> Result<bool, ParseError> {
    let mut xml = reader(part);
    let mut depth = 0;
    loop {
        match next_event(&mut xml, &mut depth)? {
            Event::Start(element)
                if matches!(
                    element.local_name().as_ref(),
                    b"calculatedColumnFormula" | b"totalsRowFormula"
                ) =>
            {
                let formula = collect_text(&mut xml, &mut depth)?;
                let names_cells = lex_for_rewrite(&formula).map_or(true, |tokens| {
                    tokens.iter().any(|token| {
                        matches!(
                            token.kind,
                            TokKind::Ref { .. }
                                | TokKind::Range { .. }
                                | TokKind::ColumnRange { .. }
                                | TokKind::RowRange { .. }
                                | TokKind::ThreeDRef { .. }
                        )
                    })
                });
                if names_cells {
                    return Ok(true);
                }
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

fn patch_formulas(
    path: &str,
    bytes: &[u8],
    table: &Table,
    renames: &[CaptionRename<'_>],
) -> Result<Option<Vec<u8>>, ParseError> {
    let mut xml = reader(bytes);
    let bom = utf8_bom_len(bytes);
    let mut depth = 0;
    let mut root = false;
    let mut columns = false;
    let mut column = false;
    let mut output = Vec::new();
    let mut cursor = 0;
    loop {
        match next_event(&mut xml, &mut depth)? {
            Event::Start(element) => {
                let name = element.local_name();
                let name = name.as_ref();
                match depth {
                    1 => root = name == b"table",
                    2 => columns = root && name == b"tableColumns",
                    3 => column = columns && name == b"tableColumn",
                    _ => {}
                }
                if !matches!(name, b"calculatedColumnFormula" | b"totalsRowFormula") {
                    continue;
                }
                let direct = depth == 4 && column;
                let start = bom + xml.buffer_position() as usize;
                let formula = collect_text(&mut xml, &mut depth)?;
                if !renames.iter().any(|rename| {
                    may_reference_table_column(
                        &formula,
                        &rename.table.name,
                        std::ptr::eq(table, rename.table),
                        rename.old,
                    )
                }) {
                    continue;
                }
                let rewritten = rewrite_table_columns(&formula, |scope, name, caption| {
                    renames.iter().find_map(|rename| {
                        let matches = if name.is_empty() {
                            std::ptr::eq(table, rename.table)
                        } else {
                            name.to_lowercase() == rename.table.name.to_lowercase()
                                && scope.is_none_or(|scope| {
                                    scope.to_lowercase() == rename.sheet.to_lowercase()
                                })
                        };
                        (matches && caption.to_lowercase() == rename.old.to_lowercase())
                            .then_some(rename.new)
                    })
                })
                .map_err(|error| {
                    ParseError::UnsupportedEdit(format!(
                        "cannot rewrite formula in {path}: {error}"
                    ))
                })?;
                if let Some(rewritten) = rewritten {
                    let tail = &bytes[start..bom + xml.buffer_position() as usize];
                    let end = tail.iter().rposition(|&byte| byte == b'<');
                    let Some(end) = end.filter(|&end| direct && !tail[..end].contains(&b'<'))
                    else {
                        return Err(ParseError::UnsupportedEdit(format!(
                            "cannot patch formula text in {path}"
                        )));
                    };
                    output.extend_from_slice(&bytes[cursor..start]);
                    output.extend_from_slice(formula_text(&rewritten).as_bytes());
                    cursor = start + end;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((cursor != 0).then(|| {
        output.extend_from_slice(&bytes[cursor..]);
        output
    }))
}

pub(super) fn patch_table_parts(
    workbook: &Workbook,
    package: &PreservedPackage,
    changes: &[(&Table, &Table, &str)],
    sheet_axes: &[Option<SheetAxes>],
    parts: &mut PartStore<'_>,
) -> Result<(), ParseError> {
    let axes = |table: &Table| sheet_axes.get(table.sheet.0 as usize)?.as_ref();
    if changes.is_empty() {
        return Ok(());
    }
    let mut names = HashMap::new();
    for &(table, source, path) in changes {
        let (destination, bytes) = if table.columns == source.columns {
            package.table_part_destination(path, &table.name)?
        } else {
            package.validate_table_change(workbook, table, source, path, &table.columns, None)?
        };
        names.insert(
            normalized_part_name(path),
            (destination, bytes, source, table),
        );
    }
    let renames = caption_renames(package, changes, None);
    package.patch_table_formulas(&renames, |path, mut bytes| {
        if let Some((_, _, source, table)) = names.remove(&normalized_part_name(path)) {
            bytes = patch_table(path, &bytes, source, table, axes(table))?;
        }
        parts.set(path.to_owned(), bytes)
    })?;
    for (_, (path, bytes, source, table)) in names {
        let patched = patch_table(path, bytes, source, table, axes(table))?;
        parts.set(path.to_owned(), patched)?;
    }
    Ok(())
}

fn patch_table(
    path: &str,
    bytes: &[u8],
    source: &Table,
    table: &Table,
    axes: Option<&SheetAxes>,
) -> Result<Vec<u8>, ParseError> {
    let bytes = if source.columns == table.columns {
        bytes.to_vec()
    } else {
        patch_names(path, bytes, &source.columns, &table.columns)?
    };
    if source.range == table.range {
        return Ok(bytes);
    }
    patch_ranges(path, &bytes, source.range, table.range, axes)
}

/// Where the rows and columns of a sort range are now, within its table; `None` when all of its
/// rows or all of its columns were deleted.
fn sorted_range(
    source: CellRange,
    axes: Option<&SheetAxes>,
    table: CellRange,
) -> Option<CellRange> {
    let span = |axis: Option<&AxisMap>, first: u32, last: u32, low: u32, high: u32| {
        let (first, last) = match axis {
            Some(axis) => {
                let ranges = axis.current_ranges(first..last + 1);
                (
                    ranges.iter().map(|range| range.start).min()?,
                    ranges.iter().map(|range| range.end).max()? - 1,
                )
            }
            None => (first, last),
        };
        let (first, last) = (first.max(low), last.min(high));
        (first <= last).then_some((first, last))
    };
    let (top, bottom) = span(
        axes.map(|axes| &axes.rows),
        source.start.row,
        source.end.row,
        table.start.row,
        table.end.row,
    )?;
    let (left, right) = span(
        axes.map(|axes| &axes.cols),
        source.start.col,
        source.end.col,
        table.start.col,
        table.end.col,
    )?;
    Some(CellRange::new(
        CellRef::new(top, left),
        CellRef::new(bottom, right),
    ))
}

/// Moves the table and filter ranges of the table part as the table moved, and its sort ranges
/// as their own cells did. A sort whose cells are all gone is removed.
fn patch_ranges(
    path: &str,
    source: &[u8],
    old: CellRange,
    new: CellRange,
    axes: Option<&SheetAxes>,
) -> Result<Vec<u8>, ParseError> {
    let invalid = || ParseError::UnsupportedEdit(format!("cannot move a range in {path}"));
    let shift = |value: u32, old: u32, new: u32, (first, last): (u32, u32)| {
        let moved = i64::from(value) + i64::from(new) - i64::from(old);
        moved.clamp(first.into(), last.into()) as u32
    };
    let rows = (new.start.row, new.end.row);
    let cols = (new.start.col, new.end.col);
    let bom = utf8_bom_len(source);
    let mut reader = Reader::from_reader(source);
    let mut output = Vec::with_capacity(source.len());
    let mut cursor = 0;
    loop {
        let before = bom + reader.buffer_position() as usize;
        let (element, empty) = match reader.read_event().map_err(xml_err)? {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::Eof => break,
            _ => continue,
        };
        let sort = match element.local_name().as_ref() {
            b"table" | b"autoFilter" => false,
            b"sortState" | b"sortCondition" | b"richSortCondition" => true,
            _ => continue,
        };
        let Some(attribute) = element.try_get_attribute(b"ref").map_err(xml_err)? else {
            continue;
        };
        let text = std::str::from_utf8(&attribute.value).map_err(|_| invalid())?;
        let range = CellRange::parse_a1(text).map_err(|_| invalid())?;
        let moved = if sort {
            let Some(moved) = sorted_range(range, axes, new) else {
                output.extend_from_slice(&source[cursor..before]);
                if !empty {
                    reader.read_to_end(element.name()).map_err(xml_err)?;
                }
                cursor = bom + reader.buffer_position() as usize;
                continue;
            };
            moved
        } else {
            let start = CellRef::new(
                shift(range.start.row, old.start.row, new.start.row, rows),
                shift(range.start.col, old.start.col, new.start.col, cols),
            );
            let end = CellRef::new(
                shift(range.end.row, old.end.row, new.end.row, rows).max(start.row),
                shift(range.end.col, old.end.col, new.end.col, cols).max(start.col),
            );
            CellRange::new(start, end)
        };
        let start = attribute.value.as_ptr().addr() - source.as_ptr().addr();
        output.extend_from_slice(&source[cursor..start]);
        output.extend_from_slice(moved.to_a1().as_bytes());
        cursor = start + attribute.value.len();
    }
    output.extend_from_slice(&source[cursor..]);
    Ok(output)
}

fn reject_shared_part(
    package: &PreservedPackage,
    path: &str,
    table_name: &str,
) -> Result<(), ParseError> {
    let normalized = normalized_part_name(path);
    if package
        .table_parts
        .iter()
        .filter(|path| {
            path.trim_start_matches('/')
                .eq_ignore_ascii_case(&normalized)
        })
        .nth(1)
        .is_some()
    {
        return Err(ParseError::UnsupportedEdit(format!(
            "cannot patch table {table_name}: table part {path} is shared"
        )));
    }
    Ok(())
}

pub(super) fn validate_headers(
    workbook: &Workbook,
    table: &Table,
    columns: &[String],
    original: &[String],
    proposed_column: Option<usize>,
) -> Result<(), ParseError> {
    let sheet = &workbook.sheets[table.sheet.0 as usize];
    let start = table.range.start;
    let width = table.range.end.col - start.col + 1;
    if table.header_rows == 0 || columns.len() != width as usize {
        return Err(ParseError::UnsupportedEdit(format!(
            "table {} does not have a header cell for each column",
            table.name
        )));
    }
    let mut seen = HashSet::new();
    for (index, (caption, original)) in columns.iter().zip(original).enumerate() {
        let at = CellRef::new(start.row, start.col + index as u32);
        let folded = caption.to_lowercase();
        let matches = proposed_column == Some(index)
            || sheet.cell(at).is_some_and(|cell| {
                cell.formula.is_none()
                    && matches!(
                        &cell.value,
                        CellValue::Text { value }
                            if value == caption
                                || caption == original && value.to_lowercase() == folded
                    )
            });
        if caption.is_empty() || !matches || !seen.insert(folded) {
            return Err(ParseError::UnsupportedEdit(format!(
                "table {} column {} ({}) needs non-empty, unique text matching its caption",
                table.name,
                index + 1,
                at.to_a1()
            )));
        }
    }
    Ok(())
}

fn column_count_error(path: &str) -> ParseError {
    ParseError::UnsupportedEdit(format!("table column count does not match {path}"))
}

fn patch_names(
    path: &str,
    source: &[u8],
    original: &[String],
    names: &[String],
) -> Result<Vec<u8>, ParseError> {
    let mut reader = Reader::from_reader(source);
    let mut output = Vec::with_capacity(source.len());
    let mut cursor = 0;
    let mut ordinal = 0;
    let mut depth = 0;
    let mut root = false;
    let mut columns = false;
    loop {
        let element = match reader.read_event().map_err(xml_err)? {
            Event::Start(element) => {
                let is_column =
                    columns && depth == 2 && element.local_name().as_ref() == b"tableColumn";
                if depth == 0 {
                    root = element.local_name().as_ref() == b"table";
                } else if root && depth == 1 {
                    columns = element.local_name().as_ref() == b"tableColumns";
                }
                depth += 1;
                if !is_column {
                    continue;
                }
                element
            }
            Event::Empty(element)
                if columns && depth == 2 && element.local_name().as_ref() == b"tableColumn" =>
            {
                element
            }
            Event::End(_) => {
                depth -= 1;
                if depth == 1 {
                    columns = false;
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let (Some(old), Some(new)) = (original.get(ordinal), names.get(ordinal)) else {
            return Err(column_count_error(path));
        };
        ordinal += 1;
        if old == new {
            continue;
        }
        let name = element
            .try_get_attribute(b"name")
            .map_err(xml_err)?
            .ok_or_else(|| ParseError::Malformed(format!("missing table column name in {path}")))?;
        let start = name
            .value
            .as_ptr()
            .addr()
            .checked_sub(source.as_ptr().addr())
            .filter(|start| {
                *start >= cursor
                    && source
                        .get(*start..)
                        .is_some_and(|tail| tail.starts_with(&name.value))
            })
            .ok_or_else(|| {
                ParseError::Malformed(format!("invalid table column name span in {path}"))
            })?;
        output.extend_from_slice(&source[cursor..start]);
        output.extend_from_slice(xstring_attribute_value(new).as_bytes());
        cursor = start + name.value.len();
    }
    if ordinal != names.len() {
        return Err(column_count_error(path));
    }
    output.extend_from_slice(&source[cursor..]);
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_model::{Cell, SheetId};

    const PATH: &str = "xl/tables/table1.xml";
    const TABLE: &str = r#"<table displayName="Sales" ref="A1:A2"><tableColumns count="1"><tableColumn name="Old"/></tableColumns></table>"#;

    #[test]
    fn patch_names_keeps_surrounding_bytes() {
        let source = b"\xEF\xBB\xBF<table xmlns:m='urn:test'><tableColumns>\n  \
            <m:tableColumn id='1' name='Old'/>\n  \
            <tableColumn name=\"Other &amp; name\" id=\"2\"><ext/></tableColumn>\n\
            <extLst><tableColumn name='Inside extension'/></extLst>\n\
            </tableColumns><extLst><tableColumns><tableColumn name='Outside columns'/>\
            </tableColumns></extLst></table>";
        let original = vec!["Old".into(), "Other & name".into()];
        let renamed = ["A&'\t_x0041_".into(), "Other & name".into()];
        let expected = b"\xEF\xBB\xBF<table xmlns:m='urn:test'><tableColumns>\n  \
            <m:tableColumn id='1' name='A&amp;&apos;_x0009__x005F_x0041_'/>\n  \
            <tableColumn name=\"Other &amp; name\" id=\"2\"><ext/></tableColumn>\n\
            <extLst><tableColumn name='Inside extension'/></extLst>\n\
            </tableColumns><extLst><tableColumns><tableColumn name='Outside columns'/>\
            </tableColumns></extLst></table>";
        let parsed = crate::parse_workbook(&crate::tests::package_with_table(
            std::str::from_utf8(source)
                .unwrap()
                .replace("<table ", "<table displayName='Sales' ref='A1:B2' ")
                .as_str(),
        ))
        .unwrap();
        assert_eq!(parsed.tables[0].columns, original);
        let output = patch_names("table.xml", source, &original, &renamed).unwrap();
        assert_eq!(output.as_slice(), expected.as_slice());
        assert!(patch_names("table.xml", source, &original, &renamed[..1]).is_err());
    }

    #[test]
    fn a_shared_part_cannot_be_patched() {
        let mut parsed =
            crate::parse_workbook_with_owned_package(crate::tests::package_with_table(TABLE))
                .unwrap();
        let package = &mut parsed.package;
        let mut shared = package.original_workbook.tables[0].clone();
        shared.sheet = SheetId(1);
        shared.name = "Other".into();
        package.original_workbook.tables.push(shared);
        package.table_parts.push(PATH.to_owned());
        parsed.workbook.tables[0].columns[0] = "New".into();
        let mut parts = PartStore::new(&package.parts);
        let changes = changed_tables(&parsed.workbook, package, &[Some(0)]);
        let error =
            patch_table_parts(&parsed.workbook, package, &changes, &[], &mut parts).unwrap_err();
        assert!(error.to_string().contains("is shared"));
        assert_eq!(parts.get(PATH), Some(TABLE.as_bytes()));
    }

    #[test]
    fn case_variant_parts_are_ambiguous_only_if_patched() {
        let mut parsed =
            crate::parse_workbook_with_owned_package(crate::tests::package_with_table(TABLE))
                .unwrap();
        let package = &mut parsed.package;
        package
            .parts
            .push((PATH.to_ascii_uppercase(), TABLE.as_bytes().to_vec()));
        assert!(changed_tables(&parsed.workbook, package, &[Some(0)]).is_empty());
        parsed.workbook.tables[0].columns[0] = "New".into();
        let mut parts = PartStore::new(&package.parts);
        let changes = changed_tables(&parsed.workbook, package, &[Some(0)]);
        let error =
            patch_table_parts(&parsed.workbook, package, &changes, &[], &mut parts).unwrap_err();
        assert!(error.to_string().contains("multiple destinations"));
    }

    /// Excel writes a sort by icon or by the field of a rich value as an extension of its state.
    #[test]
    fn a_sort_by_a_rich_value_follows_its_rows() {
        let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
        let mut axes = SheetAxes::default();
        axes.rows.insert(0, 2);
        let part = |table: &str, sort: &str| {
            format!(
                r#"<table ref="{table}"><sortState ref="{sort}"><extLst><ext uri="u" xmlns:xlrd2="r"><xlrd2:richSortCondition ref="{sort}" richSortKey="k"/></ext></extLst></sortState></table>"#
            )
        };
        let moved = patch_ranges(
            "t",
            part("A1:B9", "A3:A4").as_bytes(),
            range("A1:B9"),
            range("A3:B11"),
            Some(&axes),
        )
        .unwrap();
        assert_eq!(String::from_utf8(moved).unwrap(), part("A3:B11", "A5:A6"));
    }

    #[test]
    fn a_sort_range_shorter_than_its_table_follows_its_own_cells() {
        let moved = |table: &str, edit: fn(&mut SheetAxes)| {
            let mut axes = SheetAxes::default();
            edit(&mut axes);
            let range = |a1: &str| CellRange::parse_a1(a1).unwrap();
            let part = b"\xEF\xBB\xBF<table ref=\"A1:B100\"><autoFilter ref=\"A1:B100\"/>\
                <sortState ref=\"A2:B3\"><sortCondition ref=\"B2:B3\"/></sortState><tail/></table>";
            let output =
                patch_ranges("t", part, range("A1:B100"), range(table), Some(&axes)).unwrap();
            String::from_utf8(output).unwrap()
        };
        let sorted = |table: &str, sort: &str, condition: &str| {
            format!(
                "\u{feff}<table ref=\"{table}\"><autoFilter ref=\"{table}\"/>\
                 <sortState ref=\"{sort}\">{condition}</sortState><tail/></table>"
            )
        };
        assert_eq!(
            moved("A1:B90", |axes| axes.rows.delete(50, 10)),
            sorted("A1:B90", "A2:B3", "<sortCondition ref=\"B2:B3\"/>")
        );
        assert_eq!(
            moved("A1:B102", |axes| axes.rows.insert(1, 2)),
            sorted("A1:B102", "A4:B5", "<sortCondition ref=\"B4:B5\"/>")
        );
        assert_eq!(
            moved("A1:B99", |axes| axes.rows.delete(2, 1)),
            sorted("A1:B99", "A2:B2", "<sortCondition ref=\"B2\"/>")
        );
        assert_eq!(
            moved("A1:A100", |axes| axes.cols.delete(1, 1)),
            sorted("A1:A100", "A2:A3", "")
        );
        assert_eq!(
            moved("A1:B98", |axes| axes.rows.delete(1, 2)),
            "\u{feff}<table ref=\"A1:B98\"><autoFilter ref=\"A1:B98\"/><tail/></table>"
        );
    }

    #[test]
    fn a_changed_caption_requires_an_exact_match_in_the_header_cell() {
        let mut parsed =
            crate::parse_workbook_with_owned_package(crate::tests::package_with_table(TABLE))
                .unwrap();
        parsed.workbook.tables[0].columns[0] = "New".into();
        parsed.workbook.sheets[0].set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Text {
                    value: "new".into(),
                },
                ..Cell::default()
            },
        );
        let package = &parsed.package;
        let changes = changed_tables(&parsed.workbook, package, &[Some(0)]);
        let error = patch_table_parts(
            &parsed.workbook,
            package,
            &changes,
            &[],
            &mut PartStore::new(&package.parts),
        )
        .unwrap_err();
        assert!(error.to_string().contains("matching its caption"));
    }
}
