use std::collections::HashSet;

use quick_xml::events::{BytesEnd, BytesStart, Event};
use xlsx_model::{CellRange, CellRef, CellValue, Table, Workbook};

use crate::ParseError;
use crate::future_functions::{DefinedFunctionNames, excel_formula};
use crate::package::{
    PreservedPackage, Relationship, XmlTemplate, normalized_part_name, parse_relationships,
};
use crate::xml::{
    attr, local_name, next_event, reader, text_attribute, text_event, xstring_attribute,
};

use super::{
    GENERATED_REL_PREFIX, REL_ID_ATTRIBUTE, REL_PREFIX_DECLARATION, doc, fragment,
    new_relationship, next_relationship_id, relationships_xml, worksheet_child_rank,
};

pub(super) const CT_TABLE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
pub(super) const REL_TABLE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

pub(super) struct CreatedPart {
    pub(super) sheet: usize,
    pub(super) path: String,
    pub(super) bytes: Vec<u8>,
}

/// One part per created table, numbered past `last_id` and the `used` part names.
pub(super) fn created_parts(
    workbook: &Workbook,
    namespace: &str,
    last_id: u32,
    used: &mut HashSet<String>,
) -> Result<Vec<CreatedPart>, ParseError> {
    if workbook.tables.iter().all(|table| table.created.is_none()) {
        return Ok(Vec::new());
    }
    let defined = DefinedFunctionNames::for_locale(&workbook.defined_names, None);
    let mut number = 0_u32;
    workbook
        .tables
        .iter()
        .filter(|table| table.created.is_some())
        .zip(1..)
        .map(|(table, offset)| {
            let id = last_id
                .checked_add(offset)
                .ok_or_else(|| ParseError::UnsupportedEdit("table ids are exhausted".into()))?;
            let path = loop {
                number += 1;
                let path = format!("xl/tables/table{number}.xml");
                if used.insert(normalized_part_name(&path)) {
                    break path;
                }
            };
            Ok(CreatedPart {
                sheet: table.sheet.0 as usize,
                path,
                bytes: table_xml(workbook, table, id, namespace, &defined)?,
            })
        })
        .collect()
}

pub(super) fn paths_on(parts: &[CreatedPart], sheet: usize) -> Vec<&str> {
    parts
        .iter()
        .filter(|part| part.sheet == sheet)
        .map(|part| part.path.as_str())
        .collect()
}

/// The highest `id` among the package's own table parts.
pub(super) fn last_table_id(
    workbook: &Workbook,
    package: &PreservedPackage,
) -> Result<u32, ParseError> {
    if workbook.tables.iter().all(|table| table.created.is_none()) {
        return Ok(0);
    }
    let mut last = 0;
    for (path, bytes) in &package.parts {
        let is_table = super::source_content_type(package, path)
            .is_some_and(|kind| kind.ends_with("spreadsheetml.table+xml"))
            || package.table_parts.contains(path);
        if !is_table {
            continue;
        }
        let mut xml = reader(bytes);
        let mut depth = 0;
        loop {
            match next_event(&mut xml, &mut depth)? {
                Event::Start(element) => {
                    if local_name(&element) == b"table"
                        && let Some(id) = attr(&element, b"id")?.and_then(|id| id.parse().ok())
                    {
                        last = last.max(id);
                    }
                    break;
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
    Ok(last)
}

/// The worksheet and its relationships with `paths` added as table parts.
pub(super) fn link_tables(
    worksheet: &[u8],
    relationships: Option<&[u8]>,
    paths: &[&str],
    relationship_type: &str,
    relationship_namespace: &str,
) -> Result<(Vec<u8>, Vec<u8>), ParseError> {
    let mut relationships = relationships
        .map(parse_relationships)
        .transpose()?
        .unwrap_or_default();
    let mut used = relationships
        .iter()
        .filter_map(Relationship::id)
        .map(str::to_owned)
        .collect::<HashSet<_>>();
    let template = XmlTemplate::capture(worksheet)?;
    template.require_unwrapped_child("tableParts")?;
    let list = match template.child("tableParts") {
        Some(child) => template.capture_child(child)?,
        None => XmlTemplate::capture(&template.qualify_fragment(b"<tableParts></tableParts>")?)?,
    };
    let mut items = list
        .children_named("tablePart")
        .map(|child| child.bytes.clone())
        .collect::<Vec<_>>();
    let bound = template.declares_namespace(GENERATED_REL_PREFIX, relationship_namespace);
    for path in paths {
        let id = next_relationship_id(&mut used);
        let mut part = BytesStart::new("tablePart");
        if !bound {
            part.push_attribute((REL_PREFIX_DECLARATION, relationship_namespace));
        }
        part.push_attribute((REL_ID_ATTRIBUTE, id.as_str()));
        let part = fragment(|writer| writer.write_event(Event::Empty(part)))?;
        items.push(list.qualify_fragment(&part)?);
        relationships.push(new_relationship(id, relationship_type, format!("/{path}")));
    }
    let list = list.render_repeated("tablePart", &items, &[("count", items.len().to_string())])?;
    Ok((
        template.render(vec![("tableParts", Some(list))], worksheet_child_rank)?,
        relationships_xml(&relationships)?,
    ))
}

fn table_xml(
    workbook: &Workbook,
    table: &Table,
    id: u32,
    namespace: &str,
    defined: &DefinedFunctionNames,
) -> Result<Vec<u8>, ParseError> {
    if table.header_rows != 0 {
        super::tables::validate_headers(workbook, table, &table.columns, &table.columns, None)?;
    }
    let sheet = &workbook.sheets[table.sheet.0 as usize];
    let names = defined.visible_from(Some(table.sheet));
    let style = table
        .created
        .as_ref()
        .and_then(|created| created.style.as_deref());
    let id = id.to_string();
    let range = table.range.to_a1();
    let count = table.columns.len().to_string();
    doc(|w| {
        let mut root = BytesStart::new("table");
        root.push_attribute(("xmlns", namespace));
        root.push_attribute(("id", id.as_str()));
        root.push_attribute(xstring_attribute("name", &table.name));
        root.push_attribute(xstring_attribute("displayName", &table.name));
        root.push_attribute(("ref", range.as_str()));
        if table.header_rows == 0 {
            root.push_attribute(("headerRowCount", "0"));
        }
        root.push_attribute(if table.totals_rows == 0 {
            ("totalsRowShown", "0")
        } else {
            ("totalsRowCount", "1")
        });
        w.write_event(Event::Start(root))?;
        if table.header_rows != 0 {
            let end = CellRef::new(table.range.end.row - table.totals_rows, table.range.end.col);
            let filter = CellRange::new(table.range.start, end).to_a1();
            w.create_element("autoFilter")
                .with_attribute(("ref", filter.as_str()))
                .write_empty()?;
        }
        let mut columns = BytesStart::new("tableColumns");
        columns.push_attribute(("count", count.as_str()));
        w.write_event(Event::Start(columns))?;
        for (index, name) in table.columns.iter().enumerate() {
            let id = (index + 1).to_string();
            let mut column = BytesStart::new("tableColumn");
            column.push_attribute(("id", id.as_str()));
            column.push_attribute(xstring_attribute("name", name));
            let total = (table.totals_rows != 0)
                .then(|| {
                    let col = table.range.start.col + index as u32;
                    sheet.cell(CellRef::new(table.range.end.row, col))
                })
                .flatten();
            let mut custom = None;
            if let Some(cell) = total {
                if let Some(formula) = &cell.formula {
                    let function = totals_function(formula, &table.name, name);
                    column.push_attribute(("totalsRowFunction", function.unwrap_or("custom")));
                    custom = function
                        .is_none()
                        .then(|| excel_formula(formula, names).into_owned());
                } else if let CellValue::Text { value } = &cell.value
                    && !value.is_empty()
                {
                    column.push_attribute(xstring_attribute("totalsRowLabel", value));
                }
            }
            match custom {
                Some(formula) => {
                    w.write_event(Event::Start(column))?;
                    w.create_element("totalsRowFormula")
                        .write_text_content(text_event(&formula))?;
                    w.write_event(Event::End(BytesEnd::new("tableColumn")))?;
                }
                None => w.write_event(Event::Empty(column))?,
            }
        }
        w.write_event(Event::End(BytesEnd::new("tableColumns")))?;
        if let Some(style) = style {
            w.create_element("tableStyleInfo")
                .with_attribute(text_attribute("name", style))
                .with_attributes([
                    ("showFirstColumn", "0"),
                    ("showLastColumn", "0"),
                    ("showRowStripes", "1"),
                    ("showColumnStripes", "0"),
                ])
                .write_empty()?;
        }
        w.write_event(Event::End(BytesEnd::new("table")))
    })
}

/// The `totalsRowFunction` Excel's own totals formula for `column` stands for.
fn totals_function(formula: &str, table: &str, column: &str) -> Option<&'static str> {
    let mut escaped = String::with_capacity(column.len());
    for ch in column.chars() {
        if matches!(ch, '[' | ']' | '#' | '\'') {
            escaped.push('\'');
        }
        escaped.push(ch);
    }
    let formula = formula.to_lowercase();
    let (code, reference) = formula
        .strip_prefix("subtotal(")?
        .strip_suffix(')')?
        .split_once(',')?;
    if reference.trim() != format!("{table}[{escaped}]").to_lowercase() {
        return None;
    }
    Some(match code.trim() {
        "101" => "average",
        "102" => "countNums",
        "103" => "count",
        "104" => "max",
        "105" => "min",
        "107" => "stdDev",
        "109" => "sum",
        "110" => "var",
        _ => return None,
    })
}
