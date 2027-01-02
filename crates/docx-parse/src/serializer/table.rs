//! Table, row, cell, and table-property serializers.

use std::collections::BTreeMap;

use crate::block::BlockContent;
use crate::borders::Borders;
use crate::formatting::{
    CellMargins, FloatingTableProperties, TableCellFormatting, TableFormatting, TableLook,
    TableMeasurement, TableRowFormatting,
};
use crate::paragraph::{RawAttribute, TrackedChangeInfo};
use crate::table::{
    Table, TableCell, TableCellPropertyChange, TablePropertyChange, TableRow,
    TableRowPropertyChange, TableStructuralChangeInfo, row_grid_span, row_skipped_columns,
};
use crate::xml::{ParseError, canonical_namespace};

use super::context::SerializerContext;
use super::foundation::{
    BorderSide, serialize_conditional_format_style, serialize_table_grid, write_border,
};
use super::paragraph::{is_safe_attribute_name, on_off};
use super::run::{
    append_generated, nonempty, nonempty_trimmed, normalized_tracked_id, write_shading,
};
use super::sdt::serialize_block_content;
use super::table_splice::{patch_child, table_rank};
use super::xml_writer::{XmlWriter, escape_xml, int_attr};

pub fn serialize_table(
    table: &Table,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let properties =
        serialize_table_formatting(table.formatting.as_ref(), table.property_changes.as_deref());
    let mut grid = serialize_table_grid(table);
    if let Some(change) = &table.grid_change
        && let Some(columns) = grid.strip_suffix("</w:tblGrid>")
    {
        check_kept(change, "w:tblGridChange")?;
        grid = format!("{columns}{change}</w:tblGrid>");
    }
    let mut writer = XmlWriter::with_capacity(1024);
    writer.start_element("w:tbl");
    if !properties.is_empty() {
        append_generated(&mut writer, &properties);
    } else if !grid.is_empty() {
        writer.start_element("w:tblPr").end_element();
    }
    append_generated(&mut writer, &grid);
    for (row, covered) in table.rows.iter().zip(covered_continuations(table)) {
        append_generated(&mut writer, &bookmarks(row.leading_bookmarks.as_deref())?);
        append_generated(&mut writer, &write_row(row, &covered, context)?);
    }
    append_generated(
        &mut writer,
        &bookmarks(table.trailing_bookmarks.as_deref())?,
    );
    writer.end_element();
    Ok(writer.finish())
}

/// Whether a cell holds nothing but empty paragraphs, and no tracked change.
fn is_blank_cell(cell: &TableCell) -> bool {
    cell.structural_change.is_none()
        && cell.property_changes.as_ref().is_none_or(Vec::is_empty)
        && cell.content.iter().all(|block| {
            matches!(block, BlockContent::Paragraph(paragraph) if paragraph.content.is_empty()
                && paragraph.property_changes.as_ref().is_none_or(Vec::is_empty)
                && paragraph.p_pr_ins.is_none()
                && paragraph.p_pr_del.is_none())
        })
}

/// Whether two cells have the same borders and shading.
fn same_look(a: &TableCell, b: &TableCell) -> bool {
    let look = |cell: &'_ TableCell| {
        (cell.formatting.as_ref()).map_or((None, None), |formatting| {
            (formatting.borders.clone(), formatting.shading.clone())
        })
    };
    look(a) == look(b)
}

/// Per row, whether each cell continues a vertical merge restarted above its start column.
fn covered_continuations(table: &Table) -> Vec<Vec<bool>> {
    let mut active = BTreeMap::<usize, (usize, usize)>::new();
    let columns = table
        .rows
        .iter()
        .map(|row| (row_skipped_columns(row) + row_grid_span(row)) as usize)
        .chain(table.column_widths.iter().map(Vec::len))
        .max()
        .unwrap_or(0);
    let mut joined = false;
    table
        .rows
        .iter()
        .enumerate()
        .map(|(row_index, row)| {
            let before = row
                .formatting
                .as_ref()
                .and_then(|formatting| formatting.grid_before)
                .filter(|value| value.is_finite())
                .unwrap_or(0.0)
                .clamp(0.0, f64::from(u16::MAX)) as usize;
            let mut column = before;
            let cells: Vec<_> = row
                .cells
                .iter()
                .map(|cell| {
                    let start = column;
                    let formatting = cell.formatting.as_ref();
                    let span = formatting.and_then(|formatting| formatting.grid_span);
                    let span = span.unwrap_or(1.0) as usize;
                    column = column.saturating_add(span);
                    let merge = formatting.and_then(|formatting| formatting.v_merge.as_deref());
                    (start, span, merge)
                })
                .collect();
            let continues = cells
                .iter()
                .all(|(start, _, merge)| *merge == Some("continue") && active.contains_key(start));
            // Joining leaves the row no cell, so the merges must fill it and hide nothing in it.
            // They start and end together and share one row change, so no row goes without the rest.
            let owner = active.get(&0).map(|(row, _)| *row);
            let joins = continues
                && before == 0
                && column == columns
                && owner.is_some_and(|owner| {
                    let first = &table.rows[owner];
                    cells
                        .iter()
                        .all(|(start, span, _)| active.get(start) == Some(&(owner, *span)))
                        && first.structural_change == row.structural_change
                        && first.structural_deletion == row.structural_deletion
                        && (row.cells.iter().zip(&first.cells))
                            .all(|(cell, owner)| is_blank_cell(cell) && same_look(cell, owner))
                });
            if joined && !joins {
                active.clear();
            }
            joined = joins;
            if continues && !joins {
                for (start, ..) in &cells {
                    active.remove(start);
                }
                return vec![false; cells.len()];
            }
            cells
                .into_iter()
                .map(|(start, span, merge)| match merge {
                    Some("restart") => {
                        active.insert(start, (row_index, span));
                        false
                    }
                    Some("continue") => active.contains_key(&start),
                    _ => {
                        active.remove(&start);
                        false
                    }
                })
                .collect()
        })
        .collect()
}

/// Replays table-level bookmark boundaries, rejecting anything that is not one.
/// Checks that kept source XML is one `name` element.
fn check_kept(xml: &str, name: &str) -> Result<(), ParseError> {
    let opens = xml.strip_prefix('<').and_then(|xml| xml.strip_prefix(name));
    if !opens.is_some_and(|rest| rest.starts_with([' ', '>', '/'])) {
        return Err(ParseError::Canonical(format!(
            "kept table XML is not {name}"
        )));
    }
    super::raw::validate_replayed_fragment(xml)
}

/// The row's `w:tblPrEx`: the source one, if it was kept, with the cell margins the row has now.
fn row_exceptions(row: &TableRow) -> Result<String, ParseError> {
    let margins = (row.formatting.as_ref()).and_then(|formatting| formatting.cell_margins.as_ref());
    let mut body = XmlWriter::with_capacity(160);
    write_margins(&mut body, margins, "w:tblCellMar");
    let margins = body.finish();
    let Some(source) = &row.property_exceptions else {
        return Ok(wrap_properties("w:tblPrEx", margins));
    };
    check_kept(source, "w:tblPrEx")?;
    let margins = (!margins.is_empty()).then_some(margins.as_str());
    patch_child(source, "w:tblCellMar", margins, table_rank)
        .ok_or_else(|| ParseError::Canonical("kept table row exceptions cannot be read".to_owned()))
}

fn bookmarks(fragments: Option<&[String]>) -> Result<String, ParseError> {
    let mut output = String::new();
    for xml in fragments.unwrap_or_default() {
        let name = xml
            .trim_start()
            .strip_prefix('<')
            .unwrap_or_default()
            .split(|character: char| {
                character.is_ascii_whitespace() || matches!(character, '/' | '>')
            })
            .next()
            .unwrap_or_default();
        if !matches!(name, "w:bookmarkStart" | "w:bookmarkEnd") {
            return Err(ParseError::Canonical(
                "table bookmark fragment is not a bookmark boundary".to_owned(),
            ));
        }
        super::raw::validate_replayed_fragment(xml)?;
        output.push_str(xml);
    }
    Ok(output)
}

pub fn serialize_table_formatting(
    formatting: Option<&TableFormatting>,
    changes: Option<&[TablePropertyChange]>,
) -> String {
    let mut body = XmlWriter::with_capacity(512);
    if let Some(formatting) = formatting {
        if let Some(value) = nonempty(formatting.style_id.as_deref()) {
            empty_attr(&mut body, "w:tblStyle", "w:val", value);
        }
        write_floating(&mut body, formatting.floating.as_ref());
        if let Some(value) = nonempty(formatting.overlap.as_deref()) {
            empty_attr(&mut body, "w:tblOverlap", "w:val", value);
        }
        if formatting.bidi == Some(true) {
            body.start_element("w:bidiVisual").end_element();
        }
        for (name, value) in [
            ("w:tblStyleRowBandSize", formatting.style_row_band_size),
            ("w:tblStyleColBandSize", formatting.style_col_band_size),
        ] {
            if value.is_some() {
                empty_attr(&mut body, name, "w:val", &int_attr(value));
            }
        }
        write_measurement(&mut body, formatting.width.as_ref(), "w:tblW");
        if let Some(value) = nonempty(formatting.justification.as_deref()) {
            empty_attr(&mut body, "w:jc", "w:val", value);
        }
        write_measurement(
            &mut body,
            formatting.cell_spacing.as_ref(),
            "w:tblCellSpacing",
        );
        write_measurement(&mut body, formatting.indent.as_ref(), "w:tblInd");
        write_borders(&mut body, formatting.borders.as_ref(), "w:tblBorders");
        write_shading(&mut body, formatting.shading.as_ref());
        if let Some(value) = nonempty(formatting.layout.as_deref()) {
            empty_attr(&mut body, "w:tblLayout", "w:type", value);
        }
        write_margins(&mut body, formatting.cell_margins.as_ref(), "w:tblCellMar");
        write_table_look(&mut body, formatting.look.as_ref());
        for (name, value) in [
            ("w:tblCaption", formatting.caption.as_deref()),
            ("w:tblDescription", formatting.description.as_deref()),
        ] {
            if let Some(value) = value {
                write_multiline_attr(&mut body, name, value);
            }
        }
    }
    if let Some(change) = changes.and_then(|changes| changes.first()) {
        append_generated(&mut body, &serialize_table_property_change(change));
    }
    wrap_properties("w:tblPr", body.finish())
}

/// Attributes listing namespace prefixes, renamed with the prefixes they name.
const PREFIX_LISTS: [&str; 5] = [
    "Ignorable",
    "MustUnderstand",
    "ProcessContent",
    "PreserveElements",
    "PreserveAttributes",
];

/// The row's own attributes. A standard prefix the row binds to another
/// namespace is renamed on the row, so cell content written under that prefix
/// keeps resolving to the standard namespace. The alias occurs nowhere in the
/// row or in `taken` (its serialized content and the bindings in scope), so it
/// shadows no prefix the content resolves.
fn row_attributes(attributes: &[RawAttribute], taken: &[&str]) -> Vec<(String, String)> {
    let used = |candidate: &str| {
        taken.iter().any(|text| text.contains(candidate))
            || attributes.iter().any(|attribute| {
                attribute.name.contains(candidate) || attribute.value.contains(candidate)
            })
    };
    let mut renamed = std::collections::HashMap::new();
    for attribute in attributes {
        if let Some(prefix) = attribute.name.strip_prefix("xmlns:")
            && canonical_namespace(prefix)
                .is_some_and(|namespace| namespace != attribute.value.trim())
        {
            let alias = (0..)
                .map(|index| format!("{prefix}r{index}"))
                .find(|candidate| {
                    !used(candidate) && !renamed.values().any(|alias| alias == candidate)
                })
                .unwrap_or_default();
            renamed.insert(prefix, alias);
        }
    }
    let rename = |name: &str| match name.split_once(':') {
        Some(("xmlns", prefix)) => renamed.get(prefix).map(|alias| format!("xmlns:{alias}")),
        Some((prefix, local)) => renamed.get(prefix).map(|alias| format!("{alias}:{local}")),
        None => renamed.get(name).cloned(),
    };
    attributes
        .iter()
        .filter(|attribute| is_safe_attribute_name(&attribute.name))
        .map(|attribute| {
            let lists_prefixes = !renamed.is_empty()
                && attribute
                    .name
                    .split_once(':')
                    .is_some_and(|(_, local)| PREFIX_LISTS.contains(&local));
            let value = if lists_prefixes {
                attribute
                    .value
                    .split_whitespace()
                    .map(|token| rename(token).unwrap_or_else(|| token.to_owned()))
                    .collect::<Vec<_>>()
                    .join(" ")
            } else {
                attribute.value.clone()
            };
            let name = if attribute.name.contains(':') {
                rename(&attribute.name)
            } else {
                None
            };
            (name.unwrap_or_else(|| attribute.name.clone()), value)
        })
        .collect()
}

pub fn serialize_table_row(
    row: &TableRow,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    write_row(row, &[], context)
}

fn write_row(
    row: &TableRow,
    covered: &[bool],
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let properties = row_formatting(
        row.formatting.as_ref(),
        row.property_changes.as_deref(),
        row.structural_change.as_ref(),
        row.structural_deletion.as_ref(),
    );
    let mut content = row_exceptions(row)?;
    content.push_str(&properties);
    for (index, cell) in row.cells.iter().enumerate() {
        content.push_str(&bookmarks(cell.leading_bookmarks.as_deref())?);
        let covered = covered.get(index).copied().unwrap_or(false);
        content.push_str(&write_cell(cell, covered, context)?);
    }
    content.push_str(&bookmarks(row.trailing_bookmarks.as_deref())?);
    let attributes = row_attributes(
        row.extra_attributes.as_deref().unwrap_or_default(),
        &[&content, context.document_root().unwrap_or_default()],
    );
    let mut writer = XmlWriter::with_capacity(512 + content.len());
    writer.start_element("w:tr");
    for (name, value) in &attributes {
        writer.dynamic_attribute(name, value);
    }
    append_generated(&mut writer, &content);
    writer.end_element();
    Ok(writer.finish())
}

pub fn serialize_table_row_formatting(
    formatting: Option<&TableRowFormatting>,
    changes: Option<&[TableRowPropertyChange]>,
    structural: Option<&TableStructuralChangeInfo>,
) -> String {
    row_formatting(formatting, changes, structural, None)
}

fn row_formatting(
    formatting: Option<&TableRowFormatting>,
    changes: Option<&[TableRowPropertyChange]>,
    structural: Option<&TableStructuralChangeInfo>,
    deletion: Option<&TrackedChangeInfo>,
) -> String {
    let mut body = XmlWriter::with_capacity(320);
    if let Some(formatting) = formatting {
        let conditional =
            serialize_conditional_format_style(formatting.conditional_format.as_ref());
        append_generated(&mut body, &conditional);
        for (name, value) in [
            ("w:gridBefore", formatting.grid_before),
            ("w:gridAfter", formatting.grid_after),
        ] {
            if let Some(value) = value {
                empty_attr(&mut body, name, "w:val", &int_attr(Some(value)));
            }
        }
        write_measurement(&mut body, formatting.width_before.as_ref(), "w:wBefore");
        write_measurement(&mut body, formatting.width_after.as_ref(), "w:wAfter");
        on_off(&mut body, "w:cantSplit", formatting.cant_split);
        on_off(&mut body, "w:tblHeader", formatting.header);
        if let Some(height) = formatting.height.as_ref() {
            body.start_element("w:trHeight")
                .attribute("w:val", &int_attr(Some(height.value)));
            if let Some(rule) = nonempty(formatting.height_rule.as_deref()) {
                body.attribute("w:hRule", rule);
            }
            body.end_element();
        }
        if let Some(value) = nonempty(formatting.justification.as_deref()) {
            empty_attr(&mut body, "w:jc", "w:val", value);
        }
        if formatting.hidden == Some(true) {
            body.start_element("w:hidden").end_element();
        }
    }
    if let Some(change) = structural.filter(|change| change.node_type == "tableRowInsertion") {
        write_tracked_empty(&mut body, "w:ins", &change.info);
    }
    if let Some(info) = structural
        .filter(|change| change.node_type == "tableRowDeletion")
        .map(|change| &change.info)
        .or(deletion)
    {
        write_tracked_empty(&mut body, "w:del", info);
    }
    if let Some(change) = changes.and_then(|changes| changes.first()) {
        append_generated(&mut body, &serialize_table_row_property_change(change));
    }
    wrap_properties("w:trPr", body.finish())
}

pub fn serialize_table_cell(
    cell: &TableCell,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    write_cell(cell, false, context)
}

fn write_cell(
    cell: &TableCell,
    covered: bool,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let properties = serialize_table_cell_formatting(
        cell.formatting.as_ref(),
        cell.property_changes.as_deref(),
        cell.structural_change.as_ref(),
    );
    let mut writer = XmlWriter::with_capacity(512);
    writer.start_element("w:tc");
    append_generated(&mut writer, &properties);
    context.vmerge_continuation += u32::from(covered);
    let content = cell.content.iter().try_for_each(|block| {
        append_generated(&mut writer, &serialize_block_content(block, context)?);
        Ok::<_, ParseError>(())
    });
    context.vmerge_continuation -= u32::from(covered);
    content?;
    if cell.content.iter().all(crate::block::is_bookmark_block) {
        context.record_placeholder();
        writer.start_element("w:p").end_element();
    }
    writer.end_element();
    Ok(writer.finish())
}

pub fn serialize_table_cell_formatting(
    formatting: Option<&TableCellFormatting>,
    changes: Option<&[TableCellPropertyChange]>,
    structural: Option<&TableStructuralChangeInfo>,
) -> String {
    let mut body = XmlWriter::with_capacity(384);
    if let Some(formatting) = formatting {
        append_generated(
            &mut body,
            &serialize_conditional_format_style(formatting.conditional_format.as_ref()),
        );
        write_measurement(&mut body, formatting.width.as_ref(), "w:tcW");
        if let Some(span) = formatting.grid_span.filter(|span| *span > 1.0) {
            empty_attr(&mut body, "w:gridSpan", "w:val", &int_attr(Some(span)));
        }
        if let Some(merge) = nonempty(formatting.v_merge.as_deref()) {
            if merge == "restart" {
                empty_attr(&mut body, "w:vMerge", "w:val", "restart");
            } else {
                body.start_element("w:vMerge").end_element();
            }
        }
        write_borders(&mut body, formatting.borders.as_ref(), "w:tcBorders");
        write_shading(&mut body, formatting.shading.as_ref());
        on_off(&mut body, "w:noWrap", formatting.no_wrap);
        write_margins(&mut body, formatting.margins.as_ref(), "w:tcMar");
        if let Some(value) = nonempty(formatting.text_direction.as_deref()) {
            empty_attr(&mut body, "w:textDirection", "w:val", value);
        }
        if formatting.fit_text == Some(true) {
            body.start_element("w:tcFitText").end_element();
        }
        if let Some(value) = nonempty(formatting.vertical_align.as_deref()) {
            empty_attr(&mut body, "w:vAlign", "w:val", value);
        }
        if formatting.hide_mark == Some(true) {
            body.start_element("w:hideMark").end_element();
        }
    }
    if let Some(structural) = structural {
        match structural.node_type.as_str() {
            "tableCellInsertion" => write_tracked_empty(&mut body, "w:cellIns", &structural.info),
            "tableCellDeletion" => write_tracked_empty(&mut body, "w:cellDel", &structural.info),
            "tableCellMerge" => write_cell_merge(&mut body, structural),
            _ => {}
        }
    }
    if let Some(change) = changes.and_then(|changes| changes.first()) {
        append_generated(&mut body, &serialize_table_cell_property_change(change));
    }
    wrap_properties("w:tcPr", body.finish())
}

fn serialize_table_property_change(change: &TablePropertyChange) -> String {
    let previous = nonempty_properties(
        serialize_table_formatting(change.previous_formatting.as_ref(), None),
        "w:tblPr",
    );
    tracked_container("w:tblPrChange", &change.info, &previous)
}

fn serialize_table_row_property_change(change: &TableRowPropertyChange) -> String {
    let previous = nonempty_properties(
        serialize_table_row_formatting(change.previous_formatting.as_ref(), None, None),
        "w:trPr",
    );
    tracked_container("w:trPrChange", &change.info, &previous)
}

fn serialize_table_cell_property_change(change: &TableCellPropertyChange) -> String {
    let previous = nonempty_properties(
        serialize_table_cell_formatting(change.previous_formatting.as_ref(), None, None),
        "w:tcPr",
    );
    tracked_container("w:tcPrChange", &change.info, &previous)
}

fn tracked_container(element: &'static str, info: &TrackedChangeInfo, child: &str) -> String {
    let mut writer = XmlWriter::with_capacity(child.len() + 128);
    writer
        .start_element(element)
        .attribute("w:id", &normalized_tracked_id(info.id))
        .attribute(
            "w:author",
            nonempty_trimmed(&info.author).unwrap_or("Unknown"),
        );
    if let Some(date) = info.date.as_deref().and_then(nonempty_trimmed) {
        writer.attribute("w:date", date);
    }
    append_generated(&mut writer, child);
    writer.end_element();
    writer.finish()
}

fn nonempty_properties(xml: String, element: &str) -> String {
    if xml.is_empty() {
        format!("<{element}/>")
    } else {
        xml
    }
}

fn write_tracked_empty(writer: &mut XmlWriter, element: &'static str, info: &TrackedChangeInfo) {
    writer
        .start_element(element)
        .attribute("w:id", &normalized_tracked_id(info.id))
        .attribute(
            "w:author",
            nonempty_trimmed(&info.author).unwrap_or("Unknown"),
        );
    if let Some(date) = info.date.as_deref().and_then(nonempty_trimmed) {
        writer.attribute("w:date", date);
    }
    writer.end_element();
}

fn write_cell_merge(writer: &mut XmlWriter, structural: &TableStructuralChangeInfo) {
    let info = &structural.info;
    writer
        .start_element("w:cellMerge")
        .attribute("w:id", &normalized_tracked_id(info.id))
        .attribute(
            "w:author",
            nonempty_trimmed(&info.author).unwrap_or("Unknown"),
        );
    if let Some(date) = info.date.as_deref().and_then(nonempty_trimmed) {
        writer.attribute("w:date", date);
    }
    if let Some(value) = nonempty(structural.v_merge.as_deref()) {
        writer.attribute("w:vMerge", value);
    }
    if let Some(value) = nonempty(structural.v_merge_orig.as_deref()) {
        writer.attribute("w:vMergeOrig", value);
    }
    writer.end_element();
}

fn write_measurement(
    writer: &mut XmlWriter,
    measurement: Option<&TableMeasurement>,
    element: &'static str,
) {
    let Some(measurement) = measurement else {
        return;
    };
    writer
        .start_element(element)
        .attribute("w:w", &int_attr(Some(measurement.value)))
        .attribute("w:type", &measurement.kind)
        .end_element();
}

fn write_borders(writer: &mut XmlWriter, borders: Option<&Borders>, element: &'static str) {
    let Some(borders) = borders else {
        return;
    };
    // Only `CT_TcBorders` has diagonals.
    let in_cell = element == "w:tcBorders";
    let tl2br = borders.tl2br.as_ref().filter(|_| in_cell);
    let tr2bl = borders.tr2bl.as_ref().filter(|_| in_cell);
    let sides = [
        (borders.top.as_ref(), BorderSide::Top),
        (borders.start.as_ref(), BorderSide::Start),
        (borders.left.as_ref(), BorderSide::Left),
        (borders.bottom.as_ref(), BorderSide::Bottom),
        (borders.end.as_ref(), BorderSide::End),
        (borders.right.as_ref(), BorderSide::Right),
        (borders.inside_h.as_ref(), BorderSide::InsideH),
        (borders.inside_v.as_ref(), BorderSide::InsideV),
        (tl2br, BorderSide::TopLeftToBottomRight),
        (tr2bl, BorderSide::TopRightToBottomLeft),
    ];
    if !sides.iter().any(|(border, _)| border.is_some()) {
        return;
    }
    writer.start_element(element);
    for (border, side) in sides {
        if let Some(border) = border {
            write_border(writer, border, side);
        }
    }
    writer.end_element();
}

fn write_margins(writer: &mut XmlWriter, margins: Option<&CellMargins>, element: &'static str) {
    let Some(margins) = margins else {
        return;
    };
    let values = [
        (margins.top.as_ref(), "w:top"),
        (margins.left.as_ref(), "w:left"),
        (margins.start.as_ref(), "w:start"),
        (margins.bottom.as_ref(), "w:bottom"),
        (margins.right.as_ref(), "w:right"),
        (margins.end.as_ref(), "w:end"),
    ];
    if !values.iter().any(|(value, _)| value.is_some()) {
        return;
    }
    writer.start_element(element);
    for (value, name) in values {
        write_measurement(writer, value, name);
    }
    writer.end_element();
}

fn write_table_look(writer: &mut XmlWriter, look: Option<&TableLook>) {
    let Some(look) = look else {
        return;
    };
    let values = [
        (look.first_row, "w:firstRow"),
        (look.last_row, "w:lastRow"),
        (look.first_column, "w:firstColumn"),
        (look.last_column, "w:lastColumn"),
        (look.no_h_band, "w:noHBand"),
        (look.no_v_band, "w:noVBand"),
    ];
    writer.start_element("w:tblLook");
    if let Some(value) = nonempty(look.value.as_deref()) {
        writer.attribute("w:val", value);
    }
    for (value, name) in values {
        if let Some(value) = value {
            writer.attribute(name, if value { "1" } else { "0" });
        }
    }
    writer.end_element();
}

fn write_floating(writer: &mut XmlWriter, floating: Option<&FloatingTableProperties>) {
    let Some(floating) = floating else {
        return;
    };
    let has_attributes = nonempty(floating.horz_anchor.as_deref()).is_some()
        || nonempty(floating.vert_anchor.as_deref()).is_some()
        || floating.tblp_x.is_some()
        || nonempty(floating.tblp_x_spec.as_deref()).is_some()
        || floating.tblp_y.is_some()
        || nonempty(floating.tblp_y_spec.as_deref()).is_some()
        || floating.top_from_text.is_some()
        || floating.bottom_from_text.is_some()
        || floating.left_from_text.is_some()
        || floating.right_from_text.is_some();
    if !has_attributes {
        return;
    }
    writer.start_element("w:tblpPr");
    optional_attr(writer, "w:horzAnchor", floating.horz_anchor.as_deref());
    optional_attr(writer, "w:vertAnchor", floating.vert_anchor.as_deref());
    optional_int(writer, "w:tblpX", floating.tblp_x);
    optional_attr(writer, "w:tblpXSpec", floating.tblp_x_spec.as_deref());
    optional_int(writer, "w:tblpY", floating.tblp_y);
    optional_attr(writer, "w:tblpYSpec", floating.tblp_y_spec.as_deref());
    optional_int(writer, "w:topFromText", floating.top_from_text);
    optional_int(writer, "w:bottomFromText", floating.bottom_from_text);
    optional_int(writer, "w:leftFromText", floating.left_from_text);
    optional_int(writer, "w:rightFromText", floating.right_from_text);
    writer.end_element();
}

fn optional_attr(writer: &mut XmlWriter, name: &'static str, value: Option<&str>) {
    if let Some(value) = nonempty(value) {
        writer.attribute(name, value);
    }
}

fn optional_int(writer: &mut XmlWriter, name: &'static str, value: Option<f64>) {
    if value.is_some() {
        writer.attribute(name, &int_attr(value));
    }
}

fn empty_attr(writer: &mut XmlWriter, element: &'static str, name: &'static str, value: &str) {
    writer
        .start_element(element)
        .attribute(name, value)
        .end_element();
}

/// Writes tabs and line breaks as references, which a reader does not turn into spaces.
fn write_multiline_attr(writer: &mut XmlWriter, element: &str, value: &str) {
    let value = escape_xml(value)
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;");
    writer.append_serialized(&format!("<{element} w:val=\"{value}\"/>"));
}

fn wrap_properties(element: &str, body: String) -> String {
    if body.is_empty() {
        String::new()
    } else {
        format!("<{element}>{body}</{element}>")
    }
}

#[cfg(test)]
mod tests {
    use crate::formatting::{TableCellFormatting, TableMeasurement};
    use crate::serializer::s10::SerializerDeterminism;

    use super::*;

    fn context() -> SerializerContext {
        SerializerContext::new(&SerializerDeterminism {
            seed: "0".repeat(64),
            now: "2000-01-01T00:00:00.000Z".to_owned(),
        })
        .unwrap()
    }

    #[test]
    fn an_explicit_empty_table_look_survives_serialization() {
        let mut writer = XmlWriter::with_capacity(32);
        write_table_look(&mut writer, None);
        assert_eq!(writer.finish(), "");
        let mut writer = XmlWriter::with_capacity(32);
        write_table_look(&mut writer, Some(&TableLook::default()));
        assert_eq!(writer.finish(), "<w:tblLook/>");
    }

    #[test]
    fn table_look_keeps_the_legacy_value_and_explicit_zero_flags() {
        let mut writer = XmlWriter::with_capacity(64);
        write_table_look(
            &mut writer,
            Some(&crate::formatting::TableLook {
                value: Some("04A0".to_owned()),
                first_row: Some(true),
                last_row: Some(false),
                first_column: Some(true),
                last_column: Some(false),
                no_h_band: Some(false),
                no_v_band: Some(true),
            }),
        );
        assert_eq!(
            writer.finish(),
            "<w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" \
             w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/>"
        );
    }

    #[test]
    fn table_bytes_pin_required_grid_empty_cell_and_escape_properties() {
        let table = Table {
            node_type: "table".to_owned(),
            formatting: Some(TableFormatting {
                style_id: Some("bad\"/><evil&".to_owned()),
                width: Some(TableMeasurement {
                    value: 1008.0000000000001,
                    kind: "dxa".to_owned(),
                }),
                ..TableFormatting::default()
            }),
            property_changes: None,
            column_widths: Some(vec![1008.0000000000001]),
            grid_change: None,
            rows: vec![TableRow {
                extra_attributes: None,
                property_exceptions: None,
                node_type: "tableRow".to_owned(),
                formatting: None,
                property_changes: None,
                structural_change: None,
                structural_deletion: None,
                cells: vec![TableCell {
                    node_type: "tableCell".to_owned(),
                    formatting: Some(TableCellFormatting {
                        grid_span: Some(2.0),
                        ..TableCellFormatting::default()
                    }),
                    property_changes: None,
                    structural_change: None,
                    content: Vec::new(),
                    leading_bookmarks: None,
                }],
                leading_bookmarks: None,
                trailing_bookmarks: None,
            }],
            trailing_bookmarks: None,
        };
        assert_eq!(
            serialize_table(&table, &mut context()).unwrap(),
            "<w:tbl><w:tblPr><w:tblStyle w:val=\"bad&quot;/&gt;&lt;evil&amp;\"/><w:tblW w:w=\"1008\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1008\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"
        );
    }

    #[test]
    fn logical_margins_keep_their_order_in_a_right_to_left_table() {
        let table: Table = serde_json::from_value(serde_json::json!({
            "type": "table",
            "formatting": {"bidi": true, "cellMargins": {
                "top": {"value": 10, "type": "dxa"},
                "start": {"value": 20, "type": "dxa"},
                "bottom": {"value": 30, "type": "dxa"},
                "end": {"value": 40, "type": "dxa"}
            }},
            "rows": [{"type": "tableRow", "cells": [
                {"type": "tableCell", "content": [], "formatting": {"margins": {
                    "top": {"value": 50, "type": "dxa"},
                    "start": {"value": 60, "type": "dxa"},
                    "bottom": {"value": 70, "type": "dxa"},
                    "end": {"value": 80, "type": "dxa"}
                }}},
                {"type": "tableCell", "content": [], "formatting": {"margins": {
                    "start": {"value": 90, "type": "dxa"},
                    "end": {"value": 100, "type": "dxa"}
                }}},
                {"type": "tableCell", "content": [], "formatting": {"margins": {
                    "top": {"value": 110, "type": "dxa"},
                    "left": {"value": 120, "type": "dxa"},
                    "start": {"value": 130, "type": "dxa"},
                    "bottom": {"value": 140, "type": "dxa"},
                    "right": {"value": 150, "type": "dxa"},
                    "end": {"value": 160, "type": "dxa"}
                }}}
            ]}]
        }))
        .unwrap();
        let xml = serialize_table(&table, &mut context()).unwrap();
        assert!(
            xml.contains(
                "<w:tblPr><w:bidiVisual/><w:tblCellMar>\
                 <w:top w:w=\"10\" w:type=\"dxa\"/><w:start w:w=\"20\" w:type=\"dxa\"/>\
                 <w:bottom w:w=\"30\" w:type=\"dxa\"/><w:end w:w=\"40\" w:type=\"dxa\"/>\
                 </w:tblCellMar></w:tblPr>"
            ),
            "{xml}"
        );
        assert!(
            xml.contains(
                "<w:tcMar><w:top w:w=\"50\" w:type=\"dxa\"/><w:start w:w=\"60\" w:type=\"dxa\"/>\
                 <w:bottom w:w=\"70\" w:type=\"dxa\"/><w:end w:w=\"80\" w:type=\"dxa\"/></w:tcMar>"
            ),
            "{xml}"
        );
        assert!(
            xml.contains(
                "<w:tcMar><w:start w:w=\"90\" w:type=\"dxa\"/><w:end w:w=\"100\" w:type=\"dxa\"/></w:tcMar>"
            ),
            "{xml}"
        );
        assert!(
            xml.contains(
                "<w:tcMar><w:top w:w=\"110\" w:type=\"dxa\"/><w:left w:w=\"120\" w:type=\"dxa\"/>\
                 <w:start w:w=\"130\" w:type=\"dxa\"/><w:bottom w:w=\"140\" w:type=\"dxa\"/>\
                 <w:right w:w=\"150\" w:type=\"dxa\"/><w:end w:w=\"160\" w:type=\"dxa\"/></w:tcMar>"
            ),
            "{xml}"
        );
    }

    #[test]
    fn physical_cell_margin_xml_is_unchanged() {
        let cell: TableCell = serde_json::from_value(serde_json::json!({
            "type": "tableCell",
            "content": [],
            "formatting": {"margins": {
                "top": {"value": 10, "type": "dxa"},
                "left": {"value": 20, "type": "dxa"},
                "bottom": {"value": 30, "type": "dxa"},
                "right": {"value": 40, "type": "dxa"}
            }}
        }))
        .unwrap();
        assert_eq!(
            serialize_table_cell(&cell, &mut context()).unwrap(),
            "<w:tc><w:tcPr><w:tcMar>\
             <w:top w:w=\"10\" w:type=\"dxa\"/><w:left w:w=\"20\" w:type=\"dxa\"/>\
             <w:bottom w:w=\"30\" w:type=\"dxa\"/><w:right w:w=\"40\" w:type=\"dxa\"/>\
             </w:tcMar></w:tcPr><w:p/></w:tc>"
        );
    }

    #[test]
    fn diagonal_cell_borders_follow_the_other_sides() {
        let cell: TableCell = serde_json::from_value(serde_json::json!({
            "type": "tableCell",
            "content": [],
            "formatting": {"borders": {
                "tr2bl": {"style": "dashed", "size": 8},
                "tl2br": {"style": "single", "size": 4},
                "right": {"style": "single", "size": 4}
            }}
        }))
        .unwrap();
        assert_eq!(
            serialize_table_cell(&cell, &mut context()).unwrap(),
            "<w:tc><w:tcPr><w:tcBorders>\
             <w:right w:val=\"single\" w:sz=\"4\"/><w:tl2br w:val=\"single\" w:sz=\"4\"/>\
             <w:tr2bl w:val=\"dashed\" w:sz=\"8\"/></w:tcBorders></w:tcPr><w:p/></w:tc>"
        );
    }

    #[test]
    fn row_margin_exceptions_precede_row_properties() {
        let row: TableRow=serde_json::from_value(serde_json::json!({
            "type":"tableRow","formatting":{"header":true,"cellMargins":{"left":{"value":180,"type":"dxa"}}},"cells":[]
        })).unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert!(xml.starts_with("<w:tr><w:tblPrEx><w:tblCellMar><w:left "));
        assert!(xml.contains("</w:tblCellMar></w:tblPrEx><w:trPr>"));
    }

    #[test]
    fn a_row_whose_only_property_is_the_margin_exception_has_no_empty_row_properties() {
        let row: TableRow=serde_json::from_value(serde_json::json!({
            "type":"tableRow","formatting":{"cellMargins":{"top":{"value":200,"type":"dxa"},"left":{"value":180,"type":"dxa"}}},"cells":[]
        })).unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert_eq!(
            xml,
            "<w:tr><w:tblPrEx><w:tblCellMar><w:top w:w=\"200\" w:type=\"dxa\"/>\
             <w:left w:w=\"180\" w:type=\"dxa\"/></w:tblCellMar></w:tblPrEx></w:tr>"
        );
    }

    #[test]
    fn kept_row_exceptions_take_the_margins_of_the_row() {
        let write = |exceptions: &str| {
            let row: TableRow = serde_json::from_value(serde_json::json!({
                "type": "tableRow", "propertyExceptions": exceptions, "cells": [],
                "formatting": {"cellMargins": {"left": {"value": 180, "type": "dxa"}}}
            }))
            .unwrap();
            serialize_table_row(&row, &mut context())
        };
        assert_eq!(
            write("<w:tblPrEx><w:shd w:fill=\"11CC99\"/><w:tblLook/></w:tblPrEx>").unwrap(),
            "<w:tr><w:tblPrEx><w:shd w:fill=\"11CC99\"/><w:tblCellMar>\
             <w:left w:w=\"180\" w:type=\"dxa\"/></w:tblCellMar><w:tblLook/></w:tblPrEx></w:tr>"
        );
        for other in ["<w:tblPr/>", "<w:tblPrEx/><w:tc/>", "<w:tblPrEx>"] {
            assert!(write(other).is_err(), "{other}");
        }
    }

    #[test]
    fn a_row_rebinding_a_standard_prefix_keeps_it_off_cell_content() {
        let row: TableRow = serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "extraAttributes": [
                {"name": "xmlns:w14", "value": "urn:custom"},
                {"name": "w14:keep", "value": "row"}
            ],
            "cells": [{"type": "tableCell", "content": [
                {"type": "paragraph", "paraId": "1A2B3C4D", "content": []}
            ]}]
        }))
        .unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert!(
            xml.starts_with(r#"<w:tr xmlns:w14r0="urn:custom" w14r0:keep="row">"#),
            "{xml}"
        );
        assert!(xml.contains(r#"<w:p w14:paraId="1A2B3C4D""#), "{xml}");
        assert!(!xml.contains("xmlns:w14="), "{xml}");
    }

    #[test]
    fn a_row_alias_skips_prefixes_its_cells_use_from_an_ancestor() {
        let row: TableRow = serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "extraAttributes": [
                {"name": "xmlns:w14", "value": "urn:row"},
                {"name": "w14:keep", "value": "row"}
            ],
            "cells": [{"type": "tableCell", "content": [{
                "type": "paragraph",
                "extraAttributes": [{"name": "w14r0:tag", "value": "cell"}],
                "content": []
            }]}]
        }))
        .unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert!(
            xml.starts_with(r#"<w:tr xmlns:w14r1="urn:row" w14r1:keep="row">"#),
            "{xml}"
        );
        assert!(xml.contains(r#"w14r0:tag="cell""#), "{xml}");
        assert!(!xml.contains("xmlns:w14r0="), "{xml}");
    }

    #[test]
    fn a_nested_row_alias_skips_an_outer_row_binding_its_cells_use() {
        let row: TableRow = serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "extraAttributes": [
                {"name": "xmlns:w14r0", "value": "urn:outer"},
                {"name": "w14r0:keep", "value": "outer"}
            ],
            "cells": [{"type": "tableCell", "content": [{
                "type": "table",
                "rows": [{
                    "type": "tableRow",
                    "extraAttributes": [
                        {"name": "xmlns:w14", "value": "urn:inner"},
                        {"name": "w14:keep", "value": "inner"}
                    ],
                    "cells": [{"type": "tableCell", "content": [{
                        "type": "paragraph",
                        "extraAttributes": [{"name": "w14r0:from", "value": "outer"}],
                        "content": []
                    }]}]
                }]
            }]}]
        }))
        .unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert!(
            xml.starts_with(r#"<w:tr xmlns:w14r0="urn:outer" w14r0:keep="outer">"#),
            "{xml}"
        );
        assert!(
            xml.contains(r#"<w:tr xmlns:w14r1="urn:inner" w14r1:keep="inner">"#),
            "{xml}"
        );
        assert_eq!(xml.matches("xmlns:w14r0=").count(), 1, "{xml}");
    }

    #[test]
    fn a_renamed_row_prefix_is_renamed_in_its_compatibility_lists() {
        let row: TableRow = serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "extraAttributes": [
                {"name": "xmlns:w14", "value": "urn:row"},
                {"name": "mc:Ignorable", "value": "w14 x"},
                {"name": "mc:ProcessContent", "value": "w14:wrap"},
                {"name": "w14:keep", "value": "row"}
            ],
            "cells": [{"type": "tableCell", "content": []}]
        }))
        .unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert!(
            xml.starts_with(
                r#"<w:tr xmlns:w14r0="urn:row" mc:Ignorable="w14r0 x" mc:ProcessContent="w14r0:wrap" w14r0:keep="row">"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn a_saved_row_alias_is_written_back_unchanged() {
        let row: TableRow = serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "extraAttributes": [
                {"name": "xmlns:w14r0", "value": "urn:custom"},
                {"name": "w14r0:keep", "value": "row"}
            ],
            "cells": [{"type": "tableCell", "content": [
                {"type": "paragraph", "paraId": "1A2B3C4D", "content": []}
            ]}]
        }))
        .unwrap();
        let xml = serialize_table_row(&row, &mut context()).unwrap();
        assert!(
            xml.starts_with(r#"<w:tr xmlns:w14r0="urn:custom" w14r0:keep="row">"#),
            "{xml}"
        );
    }

    #[test]
    fn cell_merge_omits_absent_merge_attributes_and_only_first_change_emits() {
        let info = TrackedChangeInfo {
            id: -1.0,
            author: " ".to_owned(),
            date: None,
        };
        let xml = serialize_table_cell_formatting(
            None,
            None,
            Some(&TableStructuralChangeInfo {
                node_type: "tableCellMerge".to_owned(),
                info,
                v_merge: None,
                v_merge_orig: None,
            }),
        );
        assert_eq!(
            xml,
            "<w:tcPr><w:cellMerge w:id=\"-1\" w:author=\"Unknown\"/></w:tcPr>"
        );
    }

    #[test]
    fn the_computed_hidden_content_flag_is_not_written() {
        let formatting = TableRowFormatting {
            hidden: Some(true),
            hidden_content_only: Some(true),
            ..Default::default()
        };
        assert_eq!(
            serialize_table_row_formatting(Some(&formatting), None, None),
            "<w:trPr><w:hidden/></w:trPr>"
        );
    }

    fn row_with_unplanned_cell_paragraph(merge: Option<&str>) -> TableRow {
        let formatting = merge.map_or(
            serde_json::Value::Null,
            |merge| serde_json::json!({"vMerge": merge}),
        );
        serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "cells": [
                {"type": "tableCell", "formatting": formatting, "content": [
                    {"type": "paragraph", "sourceOrdinal": 7, "content": []}
                ]},
                {"type": "tableCell", "content": [
                    {"type": "paragraph", "sourceOrdinal": 1, "content": []}
                ]}
            ]
        }))
        .unwrap()
    }

    fn splice_conflict(row: &TableRow) -> bool {
        let mut context = context();
        context.begin_splice([1], None);
        serialize_table_row(row, &mut context).unwrap();
        context.end_splice().unwrap().conflict
    }

    type MergeRows<'a> = &'a [&'a [(u32, Option<&'a str>)]];

    fn merge_table(rows: MergeRows<'_>) -> Table {
        let mut ordinal = 0;
        let rows: Vec<_> = rows
            .iter()
            .map(|cells| {
                let cells: Vec<_> = cells
                    .iter()
                    .map(|(span, merge)| {
                        ordinal += 1;
                        serde_json::json!({
                            "type": "tableCell",
                            "formatting": {"gridSpan": span, "vMerge": merge},
                            "content": [
                                {"type": "paragraph", "sourceOrdinal": ordinal, "content": []}
                            ]
                        })
                    })
                    .collect();
                serde_json::json!({"type": "tableRow", "cells": cells})
            })
            .collect();
        serde_json::from_value(serde_json::json!({"type": "table", "rows": rows})).unwrap()
    }

    /// For each cell, whether its paragraph left out of the plan keeps the splice.
    fn exempt_cells(rows: MergeRows<'_>) -> Vec<Vec<bool>> {
        let table = merge_table(rows);
        let count: u32 = rows.iter().map(|cells| cells.len() as u32).sum();
        let mut probed = 0;
        rows.iter()
            .map(|cells| {
                cells
                    .iter()
                    .map(|_| {
                        probed += 1;
                        let mut context = context();
                        context
                            .begin_splice((1..=count).filter(|ordinal| *ordinal != probed), None);
                        serialize_table(&table, &mut context).unwrap();
                        !context.end_splice().unwrap().conflict
                    })
                    .collect()
            })
            .collect()
    }

    #[test]
    fn an_unplanned_paragraph_in_a_covered_merge_continuation_cell_keeps_the_splice() {
        assert_eq!(
            exempt_cells(&[
                &[(1, Some("restart")), (1, None)],
                &[(1, Some("continue")), (1, None)],
            ]),
            [[false, false], [true, false]]
        );
    }

    #[test]
    fn an_orphan_merge_continuation_in_the_first_row_conflicts() {
        assert_eq!(
            exempt_cells(&[&[(1, Some("continue")), (1, None)], &[(1, None), (1, None)],]),
            [[false, false], [false, false]]
        );
    }

    #[test]
    fn a_merge_continuation_under_an_unmerged_cell_conflicts() {
        assert_eq!(
            exempt_cells(&[&[(1, None), (1, None)], &[(1, Some("continue")), (1, None)],]),
            [[false, false], [false, false]]
        );
    }

    #[test]
    fn a_continuation_under_a_covered_continuation_keeps_the_splice() {
        assert_eq!(
            exempt_cells(&[
                &[(1, Some("restart")), (1, None)],
                &[(1, Some("continue")), (1, None)],
                &[(1, Some("continue")), (1, None)],
            ]),
            [[false, false], [true, false], [true, false]]
        );
    }

    #[test]
    fn a_grid_span_shift_between_rows_decides_coverage_by_start_column() {
        assert_eq!(
            exempt_cells(&[
                &[(1, None), (1, Some("restart")), (1, None)],
                &[(2, None), (1, Some("continue"))],
                &[(1, None), (1, Some("continue")), (1, None)],
            ]),
            vec![
                vec![false, false, false],
                vec![false, false],
                vec![false, true, false],
            ]
        );
    }

    #[test]
    fn a_blank_full_row_of_covered_merge_continuations_keeps_the_splice() {
        assert_eq!(
            exempt_cells(&[&[(2, Some("restart"))], &[(2, Some("continue"))]]),
            [[false], [true]]
        );
    }

    #[test]
    fn a_continuation_wider_than_the_merge_above_conflicts() {
        assert_eq!(
            exempt_cells(&[&[(1, Some("restart")), (1, None)], &[(2, Some("continue"))]]),
            vec![vec![false, false], vec![false]]
        );
    }

    #[test]
    fn a_full_row_of_covered_merge_continuations_with_content_stays_apart() {
        let mut table = merge_table(&[&[(2, Some("restart"))], &[(2, Some("continue"))]]);
        for content in [
            serde_json::json!({"type": "text", "text": "Kept"}),
            serde_json::json!({"type": "symbol", "font": "Wingdings", "char": "F0FC"}),
        ] {
            table.rows[1].cells[0].content = serde_json::from_value(serde_json::json!([
                {"type": "paragraph", "content": [{"type": "run", "content": [content]}]}
            ]))
            .unwrap();
            assert_eq!(super::covered_continuations(&table), [[false], [false]]);
        }
    }

    #[test]
    fn a_blank_full_row_of_covered_merge_continuations_with_a_tracked_change_stays_apart() {
        let mut table = merge_table(&[&[(2, Some("restart"))], &[(2, Some("continue"))]]);
        let info = serde_json::json!({"id": 1, "author": "Ann"});
        for change in [
            serde_json::json!({"pPrIns": info}),
            serde_json::json!({"pPrDel": info}),
            serde_json::json!({"propertyChanges": [{"type": "paragraphPropertyChange", "info": info}]}),
        ] {
            let mut paragraph = serde_json::json!({"type": "paragraph", "content": []});
            paragraph
                .as_object_mut()
                .unwrap()
                .extend(change.as_object().unwrap().clone());
            table.rows[1].cells[0].content =
                serde_json::from_value(serde_json::json!([paragraph])).unwrap();
            assert_eq!(super::covered_continuations(&table), [[false], [false]]);
        }
        table.rows[1].cells[0].content = Vec::new();
        let mut inserted = table.clone();
        inserted.rows[1].cells[0].structural_change = Some(
            serde_json::from_value(
                serde_json::json!({"type": "tableCellInsertion", "info": info.clone()}),
            )
            .unwrap(),
        );
        let mut changed = table;
        changed.rows[1].cells[0].property_changes = Some(
            serde_json::from_value(
                serde_json::json!([{"type": "tableCellPropertyChange", "info": info}]),
            )
            .unwrap(),
        );
        for table in [inserted, changed] {
            assert_eq!(super::covered_continuations(&table), [[false], [false]]);
        }
    }

    #[test]
    fn a_full_row_of_covered_merge_continuations_shares_the_row_change_of_its_owner() {
        let mut table = merge_table(&[&[(2, Some("restart"))], &[(2, Some("continue"))]]);
        let change = |id| {
            serde_json::from_value(serde_json::json!({
                "type": "tableRowInsertion", "info": {"id": id, "author": "Ann"}
            }))
            .unwrap()
        };
        table.rows[0].structural_change = Some(change(1));
        assert_eq!(super::covered_continuations(&table), [[false], [false]]);
        table.rows[1].structural_change = Some(change(2));
        assert_eq!(super::covered_continuations(&table), [[false], [false]]);
        table.rows[1].structural_change = Some(change(1));
        assert_eq!(super::covered_continuations(&table), [[false], [true]]);
    }

    #[test]
    fn a_full_row_of_covered_merge_continuations_shares_the_look_of_its_owner() {
        let border = serde_json::json!({"borders": {"bottom": {"style": "single", "size": 8}}});
        let fill = serde_json::json!({"shading": {"pattern": "clear"}});
        let table = merge_table(&[&[(2, Some("restart"))], &[(2, Some("continue"))]]);
        for look in [border, fill] {
            let mut table = table.clone();
            let styled = |cell: &mut TableCell| {
                let mut formatting = serde_json::to_value(&cell.formatting).unwrap();
                (formatting.as_object_mut().unwrap()).extend(look.as_object().unwrap().clone());
                cell.formatting = serde_json::from_value(formatting).unwrap();
            };
            styled(&mut table.rows[1].cells[0]);
            assert_eq!(super::covered_continuations(&table), [[false], [false]]);
            styled(&mut table.rows[0].cells[0]);
            assert_eq!(super::covered_continuations(&table), [[false], [true]]);
        }
    }

    #[test]
    fn merges_that_do_not_start_and_end_together_leave_a_full_row_apart() {
        let (restart, on) = (Some("restart"), Some("continue"));
        assert_eq!(
            exempt_cells(&[
                &[(1, restart), (1, restart)],
                &[(1, on), (1, on)],
                &[(1, on), (1, None)],
                &[(1, on), (1, None)],
            ]),
            [[false, false], [true, true], [false, false], [false, false]]
        );
        assert_eq!(
            exempt_cells(&[
                &[(1, restart), (1, None)],
                &[(1, on), (1, restart)],
                &[(1, on), (1, on)],
            ]),
            [[false, false], [true, false], [false, false]]
        );
    }

    #[test]
    fn an_unplanned_paragraph_outside_a_continuation_cell_still_conflicts() {
        for merge in [None, Some("restart")] {
            let row = row_with_unplanned_cell_paragraph(merge);
            assert!(
                splice_conflict(&row),
                "no conflict for cell merge {merge:?}"
            );
        }
        let paragraph: crate::paragraph::Paragraph = serde_json::from_value(
            serde_json::json!({"type": "paragraph", "sourceOrdinal": 7, "content": []}),
        )
        .unwrap();
        let mut context = context();
        context.begin_splice([1], None);
        super::super::paragraph::serialize_paragraph(&paragraph, &mut context).unwrap();
        assert!(context.end_splice().unwrap().conflict);
    }

    fn row_with_cell(formatting: serde_json::Value, ordinals: &[u32]) -> TableRow {
        let content: Vec<_> = ordinals
            .iter()
            .map(|ordinal| {
                serde_json::json!({"type": "paragraph", "sourceOrdinal": ordinal, "content": []})
            })
            .collect();
        serde_json::from_value(serde_json::json!({
            "type": "tableRow",
            "cells": [
                {"type": "tableCell", "formatting": formatting, "content": content},
                {"type": "tableCell", "content": [
                    {"type": "paragraph", "sourceOrdinal": 1, "content": []}
                ]}
            ]
        }))
        .unwrap()
    }

    #[test]
    fn a_planned_paragraph_in_a_merge_continuation_cell_is_still_recorded() {
        let row = row_with_cell(serde_json::json!({"vMerge": "continue"}), &[7]);
        let mut context = context();
        context.begin_splice([1, 7], None);
        serialize_table_row(&row, &mut context).unwrap();
        let recorded = context.end_splice().unwrap();
        assert!(
            !recorded.conflict,
            "orphan continuation cell set the splice conflict"
        );
        assert!(
            recorded.written.contains_key(&7),
            "planned paragraph not recorded"
        );
        assert!(recorded.written.contains_key(&1));
        assert_eq!(recorded.order, [Some(7), Some(1)]);
    }

    #[test]
    fn an_unplanned_paragraph_in_a_horizontally_spanned_cell_still_conflicts() {
        let row = row_with_cell(serde_json::json!({"gridSpan": 2}), &[7]);
        assert!(splice_conflict(&row), "gridSpan cell was exempt");
    }

    #[test]
    fn a_parsed_merge_restart_cell_is_not_exempt_from_the_conflict() {
        let limits = crate::xml::ParseLimits::default();
        let properties = crate::xml::parse_xml(
            br#"<w:tcPr xmlns:w="w"><w:vMerge w:val="restart"/></w:tcPr>"#,
            "table.xml",
            &mut crate::xml::ParseBudget::new(&limits),
        )
        .unwrap();
        let mut row = row_with_cell(serde_json::Value::Null, &[7]);
        row.cells[0].formatting =
            crate::table::parse_document_table_cell_properties(properties.root());
        assert_eq!(
            row.cells[0]
                .formatting
                .as_ref()
                .and_then(|formatting| formatting.v_merge.as_deref()),
            Some("restart")
        );
        assert!(splice_conflict(&row), "restart cell was exempt");
    }

    #[test]
    fn row_grid_offsets_and_their_widths_survive_serialization() {
        let formatting = TableRowFormatting {
            grid_before: Some(1.0),
            grid_after: Some(2.0),
            width_before: Some(TableMeasurement {
                value: 500.0,
                kind: "dxa".to_owned(),
            }),
            width_after: Some(TableMeasurement {
                value: 10.0,
                kind: "pct".to_owned(),
            }),
            cant_split: Some(true),
            ..Default::default()
        };
        assert_eq!(
            serialize_table_row_formatting(Some(&formatting), None, None),
            "<w:trPr><w:gridBefore w:val=\"1\"/><w:gridAfter w:val=\"2\"/>\
             <w:wBefore w:w=\"500\" w:type=\"dxa\"/><w:wAfter w:w=\"10\" w:type=\"pct\"/>\
             <w:cantSplit/></w:trPr>"
        );
    }

    #[test]
    fn line_breaks_and_tabs_in_a_title_and_description_are_written_as_references() {
        let formatting = TableFormatting {
            caption: Some("a\tb".to_owned()),
            description: Some("one & two\nthree\r\nfour".to_owned()),
            ..Default::default()
        };
        assert_eq!(
            serialize_table_formatting(Some(&formatting), None),
            "<w:tblPr><w:tblCaption w:val=\"a&#9;b\"/>\
             <w:tblDescription w:val=\"one &amp; two&#10;three&#13;&#10;four\"/></w:tblPr>"
        );
    }
}
