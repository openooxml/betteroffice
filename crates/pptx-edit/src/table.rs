use pptx_parse::{
    GraphicFrameData, Table, TableCell, TableProperties, TableRow, TableRowSource, TableStructure,
    TextBody, TextParagraph,
};
use serde::{Deserialize, Serialize};
use yrs::types::{AsPrelim, text::YChange};
use yrs::{Any, Array, In, Map, MapPrelim, MapRef, Out, ReadTxn, Text, TextRef, Transact};

use crate::deck::{
    map_number, map_string, map_string_array, required_map, shape_ref, slide_ref,
    slide_shape_order, string_array, validate_rect,
};
use crate::story::{materialize_paragraph_joins, seed_plain_story, snapshot_story, story_ref};
use crate::{
    DeckSession, EditCtx, EditError, EditResult, PARA_ID, SHAPES, STORIES, ShapeReceipt,
    ShapeSnapshot, TableDraft, TextStyle,
};

/// The most rows or columns PowerPoint inserts at once.
const MAX_NEW_TABLE_SIDE: u32 = 75;
const MAX_CELL_UNITS: usize = 16_000;
const MAX_NEW_TABLE_BYTES: usize = 16 * 1024 * 1024;
/// Each `&`, `<` and `>` is an XML event of its own, and a package may hold four million.
const MAX_NEW_TABLE_ESCAPES: usize = 500_000;
/// Medium Style 2 - Accent 1, which PowerPoint gives tables in decks without a default.
const DEFAULT_TABLE_STYLE: &str = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";

#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableInsertPosition {
    Before,
    After,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableColumnWidth {
    #[default]
    Split,
    Copy,
}

#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub row_count: usize,
    pub column_count: usize,
    pub new_cell_refs: Vec<String>,
}

#[derive(Clone, Copy, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableEdit {
    InsertRow,
    DeleteRow,
    InsertColumn,
    DeleteColumn,
}

enum Action<'a> {
    Insert(TableInsertPosition, &'a [String], TableColumnWidth),
    Delete,
}

impl DeckSession {
    pub fn add_table(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &TableDraft,
    ) -> EditResult<ShapeReceipt> {
        // Peers on the previous release could not save a deck that holds one.
        if self.collaborative.get() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        validate_draft(draft)?;
        let style_id = self
            .package()
            .table_styles
            .default_style_id
            .clone()
            .filter(|id| !id.trim().is_empty())
            .unwrap_or_else(|| DEFAULT_TABLE_STYLE.to_owned());
        let empty = TableCell::from_text(TextBody {
            paragraphs: vec![TextParagraph::default()],
            ..TextBody::default()
        });
        let table = Table {
            grid: even_parts(draft.rect.width, draft.columns),
            properties: TableProperties {
                first_row: true,
                band_row: true,
                style_id: Some(style_id),
                ..TableProperties::default()
            },
            rows: even_parts(draft.rect.height, draft.rows)
                .into_iter()
                .map(|height| TableRow {
                    height,
                    cells: vec![empty.clone(); draft.columns as usize],
                })
                .collect(),
        };
        let graphic_json = serde_json::to_string(&GraphicFrameData::Table(table))
            .map_err(|error| EditError::Json(error.to_string()))?;
        let (order, index, shapes, stories) = {
            let txn = self.doc.transact();
            let order = slide_shape_order(&slide_ref(&txn, slide_id)?, &txn)?;
            let index = order.len(&txn);
            (
                order,
                index,
                required_map(&txn, SHAPES)?,
                required_map(&txn, STORIES)?,
            )
        };
        let shape_id = self.next_free_id("shape", &shapes, &self.doc.transact());
        self.automatic_undo_barrier();
        self.raise_version()?;
        let start = self.written();
        let mut story_ids = Vec::with_capacity((draft.rows * draft.columns) as usize);
        let mut txn = self.transact_for(context);
        for row in 0..draft.rows as usize {
            for column in 0..draft.columns as usize {
                let story_id = format!("story:{shape_id}:table:{row}:{column}");
                let text = draft
                    .cells
                    .get(row)
                    .and_then(|cells| cells.get(column))
                    .map_or("", String::as_str);
                seed_plain_story(
                    &stories,
                    &mut txn,
                    &story_id,
                    &self.next_id("para"),
                    text,
                    &TextStyle::default(),
                );
                story_ids.push(story_id);
            }
        }
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "graphicFrame");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", "rect");
        shape.insert(&mut txn, "graphicJson", graphic_json);
        shape.insert(&mut txn, "textStories", string_array(&story_ids));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        drop(txn);
        self.automatic_undo_barrier();
        self.track_table_since(&shape_id, start);
        self.drop_history_when_shared();
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    pub fn insert_table_row(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> EditResult<TableReceipt> {
        self.edit_table(
            context,
            slide_id,
            shape_id,
            index,
            true,
            Action::Insert(position, cells, TableColumnWidth::Split),
        )
    }

    pub fn delete_table_row(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
    ) -> EditResult<TableReceipt> {
        self.edit_table(context, slide_id, shape_id, index, true, Action::Delete)
    }

    pub fn insert_table_column(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> EditResult<TableReceipt> {
        self.insert_table_column_with_width(
            context,
            slide_id,
            shape_id,
            index,
            position,
            cells,
            TableColumnWidth::Split,
        )
    }

    #[allow(clippy::too_many_arguments)]
    pub fn insert_table_column_with_width(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width: TableColumnWidth,
    ) -> EditResult<TableReceipt> {
        self.edit_table(
            context,
            slide_id,
            shape_id,
            index,
            false,
            Action::Insert(position, cells, width),
        )
    }

    pub fn delete_table_column(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
    ) -> EditResult<TableReceipt> {
        self.edit_table(context, slide_id, shape_id, index, false, Action::Delete)
    }

    /// Runs every check of a table structure edit without changing the deck.
    pub fn check_table_edit(
        &self,
        edit: TableEdit,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> EditResult<()> {
        self.check_table_edit_with_width(
            edit,
            slide_id,
            shape_id,
            index,
            position,
            cells,
            TableColumnWidth::Split,
        )
    }

    #[allow(clippy::too_many_arguments)]
    pub fn check_table_edit_with_width(
        &self,
        edit: TableEdit,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width: TableColumnWidth,
    ) -> EditResult<()> {
        let (row_axis, action) = match edit {
            TableEdit::InsertRow => (
                true,
                Action::Insert(position, cells, TableColumnWidth::Split),
            ),
            TableEdit::DeleteRow => (true, Action::Delete),
            TableEdit::InsertColumn => (false, Action::Insert(position, cells, width)),
            TableEdit::DeleteColumn => (false, Action::Delete),
        };
        self.plan_table_edit(
            &EditCtx::local("check"),
            slide_id,
            shape_id,
            index,
            row_axis,
            action,
            false,
        )
        .map(|_| ())
    }

    fn edit_table(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        row_axis: bool,
        action: Action<'_>,
    ) -> EditResult<TableReceipt> {
        self.plan_table_edit(context, slide_id, shape_id, index, row_axis, action, true)?
            .ok_or_else(|| EditError::InvalidState("table edit was not applied".into()))
    }

    #[allow(clippy::too_many_arguments)]
    fn plan_table_edit(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        row_axis: bool,
        action: Action<'_>,
        apply: bool,
    ) -> EditResult<Option<TableReceipt>> {
        if self.collaborative.get() {
            return Err(EditError::CollaborativeStructureOperation);
        }
        let snapshot = self.snapshot()?;
        let slide = snapshot
            .slides
            .iter()
            .find(|slide| slide.id == slide_id)
            .ok_or_else(|| EditError::SlideNotFound(slide_id.into()))?;
        let shape = find_shape(&slide.shapes, shape_id)
            .ok_or_else(|| EditError::ShapeNotFound(shape_id.into()))?;
        let Some(GraphicFrameData::Table(mut table)) = shape.graphic.clone() else {
            return Err(invalid("shape must identify a table from the outline"));
        };
        validate_table(&table)?;
        validate_structure(shape)?;
        let rows = table.rows.len();
        let columns = table.grid.len();
        if shape.text_stories.len() != rows * columns {
            return Err(invalid("table cell text stories do not match its grid"));
        }
        let length = if row_axis { rows } else { columns };
        let field = if row_axis { "row" } else { "column" };
        let index = index as usize;
        if index >= length {
            return Err(invalid(format!(
                "{field} index {index} is out of range; valid range is 0..{}",
                length - 1
            )));
        }
        let mut sources = shape
            .table_structure
            .clone()
            .unwrap_or_else(|| TableStructure {
                generation: String::new(),
                story_keys: shape
                    .text_stories
                    .iter()
                    .map(|story| story.id.clone())
                    .collect(),
                grid: table.grid.clone(),
                columns: (0..columns).collect(),
                copied_columns: vec![false; columns],
                rows: table
                    .rows
                    .iter()
                    .enumerate()
                    .map(|(r, row)| TableRowSource {
                        source_row: r,
                        copied: false,
                        copied_cells: vec![false; columns],
                        height: row.height,
                        cells: (0..columns).map(|c| [r, c]).collect(),
                    })
                    .collect(),
            });
        let mut donors: Vec<Vec<(usize, Option<&str>)>> = (0..rows)
            .map(|r| (0..columns).map(|c| (r * columns + c, None)).collect())
            .collect();
        let mut refit_width = false;
        let delta = match action {
            Action::Delete => {
                if length == 1 {
                    return Err(invalid(format!("cannot delete the last {field}")));
                }
                let delta = if row_axis {
                    -table.rows[index].height
                } else {
                    -table.grid[index]
                };
                if row_axis {
                    table.rows.remove(index);
                    sources.rows.remove(index);
                    donors.remove(index);
                } else {
                    table.grid.remove(index);
                    sources.columns.remove(index);
                    sources.copied_columns.remove(index);
                    for ((row, source), donor) in table
                        .rows
                        .iter_mut()
                        .zip(&mut sources.rows)
                        .zip(&mut donors)
                    {
                        row.cells.remove(index);
                        source.cells.remove(index);
                        source.copied_cells.remove(index);
                        donor.remove(index);
                    }
                }
                delta
            }
            Action::Insert(position, cells, width_mode) => {
                let cell_count = if row_axis { columns } else { rows };
                if cells.len() > cell_count {
                    return Err(invalid(format!(
                        "cells has {} entries; supply at most {cell_count}",
                        cells.len()
                    )));
                }
                for text in cells {
                    validate_cell_text(text)?;
                }
                if rows
                    .saturating_add(1)
                    .saturating_mul(columns.saturating_add(1))
                    > 100_000
                {
                    return Err(invalid("table would exceed the 100000-cell edit limit"));
                }
                let at = index + usize::from(matches!(position, TableInsertPosition::After));
                if row_axis {
                    let row = table.rows[index].clone();
                    let mut source = sources.rows[index].clone();
                    source.copied = true;
                    source.copied_cells.fill(true);
                    table.rows.insert(at, row);
                    sources.rows.insert(at, source);
                    donors.insert(
                        at,
                        (0..columns)
                            .map(|c| {
                                (
                                    index * columns + c,
                                    Some(cells.get(c).map_or("", String::as_str)),
                                )
                            })
                            .collect(),
                    );
                } else {
                    let width = table.grid[index];
                    match width_mode {
                        TableColumnWidth::Split => {
                            if width < 2 {
                                return Err(invalid(
                                    "column width must be at least 2 EMU to split it",
                                ));
                            }
                            table.grid[index] = width - width / 2;
                            table.grid.insert(at, width / 2);
                        }
                        TableColumnWidth::Copy => {
                            table.grid.insert(at, width);
                            refit_width = true;
                        }
                    }
                    sources.columns.insert(at, sources.columns[index]);
                    sources.copied_columns.insert(at, true);
                    for (r, ((row, source), donor)) in table
                        .rows
                        .iter_mut()
                        .zip(&mut sources.rows)
                        .zip(&mut donors)
                        .enumerate()
                    {
                        row.cells.insert(at, row.cells[index].clone());
                        source.cells.insert(at, source.cells[index]);
                        source.copied_cells.insert(at, true);
                        donor.insert(
                            at,
                            (
                                r * columns + index,
                                Some(cells.get(r).map_or("", String::as_str)),
                            ),
                        );
                    }
                }
                if row_axis {
                    table.rows[index].height
                } else {
                    0
                }
            }
        };
        sources.grid.clone_from(&table.grid);
        let (width, height) = if row_axis {
            (
                shape.width,
                resize(shape.height, delta, table.rows.iter().map(|row| row.height))?,
            )
        } else {
            (
                if refit_width {
                    checked_sum(table.grid.iter().copied())?
                } else {
                    resize(shape.width, delta, table.grid.iter().copied())?
                },
                shape.height,
            )
        };
        let theme = pptx_parse::slide_theme(
            self.package(),
            slide.source_part_path.as_deref(),
            slide.layout_part_path.as_deref(),
        );
        let txn = self.doc.transact();
        let mut copies = Vec::new();
        for row in &donors {
            for &(donor, text) in row {
                let source_id = &shape.text_stories[donor].id;
                let key = storage_key(&txn, source_id)?;
                let copy = if text.is_some() {
                    let story = story_ref(&txn, source_id)?;
                    let mut snapshot = snapshot_story(&story, &txn, source_id)?;
                    if let Some(GraphicFrameData::Table(template)) = &shape.graphic {
                        let body = &template.rows[donor / columns].cells[donor % columns].text;
                        if body
                            .paragraphs
                            .iter()
                            .flat_map(|p| &p.runs)
                            .any(|run| run.field_id.is_some() || run.field_type.is_some())
                        {
                            return Err(invalid(
                                "cannot copy a template cell containing text fields",
                            ));
                        }
                        for (index, paragraph) in snapshot.paragraphs.iter_mut().enumerate() {
                            if paragraph.runs.is_empty()
                                && let Some(properties) = body
                                    .paragraphs
                                    .get(index)
                                    .or_else(|| body.paragraphs.last())
                                    .and_then(|p| {
                                        p.runs
                                            .first()
                                            .map(|run| &run.properties)
                                            .or(p.end_properties.as_ref())
                                    })
                            {
                                paragraph.runs.push(crate::TextRunSnapshot {
                                    text: String::new(),
                                    style: crate::story::style_from_run_properties(
                                        properties,
                                        Some(&theme),
                                    ),
                                });
                            }
                        }
                    }
                    Some((In::Text(story.as_prelim(&txn)), snapshot))
                } else {
                    None
                };
                copies.push((source_id.clone(), key, text, copy));
            }
        }
        let stories = required_map(&txn, STORIES)?;
        let target = shape_ref(&txn, shape_id)?;
        drop(txn);
        if !apply {
            return Ok(None);
        }
        let parent = shape
            .table_structure
            .as_ref()
            .map_or("source", |structure| structure.generation.as_str());
        let generation = loop {
            let id = self.next_id("table");
            let txn = self.doc.transact();
            let cell = |i: usize| stories.contains_key(&txn, &format!("cell:{id}:{i}"));
            if !target.contains_key(&txn, &format!("tableEdit:{id}"))
                && !(0..copies.len()).any(cell)
            {
                break id;
            }
        };
        sources.generation.clone_from(&generation);
        let ids: Vec<_> = (0..copies.len())
            .map(|i| {
                format!(
                    "story:{shape_id}:table:{}:{}:{generation}",
                    i / table.grid.len(),
                    i % table.grid.len()
                )
            })
            .collect();
        sources.story_keys = copies
            .iter()
            .enumerate()
            .map(|(i, (_, key, text, _))| {
                if text.is_some() {
                    format!("cell:{generation}:{i}")
                } else {
                    key.clone()
                }
            })
            .collect();
        let graphic_json = serde_json::to_string(&GraphicFrameData::Table(table.clone()))
            .map_err(|error| EditError::Json(error.to_string()))?;
        let source_json =
            serde_json::to_string(&sources).map_err(|error| EditError::Json(error.to_string()))?;
        let mut new_cell_refs = Vec::new();
        let start = self.written();
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        for (i, (source_id, source_key, text, copy)) in copies.into_iter().enumerate() {
            let Some((value, snapshot)) = copy else {
                continue;
            };
            let key = &sources.story_keys[i];
            let story = stories
                .insert(&mut txn, key.as_str(), value)
                .cast::<TextRef>()
                .map_err(|_| EditError::StoryNotFound(key.clone()))?;
            materialize_paragraph_joins(&story, &mut txn, &source_id)?;
            let prefix = format!("para:{source_key}:");
            let mut paragraph_index = 0;
            for diff in story.diff(&txn, YChange::identity) {
                if let Out::YMap(marker) = diff.insert {
                    let old = map_string(&marker, &txn, PARA_ID).unwrap_or_default();
                    let suffix = old.strip_prefix(&prefix).unwrap_or(&old);
                    marker.insert(&mut txn, PARA_ID, format!("para:{key}:{suffix}"));
                    if text.is_some() {
                        marker.remove(&mut txn, crate::links::EMPTY_FIELDS);
                    }
                    if text.is_some()
                        && let Some(run) = snapshot.paragraphs[paragraph_index].runs.first()
                    {
                        marker.insert(
                            &mut txn,
                            "emptyStyleJson",
                            serde_json::to_string(&run.style)
                                .map_err(|error| EditError::Json(error.to_string()))?,
                        );
                    }
                    paragraph_index += 1;
                }
            }
            if let Some(text) = text {
                let donor_east_asian = crate::story::story_east_asian_fonts(&story, &txn)
                    .into_iter()
                    .next()
                    .and_then(|paragraph| paragraph.into_iter().next())
                    .flatten();
                let mut offset = 0;
                let mut strings = Vec::new();
                for diff in story.diff(&txn, YChange::identity) {
                    match diff.insert {
                        Out::Any(Any::String(value)) => {
                            let length = value.encode_utf16().count() as u32;
                            strings.push((offset, length));
                            offset += length;
                        }
                        _ => offset += 1,
                    }
                }
                for (start, length) in strings.into_iter().rev() {
                    story.remove_range(&mut txn, start, length);
                }
                let paragraph_count = story.len(&txn);
                if paragraph_count > 1 {
                    story.remove_range(&mut txn, 1, paragraph_count - 1);
                }
                if !text.is_empty() {
                    let style = snapshot
                        .paragraphs
                        .first()
                        .and_then(|paragraph| paragraph.runs.first())
                        .map(|run| run.style.clone())
                        .unwrap_or_default();
                    crate::story::insert_styled_text(
                        &story,
                        &mut txn,
                        0,
                        text,
                        &style,
                        false,
                        donor_east_asian.as_deref(),
                    );
                    crate::story::set_link(&story, &mut txn, 0, text, None);
                }
                let snapshot = snapshot_story(&story, &txn, key)?;
                new_cell_refs.push(project_paragraph_id(
                    &snapshot.paragraphs[0].id,
                    key,
                    &ids[i],
                ));
            }
        }
        target.insert(&mut txn, format!("tableEdit:{generation}"), parent);
        target.insert(&mut txn, "tableGeneration", generation.as_str());
        target.insert(&mut txn, "tableColumnCount", table.grid.len() as f64);
        target.insert(
            &mut txn,
            "tableStoryKeys",
            Any::Array(
                sources
                    .story_keys
                    .iter()
                    .map(|key| Any::from(key.as_str()))
                    .collect::<Vec<_>>()
                    .into(),
            ),
        );
        target.insert(&mut txn, "graphicJson", graphic_json);
        target.insert(&mut txn, "tableStructureJson", source_json);
        target.insert(
            &mut txn,
            "textStories",
            Any::Array(
                ids.iter()
                    .map(|id| Any::from(id.as_str()))
                    .collect::<Vec<_>>()
                    .into(),
            ),
        );
        target.insert(&mut txn, "width", width as f64);
        target.insert(&mut txn, "height", height as f64);
        drop(txn);
        self.automatic_undo_barrier();
        self.track_table_since(shape_id, start);
        self.table_edits
            .borrow_mut()
            .entry(shape_id.to_owned())
            .or_default()
            .push(generation);
        Ok(Some(TableReceipt {
            slide_id: slide_id.into(),
            shape_id: shape_id.into(),
            row_count: table.rows.len(),
            column_count: table.grid.len(),
            new_cell_refs,
        }))
    }

    /// How many items this session has written.
    pub(crate) fn written(&self) -> u32 {
        let client = yrs::ClientID::new(self.client_id);
        self.doc.transact().state_vector().get(&client)
    }

    /// Ties what was written since `start` to the table `shape_id`: undo and redo forget it when
    /// the deck becomes shared.
    pub(crate) fn track_table_since(&self, shape_id: &str, start: u32) {
        let end = self.written();
        if end > start {
            let mut changes = yrs::IdSet::new();
            let first = yrs::ID::new(yrs::ClientID::new(self.client_id), start);
            changes.insert(first, end - start);
            self.undo.borrow_mut().track_structure(shape_id, changes);
        }
    }
}

/// Whether `shape` is a table that no file holds yet, so that a save writes it as a new shape.
pub(crate) fn is_new<T: ReadTxn>(shape: &MapRef, txn: &T) -> bool {
    let is_table = |json: String| {
        let graphic = serde_json::from_str(&json);
        matches!(graphic, Ok(GraphicFrameData::Table(_)))
    };
    map_number(shape, txn, "sourceId") == Some(0.0)
        && map_string(shape, txn, "graphicJson").is_some_and(is_table)
}

fn validate_cell_text(text: &str) -> EditResult<()> {
    if text.contains(['\r', '\n']) {
        return Err(invalid(
            "cells text must not contain line breaks; give each cell one line of text",
        ));
    }
    crate::model::validate_xml_text(text)?;
    if text.encode_utf16().count() > MAX_CELL_UNITS {
        return Err(invalid("cells text must fit in 16000 UTF-16 units"));
    }
    Ok(())
}

pub(crate) fn validate_draft(draft: &TableDraft) -> EditResult<()> {
    validate_rect(draft.rect)?;
    crate::model::validate_xml_text(&draft.name)?;
    for (field, count, size) in [
        ("rows", draft.rows, draft.rect.height),
        ("columns", draft.columns, draft.rect.width),
    ] {
        if !(1..=MAX_NEW_TABLE_SIDE).contains(&count) {
            return Err(invalid(format!(
                "a new table has 1 to {MAX_NEW_TABLE_SIDE} {field}, not {count}"
            )));
        }
        if size < i64::from(count) {
            return Err(invalid(format!(
                "the table is too small for {count} {field}"
            )));
        }
    }
    if draft.cells.len() > draft.rows as usize {
        return Err(invalid(format!(
            "cells has {} rows; supply at most {}",
            draft.cells.len(),
            draft.rows
        )));
    }
    for row in &draft.cells {
        if row.len() > draft.columns as usize {
            return Err(invalid(format!(
                "a row of cells has {} entries; supply at most {}",
                row.len(),
                draft.columns
            )));
        }
        row.iter().try_for_each(|text| validate_cell_text(text))?;
    }
    if draft.cells.iter().flatten().map(String::len).sum::<usize>() > MAX_NEW_TABLE_BYTES {
        return Err(invalid(
            "the cells of a new table hold at most 16 MiB of text",
        ));
    }
    let letters = draft.cells.iter().flatten().flat_map(|text| text.bytes());
    if letters.filter(|letter| b"&<>".contains(letter)).count() > MAX_NEW_TABLE_ESCAPES {
        return Err(invalid(format!(
            "new cells hold at most {MAX_NEW_TABLE_ESCAPES} of the characters &, < and >"
        )));
    }
    Ok(())
}

/// `total` in `count` whole parts that differ by at most one and add up to it.
fn even_parts(total: i64, count: u32) -> Vec<i64> {
    let count = i64::from(count);
    (0..count)
        .map(|part| total * (part + 1) / count - total * part / count)
        .collect()
}

fn resize(size: i64, delta: i64, parts: impl Iterator<Item = i64>) -> EditResult<i64> {
    let floor = checked_sum(parts)?;
    Ok(size
        .checked_add(delta)
        .filter(|size| *size <= 1_000_000_000_000_000)
        .map_or(floor, |size| size.max(floor)))
}

fn checked_sum(mut values: impl Iterator<Item = i64>) -> EditResult<i64> {
    values
        .try_fold(0_i64, |sum, value| sum.checked_add(value))
        .filter(|sum| *sum > 0 && *sum <= 1_000_000_000_000_000)
        .ok_or_else(|| invalid("table geometry exceeds the supported range"))
}

pub(crate) fn validate_table(table: &Table) -> EditResult<()> {
    if table.rows.is_empty()
        || table.grid.is_empty()
        || table.grid.iter().any(|w| *w <= 0)
        || table
            .rows
            .iter()
            .any(|row| row.height <= 0 || row.cells.len() != table.grid.len())
    {
        return Err(invalid(
            "table must have a rectangular grid with positive column widths and row heights",
        ));
    }
    if table
        .rows
        .iter()
        .flat_map(|row| &row.cells)
        .any(|cell| cell.merged || cell.grid_span != 1 || cell.row_span != 1)
    {
        return Err(invalid(
            "merged table cells are unsupported for structural edits; unmerge the table first",
        ));
    }
    Ok(())
}

fn find_shape<'a>(shapes: &'a [ShapeSnapshot], id: &str) -> Option<&'a ShapeSnapshot> {
    shapes.iter().find_map(|shape| {
        if shape.id == id {
            Some(shape)
        } else {
            find_shape(&shape.children, id)
        }
    })
}

fn invalid(message: impl Into<String>) -> EditError {
    EditError::InvalidTable(message.into())
}

pub(crate) fn source_cell(shape: &ShapeSnapshot, story_id: &str) -> Option<[usize; 2]> {
    let pptx_parse::TextTarget::TableCell { row, cell } =
        crate::save::text_target(story_id, &shape.id).ok()?
    else {
        return None;
    };
    match &shape.table_structure {
        Some(structure) => structure.rows.get(row)?.cells.get(cell).copied(),
        None => Some([row, cell]),
    }
}

pub(crate) fn validate_structure(shape: &ShapeSnapshot) -> EditResult<()> {
    let Some(structure) = &shape.table_structure else {
        return Ok(());
    };
    let Some(GraphicFrameData::Table(table)) = &shape.graphic else {
        return Err(invalid("table structure requires a table"));
    };
    validate_table(table)?;
    if structure.grid != table.grid
        || structure.columns.len() != table.grid.len()
        || structure.copied_columns.len() != table.grid.len()
        || structure.rows.len() != table.rows.len()
        || structure.story_keys.len() != shape.text_stories.len()
        || structure
            .story_keys
            .iter()
            .collect::<std::collections::HashSet<_>>()
            .len()
            != structure.story_keys.len()
        || shape.text_stories.len() != table.rows.len() * table.grid.len()
        || structure.rows.iter().zip(&table.rows).any(|(source, row)| {
            source.height != row.height
                || source.cells.len() != row.cells.len()
                || source.copied_cells.len() != row.cells.len()
        })
    {
        return Err(invalid("table grid, rows and text stories must agree"));
    }
    for (i, story) in shape.text_stories.iter().enumerate() {
        let expected = format!(
            "story:{}:table:{}:{}:",
            shape.id,
            i / table.grid.len(),
            i % table.grid.len()
        );
        if !story.id.starts_with(&expected) {
            return Err(invalid(
                "table text stories must match current cell positions",
            ));
        }
    }
    Ok(())
}

pub(crate) fn storage_key<T: ReadTxn>(txn: &T, story_id: &str) -> EditResult<String> {
    let Some((shape_id, address)) = story_id
        .strip_prefix("story:")
        .and_then(|id| id.split_once(":table:"))
    else {
        return Ok(story_id.into());
    };
    let shape = shape_ref(txn, shape_id)?;
    let Some(generation) = map_string(&shape, txn, "tableGeneration") else {
        return Ok(story_id.into());
    };
    let missing = || EditError::StoryNotFound(story_id.into());
    let (row, rest) = address.split_once(':').ok_or_else(missing)?;
    let (column, suffix) = rest.split_once(':').ok_or_else(missing)?;
    let row: usize = row.parse().map_err(|_| missing())?;
    let column: usize = column.parse().map_err(|_| missing())?;
    let columns = map_number(&shape, txn, "tableColumnCount")
        .filter(|n| n.fract() == 0.0 && *n > 0.0)
        .ok_or_else(missing)? as usize;
    if suffix != generation
        || column >= columns
        || address != format!("{row}:{column}:{generation}")
    {
        return Err(missing());
    }
    let at = row
        .checked_mul(columns)
        .and_then(|at| at.checked_add(column))
        .ok_or_else(missing)?;
    let Some(Out::Any(Any::Array(keys))) = shape.get(txn, "tableStoryKeys") else {
        return Err(missing());
    };
    match keys.get(at) {
        Some(Any::String(key)) => Ok(key.to_string()),
        _ => Err(missing()),
    }
}

pub(crate) fn project_paragraph_id(id: &str, storage_key: &str, public_id: &str) -> String {
    if storage_key == public_id {
        return id.into();
    }
    match id.strip_prefix(&format!("para:{storage_key}:")) {
        Some(suffix) => format!("para:{public_id}:{suffix}"),
        None => format!("para:{public_id}:id:{id}"),
    }
}

pub(crate) fn validate_history<T: ReadTxn>(txn: &T, shape: &ShapeSnapshot) -> EditResult<()> {
    let Some(structure) = &shape.table_structure else {
        return Ok(());
    };
    let map = shape_ref(txn, &shape.id)?;
    if map_string(&map, txn, "tableGeneration").as_deref() != Some(structure.generation.as_str())
        || map_number(&map, txn, "tableColumnCount") != Some(structure.grid.len() as f64)
        || map_string_array(&map, txn, "tableStoryKeys")? != structure.story_keys
    {
        return Err(invalid("table story storage and geometry must agree"));
    }
    Ok(())
}

#[derive(Debug, Default, PartialEq)]
pub(crate) struct EditLog {
    generation: Option<String>,
    pub(crate) edits: std::collections::BTreeMap<String, String>,
}

impl EditLog {
    /// The current generation and every structural edit it descends from.
    pub(crate) fn lineage(&self) -> std::collections::HashSet<&str> {
        let mut lineage = std::collections::HashSet::new();
        let mut current = self.generation.as_deref();
        while let Some(generation) = current {
            if !lineage.insert(generation) {
                break;
            }
            current = self.edits.get(generation).map(String::as_str);
        }
        lineage
    }
}

pub(crate) fn edit_log(doc: &yrs::Doc, shape_id: &str) -> EditLog {
    let txn = doc.transact();
    let Ok(shape) = shape_ref(&txn, shape_id) else {
        return EditLog::default();
    };
    EditLog {
        generation: map_string(&shape, &txn, "tableGeneration"),
        edits: shape
            .iter(&txn)
            .filter_map(|(key, value)| {
                let id = key.strip_prefix("tableEdit:")?;
                let Out::Any(Any::String(parent)) = value else {
                    return None;
                };
                Some((id.to_owned(), parent.to_string()))
            })
            .collect(),
    }
}
