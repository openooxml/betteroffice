//! Splitting one table into two.

use yrs::{Any, Map, MapPrelim, MapRef, ReadTxn, Text, Transact};

use super::{
    CellAnchor, TableData, TableLocator, TableReceipt, anchors, bare_story_id,
    create_cell_paragraphs, fresh_cell_story, fresh_row_slot, invalid, read_table, receipt,
    reconstruct_rows, reset_cell_spans, story_ids, table_base, write_table,
};
use crate::identity::IdAllocator;
use crate::op::OpResult;
use crate::{
    EditCtx, EditingDoc, KIND_KEY, PARA_ID, PILCROW_KIND, ParagraphIdOrigin, insertion_attrs,
};

/// Key of a table that was split: the id of the table of the opened file it is a part of, also
/// when all its rows were added since.
const SOURCE_TABLE: &str = "sourceTable";

/// Key of a cell that continues a merged cell below a split: `story#row`, the merged cell of the
/// opened file and how many rows below its start this cell began there.
pub(super) const MERGED_ROW: &str = "_mergedRow";

/// The table of the opened file that `cells` come from. The story of a cell added since ends in
/// `~` and the client.
fn source_table<'a>(mut cells: impl Iterator<Item = &'a CellAnchor>) -> Option<String> {
    cells.find_map(|anchor| {
        let (table, cell) = anchor.cell.story.rsplit_once(":r")?;
        (!cell.contains('~')).then(|| table.to_owned())
    })
}

/// The [`MERGED_ROW`] of the cell that continues `anchor` `below` rows under its start.
fn merged_row(anchor: &CellAnchor, below: usize) -> Any {
    let (story, above) = match anchor.cell.tc_pr.get(MERGED_ROW) {
        Some(Any::String(from)) => from
            .rsplit_once('#')
            .and_then(|(story, row)| Some((story, row.parse::<usize>().ok()?)))
            .unwrap_or((anchor.cell.story.as_str(), 0)),
        _ => (anchor.cell.story.as_str(), 0),
    };
    Any::from(format!("{story}#{}", above + below))
}

/// The row of the opened file that a cell story not added since is in.
fn source_row(story: &str) -> Option<usize> {
    let (_, cell) = story.rsplit_once(":r")?;
    cell.split_once('c')
        .filter(|_| !cell.contains('~'))
        .and_then(|(row, _)| row.parse().ok())
}

impl EditingDoc {
    /// Whether a merged cell of `locator`'s table, or of a table inside it, hides content in the
    /// cells below its first row, which only the opened file has: changing the merge, or saving
    /// the tables anew, would lose it.
    pub fn table_hides_content(&self, locator: &TableLocator) -> OpResult<bool> {
        let txn = self.yrs_doc().transact();
        self.hides_content(&txn, &super::table_at(&txn, locator)?.1)
    }

    fn hides_content(&self, txn: &impl ReadTxn, table: &MapRef) -> OpResult<bool> {
        let Some(source) = self.source_metadata() else {
            return Ok(false);
        };
        let tables = &source.read().provenance.tables;
        let mut hiding = (tables.iter())
            .filter(|(_, layout)| {
                let mut cells = layout.rows.iter().flat_map(|row| &row.cells);
                cells.any(|cell| cell.hides)
            })
            .peekable();
        // Most documents have none, and this runs for every selection in a table.
        if hiding.peek().is_none() {
            return Ok(false);
        }
        let (cells, _) = anchors(&read_table(table, txn)?)?;
        Ok(hiding.any(|(id, layout)| {
            let is_inside = cells.iter().any(|cell| {
                (id.strip_prefix(cell.cell.story.as_str()))
                    .is_some_and(|rest| rest.starts_with(":t"))
            });
            layout.hides_content(|start| {
                is_inside && crate::story_ref(txn, start).is_ok()
                    || (cells.iter()).any(|cell| cell.rowspan > 1 && cell.cell.story == start)
            })
        }))
    }

    /// The properties of the paragraphs that the opened file has where `anchor`'s merged cell
    /// covers the row `below` its start, whose cells `row` holds. One plain paragraph elsewhere.
    fn covered_paragraphs(
        &self,
        anchor: &CellAnchor,
        below: usize,
        row: &[CellAnchor],
    ) -> OpResult<Vec<Vec<(String, Any)>>> {
        let plain = || vec![Vec::new()];
        let Some(source) = self.source_metadata() else {
            return Ok(plain());
        };
        let Any::String(merged) = merged_row(anchor, below) else {
            return Ok(plain());
        };
        let Some((story, offset)) = merged.rsplit_once('#') else {
            return Ok(plain());
        };
        let tables = &source.read().provenance.tables;
        let at = || {
            let (table, _) = story.rsplit_once(":r")?;
            let first = source_row(story)?;
            let layout = tables.get(table)?;
            let start = (layout.rows.get(first)?.cells.iter())
                .find(|cell| cell.story.as_deref() == Some(story))?;
            let row = if row.is_empty() {
                first + offset.parse::<usize>().ok()?
            } else {
                // A row added since has no cell of the opened file.
                row.iter().find_map(|cell| source_row(&cell.cell.story))?
            };
            let covered = (layout.rows.get(row)?.cells.iter())
                .any(|cell| cell.column == start.column && cell.story.is_none());
            (row > first && covered).then_some((table, row as u32, start.column))
        };
        let Some((table, row, column)) = at() else {
            return Ok(plain());
        };
        let paragraphs = (source.covered_paragraphs(table, row, column)).map_err(invalid)?;
        Ok(if paragraphs.is_empty() {
            plain()
        } else {
            paragraphs
        })
    }

    /// Moves the rows from `row` on into a second table after the first, with an empty paragraph
    /// between them. At row 0 the table stays whole and only the paragraph is inserted, above it.
    /// A cell merged across the split ends at it, and an empty cell continues it below.
    ///
    /// Each half stores its rows in one value, so a concurrent edit of the table can repeat or
    /// lose rows: only for a document no one else edits. `ctx` cannot be suggesting.
    pub fn split_table(
        &self,
        ctx: &EditCtx,
        locator: &TableLocator,
        row: u32,
    ) -> OpResult<TableReceipt> {
        if ctx.is_suggesting() {
            return Err(invalid("a table split cannot be suggested"));
        }
        let _watch = self.watch_provenance(crate::provenance::WatchKind::All);
        let mut txn = self.transact_for(ctx);
        let (story, table, offset) = self.table_to_change(&txn, locator)?;
        let mut upper = read_table(&table, &txn)?;
        let row = row as usize;
        if row >= upper.rows.len() {
            return Err(invalid(format!("row {row} is outside the table")));
        }
        let floating = upper.tbl_pr.get("floating");
        if floating.is_some_and(|value| !matches!(value, Any::Null | Any::Undefined)) {
            return Err(invalid("a floating table cannot be split"));
        }
        if table.contains_key(&txn, "blockId") {
            return Err(invalid("a table in a field result cannot be split"));
        }
        if self.hides_content(&txn, &table)? {
            return Err(invalid(
                "a table whose merged cells hide content cannot be split",
            ));
        }

        let mut created = Vec::new();
        let mut paragraphs = Vec::new();
        let mut lower = None;
        let mut source = None;
        if row > 0 {
            let (cell_anchors, columns) = anchors(&upper)?;
            source = (crate::map_string(&table, &txn, SOURCE_TABLE))
                .or_else(|| source_table(cell_anchors.iter()));
            let base = cell_anchors
                .first()
                .and_then(|anchor| bare_story_id(&anchor.cell.story).rsplit_once(":r"))
                .map_or_else(|| table_base(locator), |(base, _)| base.to_owned());
            let mut used = story_ids(&txn);
            let row_slot = fresh_row_slot(&used, &base, upper.rows.len(), columns);
            let starts = cell_anchors.iter().filter(|anchor| anchor.row == row);
            let starts: Vec<_> = starts.cloned().collect();
            let (mut above, mut below) = (Vec::new(), Vec::new());
            for mut anchor in cell_anchors {
                let end = anchor.row + anchor.rowspan;
                if anchor.row >= row {
                    anchor.row -= row;
                    below.push(anchor);
                    continue;
                }
                if end > row {
                    let continued = merged_row(&anchor, row - anchor.row);
                    let mut cell = reset_cell_spans(anchor.cell.clone());
                    cell.tc_pr.insert(MERGED_ROW.to_owned(), continued);
                    cell.story = fresh_cell_story(
                        &mut used,
                        &base,
                        row_slot,
                        anchor.column,
                        self.client_id(),
                    );
                    created.push(cell.story.clone());
                    paragraphs.push(self.covered_paragraphs(&anchor, row - anchor.row, &starts)?);
                    below.push(CellAnchor {
                        row: 0,
                        rowspan: end - row,
                        cell,
                        ..anchor
                    });
                    anchor.rowspan = row - anchor.row;
                }
                above.push(anchor);
            }
            let rows = upper.rows.split_off(row);
            lower = Some(TableData {
                tbl_pr: upper.tbl_pr.clone(),
                grid: upper.grid.clone(),
                rows: reconstruct_rows(rows, below)?,
            });
            upper.rows = reconstruct_rows(upper.rows, above)?;
        }

        let mut receipt = receipt(
            locator.clone(),
            Some(&upper),
            created,
            Vec::new(),
            Vec::new(),
        )?;
        let mut ids = IdAllocator::new(self, &txn);
        let paragraph_at = offset + u32::from(lower.is_some());
        let para_id = ids.session_key(self, &txn);
        let pilcrow = story.insert_embed_with_attributes(
            &mut txn,
            paragraph_at,
            MapPrelim::default(),
            insertion_attrs(None, None),
        );
        pilcrow.insert(&mut txn, KIND_KEY, PILCROW_KIND);
        pilcrow.insert(&mut txn, PARA_ID, para_id.as_str());
        ids.bind(&mut txn, &pilcrow, &para_id, ParagraphIdOrigin::Authored);
        receipt.new_para_ids.push(para_id);
        for (cell, paragraphs) in receipt.created_story_ids.iter().zip(paragraphs) {
            let para_ids = create_cell_paragraphs(self, &mut txn, &mut ids, cell, paragraphs)?;
            receipt.new_para_ids.extend(para_ids);
        }
        if let Some(lower) = lower {
            write_table(&mut txn, &table, &upper);
            let below = story.insert_embed_with_attributes(
                &mut txn,
                paragraph_at + 1,
                MapPrelim::default(),
                insertion_attrs(None, None),
            );
            below.insert(&mut txn, KIND_KEY, "table");
            write_table(&mut txn, &below, &lower);
            if let Some(source) = source {
                table.insert(&mut txn, SOURCE_TABLE, source.as_str());
                below.insert(&mut txn, SOURCE_TABLE, source.as_str());
            }
        }
        Ok(receipt)
    }
}

#[cfg(test)]
mod tests {
    use serde_json::Value;
    use yrs::{ReadTxn, Transact};

    use super::super::table_at;
    use super::*;
    use crate::{CellLoc, ChangeTarget, SegmentContent, project_story};

    fn cell(text: &str, properties: &str) -> String {
        format!(
            "<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/>{properties}</w:tcPr>\
             <w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"
        )
    }

    /// `Before`, a table with a repeated header row and `A` merged over the three rows below it,
    /// then `After`. `inner` goes into the last cell, `properties` into `w:tblPr`.
    fn document(properties: &str, inner: &str) -> EditingDoc {
        let continued = cell("", "<w:vMerge/>");
        let body = format!(
            "<w:p><w:r><w:t>Before</w:t></w:r></w:p>\
             <w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/>{properties}<w:tblW w:w=\"2000\" w:type=\"dxa\"/>\
             <w:tblLook w:firstRow=\"1\" w:lastRow=\"1\"/></w:tblPr>\
             <w:tblGrid><w:gridCol w:w=\"900\"/><w:gridCol w:w=\"1100\"/></w:tblGrid>\
             <w:tr><w:trPr><w:tblHeader/></w:trPr>{}{}</w:tr>\
             <w:tr>{}{}</w:tr><w:tr>{continued}{}</w:tr>\
             <w:tr>{continued}<w:tc>{inner}<w:p><w:r><w:t>3</w:t></w:r></w:p></w:tc></w:tr></w:tbl>\
             <w:p><w:r><w:t>After</w:t></w:r></w:p>",
            cell("H1", ""),
            cell("H2", ""),
            cell(
                "A",
                "<w:shd w:val=\"clear\" w:fill=\"FFFF00\"/><w:vMerge w:val=\"restart\"/>"
            ),
            cell("1", ""),
            cell("2", ""),
        );
        let doc = EditingDoc::new(76);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        doc
    }

    fn direct() -> EditCtx {
        EditCtx::local("Ada", "2026-07-14T10:00:00Z")
    }

    fn table(index: u32) -> TableLocator {
        TableLocator::new("body", index)
    }

    /// The units of `story`, each table as its rows of `text:rowspan`, `h` before a header row.
    fn lines(doc: &EditingDoc, story: &str) -> Vec<String> {
        let segments = doc.story_segments(story).unwrap();
        let mut lines = Vec::new();
        for segment in segments {
            match segment.content {
                SegmentContent::Text(text) => lines.push(text),
                SegmentContent::Pilcrow(_) => lines.push("¶".to_owned()),
                SegmentContent::OtherEmbed { payload, .. } => {
                    let rows = serde_json::to_value(&payload["rows"]).unwrap();
                    for row in rows.as_array().unwrap() {
                        let header = if row["trPr"]["isHeader"] == true {
                            "h"
                        } else {
                            "|"
                        };
                        let cells = row["cells"].as_array().unwrap().iter().map(|cell| {
                            let story = cell["story"].as_str().unwrap();
                            let text = &doc.paragraphs(story).unwrap()[0].text;
                            format!(" {text}:{}", cell["tcPr"]["rowspan"])
                        });
                        lines.push(format!("{header}{}", cells.collect::<String>()));
                    }
                }
            }
        }
        lines
    }

    fn cell_stories(doc: &EditingDoc) -> Vec<String> {
        let txn = doc.yrs_doc().transact();
        let stories = txn.get_map(crate::STORIES).unwrap();
        let live = crate::live_stories(&stories, &txn);
        let mut ids: Vec<String> = live.map(|(id, _)| id.to_string()).collect();
        ids.sort();
        ids
    }

    #[test]
    fn a_split_keeps_rows_properties_and_merged_cells_on_both_sides() {
        let doc = document("", "");
        let before = doc.table_payload(&table(0)).unwrap();
        let receipt = doc.split_table(&direct(), &table(0), 2).unwrap();
        assert_eq!((receipt.rows, receipt.columns), (2, 2));
        assert_eq!(receipt.created_story_ids, ["body:t0:r4c0~76"]);
        assert_eq!(
            lines(&doc, "body"),
            [
                "Before",
                "¶",
                "h H1:1 H2:1",
                "| A:1 1:1",
                "¶",
                "| :2 2:1",
                "| 3:1",
                "After",
                "¶"
            ]
        );
        let (upper, lower) = (
            doc.table_payload(&table(0)).unwrap(),
            doc.table_payload(&table(1)).unwrap(),
        );
        for key in ["tblPr", "grid"] {
            assert_eq!((&upper[key], &lower[key]), (&before[key], &before[key]));
        }
        let fill = |payload: &Any, row: usize| {
            let rows: Value = serde_json::to_value(payload).unwrap();
            rows[row]["cells"][0]["tcPr"]["backgroundColor"].clone()
        };
        assert_eq!(fill(&upper["rows"], 1), "FFFF00");
        assert_eq!(fill(&lower["rows"], 0), "FFFF00");
        let paragraphs = doc.paragraphs("body").unwrap();
        assert_eq!(paragraphs[1].para_id, receipt.new_para_ids[0]);
    }

    #[test]
    fn a_split_at_the_first_row_only_adds_a_paragraph_above() {
        let doc = document("", "");
        let before = doc.table_payload(&table(0)).unwrap();
        let receipt = doc.split_table(&direct(), &table(0), 0).unwrap();
        assert_eq!(receipt.new_para_ids.len(), 1);
        assert_eq!(doc.table_payload(&table(0)).unwrap(), before);
        assert_eq!(
            lines(&doc, "body")[..4],
            ["Before", "¶", "¶", "h H1:1 H2:1"]
        );
    }

    #[test]
    fn undo_and_redo_of_a_split_are_one_exact_step() {
        for row in 0..4 {
            let doc = document("", "");
            let state = || (project_story(&doc, "body").unwrap(), cell_stories(&doc));
            let before = state();
            let mut undo = doc.undo_manager();
            doc.split_table(&direct(), &table(0), row).unwrap();
            let after = state();
            assert!(undo.undo());
            assert_eq!(state(), before);
            assert!(undo.redo());
            assert_eq!(state(), after);
            assert!(undo.undo());
            assert_eq!(state(), before);
            assert!(!undo.undo());
        }
    }

    #[test]
    fn halves_split_again_never_share_a_cell() {
        let doc = document("", "");
        doc.split_table(&direct(), &table(0), 3).unwrap();
        doc.split_table(&direct(), &table(0), 2).unwrap();
        doc.insert_row(&direct(), &CellLoc::new("body", 1, 0, 0), false)
            .unwrap();
        doc.split_table(&direct(), &table(1), 1).unwrap();
        assert_eq!(
            lines(&doc, "body"),
            [
                "Before",
                "¶",
                "h H1:1 H2:1",
                "| A:1 1:1",
                "¶",
                "| :1 :1",
                "¶",
                "| :1 2:1",
                "¶",
                "| :1 3:1",
                "After",
                "¶"
            ]
        );
        let mut stories: Vec<String> = (0..4)
            .flat_map(|index| {
                let rows = serde_json::to_value(&doc.table_payload(&table(index)).unwrap()["rows"]);
                let rows = rows.unwrap();
                let cells = rows.as_array().unwrap().iter();
                cells
                    .flat_map(|row| row["cells"].as_array().unwrap().clone())
                    .map(|cell| cell["story"].as_str().unwrap().to_owned())
                    .collect::<Vec<_>>()
            })
            .collect();
        let count = stories.len();
        stories.sort();
        stories.dedup();
        assert_eq!((stories.len(), count), (10, 10));
    }

    #[test]
    fn a_nested_table_splits_inside_its_cell_and_moves_with_its_row() {
        let row = |text| format!("<w:tr>{}</w:tr>", cell(text, ""));
        let inner = format!(
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/></w:tblGrid>{}{}</w:tbl>",
            row("x"),
            row("y")
        );
        let doc = document("", &inner);
        let story = "body:t0:r3c0";
        doc.split_table(&direct(), &TableLocator::new(story, 0), 1)
            .unwrap();
        doc.split_table(&direct(), &table(0), 3).unwrap();
        assert_eq!(lines(&doc, story), ["| x:1", "¶", "| y:1", "3", "¶"]);
        let rows = serde_json::to_value(&doc.table_payload(&table(1)).unwrap()["rows"]).unwrap();
        assert_eq!(rows[0]["cells"][1]["story"], story);
    }

    #[test]
    fn suggested_rows_stay_pending_in_the_half_that_holds_them() {
        let suggesting = direct().suggesting();
        for accept in [true, false] {
            let doc = document("", "");
            let inserted = doc
                .insert_row(&suggesting, &CellLoc::new("body", 0, 0, 0), true)
                .unwrap();
            let last = CellLoc::new("body", 0, 4, 1);
            let deleted = doc
                .delete_row(&suggesting, &crate::TableRange::cell(last))
                .unwrap();
            doc.split_table(&direct(), &table(0), 3).unwrap();
            for revision in [&inserted.revision_ids[0], &deleted.revision_ids[0]] {
                let target = ChangeTarget::Revision(revision.clone());
                if accept {
                    doc.accept_change(&direct(), &target).unwrap();
                } else {
                    doc.reject_change(&direct(), &target).unwrap();
                }
            }
            let expected: &[&str] = if accept {
                &["h H1:1 H2:1", "h :1 :1", "| A:1 1:1", "¶", "| :1 2:1"]
            } else {
                &["h H1:1 H2:1", "| A:1 1:1", "¶", "| :2 2:1", "| 3:1"]
            };
            let lines = lines(&doc, "body");
            assert_eq!(&lines[2..lines.len() - 2], expected);
        }
    }

    #[test]
    fn a_split_it_cannot_do_changes_nothing() {
        let floating = "<w:tblpPr w:vertAnchor=\"page\" w:tblpY=\"900\"/>";
        for (doc, row, reason) in [
            (document("", ""), 4, "row 4 is outside the table"),
            (
                document(floating, ""),
                2,
                "a floating table cannot be split",
            ),
        ] {
            let before = project_story(&doc, "body").unwrap();
            let error = doc.split_table(&direct(), &table(0), row).unwrap_err();
            assert!(error.to_string().contains(reason), "{error}");
            assert_eq!(project_story(&doc, "body").unwrap(), before);
        }
        for hidden in [
            "<w:r><w:t>hidden</w:t></w:r>",
            "<w:r><w:footnoteReference w:id=\"2\"/></w:r>",
            "<w:bookmarkStart w:id=\"4\" w:name=\"b\"/><w:bookmarkEnd w:id=\"4\"/>",
        ] {
            let body = format!(
                "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/><w:gridCol w:w=\"900\"/></w:tblGrid>\
                 <w:tr>{}{}</w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p>{hidden}</w:p></w:tc>{}</w:tr>\
                 <w:tr>{}{}</w:tr></w:tbl><w:p/>",
                cell("A", "<w:vMerge w:val=\"restart\"/>"),
                cell("1", ""),
                cell("2", ""),
                cell("B", ""),
                cell("3", ""),
            );
            let doc = EditingDoc::new(76);
            crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes())
                .unwrap();
            let before = project_story(&doc, "body").unwrap();
            assert!(doc.table_hides_content(&table(0)).unwrap(), "{hidden}");
            for row in 0..3 {
                let error = doc.split_table(&direct(), &table(0), row).unwrap_err();
                assert!(error.to_string().contains("hide content"), "{error}");
            }
            assert_eq!(project_story(&doc, "body").unwrap(), before);
        }
        let doc = document("", "");
        assert!(!doc.table_hides_content(&table(0)).unwrap());
        assert!(
            doc.split_table(&direct().suggesting(), &table(0), 2)
                .is_err()
        );
        {
            let mut txn = doc.transact_for(&direct());
            let (_, map, _) = table_at(&txn, &table(0)).unwrap();
            map.insert(&mut txn, "blockId", "field-result");
        }
        let error = doc.split_table(&direct(), &table(0), 2).unwrap_err();
        assert!(error.to_string().contains("field result"), "{error}");
    }
}
