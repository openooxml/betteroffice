use std::sync::Arc;

use docx_parse::shape::Shape;
use serde_json::Value;

use super::{
    BlockContent, Dirty, Document, EditCtx, Error, InlineNode, Paragraph, ParagraphContent,
    Receipt, Result, RunContent, collect_paragraphs, edit_plain_paragraph, get_paragraph_text,
};

impl Document {
    pub(super) fn replace_text_box_paragraph(
        &mut self,
        id: &str,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Option<Receipt>> {
        let canonical =
            |error: serde_json::Error| docx_parse::ParseError::Canonical(error.to_string());
        let mut receipt = None;
        let mut unchanged = false;
        let body = edit_blocks(&self.model.body.content, id, &mut |value, locked| {
            if context.suggesting.is_some() {
                return Err(Error::SuggestingEditUnsupported);
            }
            if receipt.is_some() {
                return Err(Error::AmbiguousParagraph(id.to_owned()));
            }
            if locked {
                return Err(Error::UnsupportedParagraphEdit(id.to_owned()));
            }
            let mut paragraph = serde_json::from_value(value.clone()).map_err(canonical)?;
            unchanged = self.dirty == Dirty::Clean && get_paragraph_text(&paragraph) == text;
            let (edited, _) = edit_plain_paragraph(&mut paragraph, id, text, client_id, context)?;
            let value = serde_json::to_value(paragraph).map_err(canonical)?;
            receipt = Some(edited);
            Ok(value)
        })?;
        let Some(body) = body else {
            return Ok(None);
        };
        // A text box edit rewrites the entire body, including marks outside the box.
        let marks = self.tracked_mark_ordinals()?;
        if !marks.is_empty() {
            if unchanged {
                return Ok(receipt);
            }
            let mut paragraphs = Vec::new();
            collect_paragraphs(&body, &mut paragraphs);
            let marked = |value: &Value| {
                value["sourceOrdinal"]
                    .as_u64()
                    .and_then(|n| u32::try_from(n).ok())
                    .is_some_and(|ordinal| marks.contains(&ordinal))
            };
            let unsupported = || Error::UnsupportedParagraphEdit(id.to_owned());
            for paragraph in paragraphs {
                if paragraph.source_ordinal.is_some_and(|n| marks.contains(&n)) {
                    return Err(unsupported());
                }
                edit_paragraph(paragraph, &marked, &mut |_, _| Err(unsupported()))?;
            }
        }
        let mut sections = self.model.body.sections.clone();
        if let Some(sections) = &mut sections {
            let mut start = 0;
            for section in sections {
                let end = start + section.content.len();
                let content = body
                    .get(start..end)
                    .ok_or_else(|| Error::UnsupportedParagraphEdit(id.to_owned()))?;
                section.content.clone_from_slice(content);
                start = end;
            }
        }
        let model = self.model_mut();
        model.body.content = body;
        model.body.sections = sections;
        self.session_baseline = None;
        Ok(receipt)
    }
}

fn edit_blocks(
    blocks: &[BlockContent],
    id: &str,
    edit: &mut impl FnMut(&Value, bool) -> Result<Value>,
) -> Result<Option<Vec<BlockContent>>> {
    let mut updated = None;
    for (index, block) in blocks.iter().enumerate() {
        let replacement = match block {
            BlockContent::Paragraph(paragraph) => {
                edit_paragraph(paragraph, &|value| value["paraId"] == id, edit)?
                    .map(|paragraph| BlockContent::Paragraph(Arc::new(paragraph)))
            }
            BlockContent::Table(table) => {
                let mut replacement = None;
                for (row_index, row) in table.rows.iter().enumerate() {
                    for (cell_index, cell) in row.cells.iter().enumerate() {
                        if let Some(content) = edit_blocks(&cell.content, id, edit)? {
                            let table = replacement.get_or_insert_with(|| (**table).clone());
                            table.rows[row_index].cells[cell_index].content = content;
                        }
                    }
                }
                replacement.map(|table| BlockContent::Table(Arc::new(table)))
            }
            BlockContent::BlockSdt(sdt) => edit_blocks(&sdt.content, id, edit)?.map(|content| {
                let mut sdt = (**sdt).clone();
                sdt.content = content;
                BlockContent::BlockSdt(Arc::new(sdt))
            }),
            BlockContent::RawXml(_) => None,
        };
        if let Some(replacement) = replacement {
            updated.get_or_insert_with(|| blocks.to_vec())[index] = replacement;
        }
    }
    Ok(updated)
}

fn edit_paragraph(
    paragraph: &Paragraph,
    matches: &impl Fn(&Value) -> bool,
    edit: &mut impl FnMut(&Value, bool) -> Result<Value>,
) -> Result<Option<Paragraph>> {
    let mut replacement = None;
    for (run_index, content) in paragraph.content.iter().enumerate() {
        if let ParagraphContent::Inline(InlineNode::Run(run)) = content {
            for (shape_index, content) in run.content.iter().enumerate() {
                if let RunContent::Shape { shape, .. } = content {
                    visit_box_paragraphs(
                        shape,
                        matches,
                        &mut Vec::new(),
                        &mut |shapes, path, value, locked| {
                            let value = edit(value, locked)?;
                            let paragraph = replacement.get_or_insert_with(|| paragraph.clone());
                            let ParagraphContent::Inline(InlineNode::Run(run)) =
                                &mut paragraph.content[run_index]
                            else {
                                unreachable!();
                            };
                            let RunContent::Shape { shape, .. } = &mut run.content[shape_index]
                            else {
                                unreachable!();
                            };
                            *box_paragraph_at(shape, shapes, path) = value;
                            Ok(())
                        },
                    )?;
                }
            }
        }
    }
    Ok(replacement)
}

fn box_paragraph_at<'a>(
    mut shape: &'a mut Shape,
    shapes: &[usize],
    path: &[ValueIndex<'_>],
) -> &'a mut Value {
    for &index in shapes {
        shape = &mut shape.children.as_mut().unwrap()[index];
    }
    let [ValueIndex::Array(index), rest @ ..] = path else {
        unreachable!();
    };
    let mut target = &mut shape.text_body.as_mut().unwrap().content[*index];
    for index in rest {
        target = match index {
            ValueIndex::Array(index) => &mut target[*index],
            ValueIndex::Object(key) => &mut target[*key],
        };
    }
    target
}

enum ValueIndex<'a> {
    Array(usize),
    Object(&'a str),
}

enum Visit<'a> {
    Enter(ValueIndex<'a>, &'a Value, bool),
    Leave,
}

fn visit_box_paragraphs<'a>(
    shape: &'a Shape,
    matches: &impl Fn(&Value) -> bool,
    shapes: &mut Vec<usize>,
    visit: &mut impl FnMut(&[usize], &[ValueIndex<'a>], &Value, bool) -> Result<()>,
) -> Result<()> {
    for (index, child) in shape.children.iter().flatten().enumerate() {
        shapes.push(index);
        visit_box_paragraphs(child, matches, shapes, visit)?;
        shapes.pop();
    }
    let Some(body) = &shape.text_body else {
        return Ok(());
    };
    let mut path = Vec::new();
    let mut pending: Vec<_> = body
        .content
        .iter()
        .enumerate()
        .map(|(index, value)| Visit::Enter(ValueIndex::Array(index), value, false))
        .collect();
    while let Some(next) = pending.pop() {
        let Visit::Enter(index, value, locked) = next else {
            path.pop();
            continue;
        };
        path.push(index);
        if value["type"] == "paragraph" && matches(value) {
            visit(shapes, &path, value, locked)?;
            path.pop();
            continue;
        }
        let locked = locked
            || matches!(
                value.pointer("/properties/lock").and_then(Value::as_str),
                Some("contentLocked" | "sdtContentLocked")
            );
        pending.push(Visit::Leave);
        match value {
            Value::Array(values) => pending.extend(
                values
                    .iter()
                    .enumerate()
                    .map(|(index, value)| Visit::Enter(ValueIndex::Array(index), value, locked)),
            ),
            Value::Object(values) => pending.extend(
                values
                    .iter()
                    .map(|(key, value)| Visit::Enter(ValueIndex::Object(key), value, locked)),
            ),
            _ => {}
        }
    }
    Ok(())
}
