use std::sync::Arc;

use docx_edit::{EditingDoc, Position, SegmentContent};
use docx_parse::shape::Shape;
use serde_json::Value;

use super::{
    BlockContent, Document, EditCtx, Error, InlineNode, Paragraph, ParagraphContent, Receipt,
    Result, RunContent, edit_plain_paragraph, utf16_len,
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
        let mut replacement = String::new();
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
            let (edited, normalized) =
                edit_plain_paragraph(&mut paragraph, id, text, client_id, context)?;
            let value = serde_json::to_value(paragraph).map_err(canonical)?;
            receipt = Some(edited);
            replacement = normalized;
            Ok(value)
        })?;
        let Some(body) = body else {
            return Ok(None);
        };
        if self.is_collaborative() {
            self.replace_text_box_in_session(id, replacement, client_id, context)?;
            return Ok(receipt);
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

pub(super) fn session_text_box_position(
    doc: &EditingDoc,
    id: &str,
    depth: usize,
) -> Result<Position> {
    let mut offset = 0;
    let mut found = None;
    for segment in doc.story_segments("body")? {
        match segment.content {
            SegmentContent::OtherEmbed { kind, payload } if kind == "shape" => {
                if let Some(json) = payload.get("shapeJson") {
                    let value = serde_json::to_value(json)
                        .map_err(|error| docx_parse::ParseError::Canonical(error.to_string()))?;
                    if let Some(json) = value.as_str() {
                        let shape = docx_parse::json::reparse_scanned_model(json, depth)?;
                        visit_box_paragraphs(&shape, id, &mut Vec::new(), &mut |_, _, _, _| {
                            if found.replace(Position::new("body", offset)).is_some() {
                                return Err(Error::AmbiguousParagraph(id.to_owned()));
                            }
                            Ok(())
                        })?;
                    }
                }
                offset += 1;
            }
            SegmentContent::Text(text) => offset += utf16_len(&text),
            _ => offset += 1,
        }
    }
    found.ok_or_else(|| Error::ParagraphNotFound(id.to_owned()))
}

fn edit_blocks(
    blocks: &[BlockContent],
    id: &str,
    edit: &mut impl FnMut(&Value, bool) -> Result<Value>,
) -> Result<Option<Vec<BlockContent>>> {
    let mut updated = None;
    for (index, block) in blocks.iter().enumerate() {
        let replacement = match block {
            BlockContent::Paragraph(paragraph) => edit_paragraph(paragraph, id, edit)?
                .map(|paragraph| BlockContent::Paragraph(Arc::new(paragraph))),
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
    id: &str,
    edit: &mut impl FnMut(&Value, bool) -> Result<Value>,
) -> Result<Option<Paragraph>> {
    let mut replacement = None;
    for (run_index, content) in paragraph.content.iter().enumerate() {
        if let ParagraphContent::Inline(InlineNode::Run(run)) = content {
            for (shape_index, content) in run.content.iter().enumerate() {
                if let RunContent::Shape { shape, .. } = content {
                    visit_box_paragraphs(
                        shape,
                        id,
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
    id: &str,
    shapes: &mut Vec<usize>,
    visit: &mut impl FnMut(&[usize], &[ValueIndex<'a>], &Value, bool) -> Result<()>,
) -> Result<()> {
    for (index, child) in shape.children.iter().flatten().enumerate() {
        shapes.push(index);
        visit_box_paragraphs(child, id, shapes, visit)?;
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
        if value["type"] == "paragraph" && value["paraId"] == id {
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
