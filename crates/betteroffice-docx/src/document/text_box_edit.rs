use docx_parse::shape::Shape;
use serde_json::Value;

use super::{
    BlockContent, Document, EditCtx, Error, InlineNode, Paragraph, ParagraphContent, Receipt,
    Result, RunContent, edit_plain_paragraph, visit_paragraphs_mut,
};

impl Document {
    pub(super) fn has_text_box_paragraph(&self, id: &str) -> bool {
        let mut body = self.model.body.content.clone();
        let mut found = false;
        visit_shapes(&mut body, &mut |shape| {
            visit_box_paragraphs(shape, id, &mut |_, _| found = true);
        });
        found
    }

    pub(super) fn replace_text_box_paragraph(
        &mut self,
        id: &str,
        text: &str,
        client_id: u64,
        context: &EditCtx,
    ) -> Result<Receipt> {
        let mut body = self.model.body.content.clone();
        let mut receipt = None;
        let mut error = None;
        visit_shapes(&mut body, &mut |shape| {
            visit_box_paragraphs(shape, id, &mut |value, locked| {
                if error.is_some() {
                    return;
                }
                if receipt.is_some() {
                    error = Some(Error::AmbiguousParagraph(id.to_owned()));
                    return;
                }
                if locked {
                    error = Some(Error::UnsupportedParagraphEdit(id.to_owned()));
                    return;
                }
                let edited = (|| {
                    let mut paragraph: Paragraph = serde_json::from_value(value.clone())
                        .map_err(|error| docx_parse::ParseError::Canonical(error.to_string()))?;
                    let (receipt, _) =
                        edit_plain_paragraph(&mut paragraph, id, text, client_id, context)?;
                    *value = serde_json::to_value(paragraph)
                        .map_err(|error| docx_parse::ParseError::Canonical(error.to_string()))?;
                    Ok(receipt)
                })();
                match edited {
                    Ok(result) => receipt = Some(result),
                    Err(result) => error = Some(result),
                }
            });
        });
        if let Some(error) = error {
            return Err(error);
        }
        let receipt = receipt.ok_or_else(|| Error::ParagraphNotFound(id.to_owned()))?;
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

fn visit_shapes(content: &mut [BlockContent], visit: &mut impl FnMut(&mut Shape)) {
    visit_paragraphs_mut(content, &mut |paragraph| {
        for content in &mut std::sync::Arc::make_mut(paragraph).content {
            if let ParagraphContent::Inline(InlineNode::Run(run)) = content {
                for content in &mut run.content {
                    if let RunContent::Shape { shape, .. } = content {
                        visit(shape);
                    }
                }
            }
        }
    });
}

fn visit_box_paragraphs(shape: &mut Shape, id: &str, visit: &mut impl FnMut(&mut Value, bool)) {
    for child in shape.children.iter_mut().flatten() {
        visit_box_paragraphs(child, id, visit);
    }
    let Some(body) = &mut shape.text_body else {
        return;
    };
    let mut pending: Vec<_> = body
        .content
        .iter_mut()
        .map(|value| (value, false))
        .collect();
    while let Some((value, locked)) = pending.pop() {
        if value["type"] == "paragraph" && value["paraId"] == id {
            visit(value, locked);
            continue;
        }
        let locked = locked
            || matches!(
                value.pointer("/properties/lock").and_then(Value::as_str),
                Some("contentLocked" | "sdtContentLocked")
            );
        match value {
            Value::Array(values) => pending.extend(values.iter_mut().map(|value| (value, locked))),
            Value::Object(values) => {
                pending.extend(values.values_mut().map(|value| (value, locked)))
            }
            _ => {}
        }
    }
}
