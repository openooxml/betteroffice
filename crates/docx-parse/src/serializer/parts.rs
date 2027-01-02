//! WordprocessingML story-part serializers with stable byte ordering.

use serde::{Deserialize, Serialize};

use crate::block::BlockContent;
use crate::comments::Comment;
use crate::document::DocumentBody;
use crate::header_footer::HeaderFooter;
use crate::inline::{InlineNode, Run, RunContent};
use crate::notes::Note;
use crate::paragraph::{Paragraph, ParagraphContent};
use crate::paragraph_identity::{parse_paragraph_id, tags};
use crate::vml::Watermark;
use crate::xml::ParseError;

use super::context::SerializerContext;
use super::paragraph::is_safe_attribute_name;
use super::raw::{validate_raw_subtree, validate_replayed_fragment};
use super::sdt::serialize_block_content;
use super::section::serialize_section_properties;
use super::splice::{required_prefixes, root_binds, root_tag, root_with_prefixes};
use super::watermark::with_watermark;
use super::xml_writer::{escape_xml, js_number};

const XML_DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

pub(crate) const DOCUMENT_NAMESPACES: &str = concat!(
    "xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" ",
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" ",
    "xmlns:o=\"urn:schemas-microsoft-com:office:office\" ",
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
    "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" ",
    "xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
    "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" ",
    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" ",
    "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" ",
    "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" ",
    "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" ",
    "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" ",
    "xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\" ",
    "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" ",
    "xmlns:w16=\"http://schemas.microsoft.com/office/word/2018/wordml\" ",
    "xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" ",
    "xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" ",
    "xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" ",
    "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" ",
    "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\""
);

pub(crate) const HEADER_FOOTER_NAMESPACES: &str = concat!(
    "xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" ",
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" ",
    "xmlns:o=\"urn:schemas-microsoft-com:office:office\" ",
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
    "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" ",
    "xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
    "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" ",
    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" ",
    "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" ",
    "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" ",
    "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" ",
    "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" ",
    "xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\" ",
    "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" ",
    "xmlns:w16=\"http://schemas.microsoft.com/office/word/2018/wordml\" ",
    "xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" ",
    "xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" ",
    "xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" ",
    "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" ",
    "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\""
);

const FULL_NAMESPACES: &str = concat!(
    "xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" ",
    "xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" ",
    "xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" ",
    "xmlns:cx2=\"http://schemas.microsoft.com/office/drawing/2015/10/21/chartex\" ",
    "xmlns:cx3=\"http://schemas.microsoft.com/office/drawing/2016/5/9/chartex\" ",
    "xmlns:cx4=\"http://schemas.microsoft.com/office/drawing/2016/5/10/chartex\" ",
    "xmlns:cx5=\"http://schemas.microsoft.com/office/drawing/2016/5/11/chartex\" ",
    "xmlns:cx6=\"http://schemas.microsoft.com/office/drawing/2016/5/12/chartex\" ",
    "xmlns:cx7=\"http://schemas.microsoft.com/office/drawing/2016/5/13/chartex\" ",
    "xmlns:cx8=\"http://schemas.microsoft.com/office/drawing/2016/5/14/chartex\" ",
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" ",
    "xmlns:aink=\"http://schemas.microsoft.com/office/drawing/2016/ink\" ",
    "xmlns:am3d=\"http://schemas.microsoft.com/office/drawing/2017/model3d\" ",
    "xmlns:o=\"urn:schemas-microsoft-com:office:office\" ",
    "xmlns:oel=\"http://schemas.microsoft.com/office/2019/extlst\" ",
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
    "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" ",
    "xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
    "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" ",
    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" ",
    "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" ",
    "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" ",
    "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" ",
    "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" ",
    "xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" ",
    "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" ",
    "xmlns:w16=\"http://schemas.microsoft.com/office/word/2018/wordml\" ",
    "xmlns:w16du=\"http://schemas.microsoft.com/office/word/2023/wordml/word16du\" ",
    "xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" ",
    "xmlns:w16sdtfl=\"http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock\" ",
    "xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\" ",
    "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" ",
    "xmlns:wpi=\"http://schemas.microsoft.com/office/word/2010/wordprocessingInk\" ",
    "xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" ",
    "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\""
);

/// Prefixes both story-root boilerplates declare; an authored declaration for
/// any other prefix must survive as a custom binding or replayed raw markup
/// under it stops resolving.
const STORY_ROOT_PREFIXES: [&str; 20] = [
    "wpc", "mc", "o", "r", "m", "v", "wp14", "wp", "w10", "w", "w14", "w15", "w16se", "w16cid",
    "w16", "w16cex", "w16sdtdh", "wne", "wpg", "wps",
];

/// True when the document, header, and footer writers declare this prefix.
pub(crate) fn is_story_root_prefix(prefix: &str) -> bool {
    prefix == "xml" || STORY_ROOT_PREFIXES.contains(&prefix)
}

pub(crate) fn note_root_declares(name: &str, namespace: &str) -> bool {
    FULL_NAMESPACES.split_whitespace().any(|binding| {
        binding
            .split_once("=\"")
            .is_some_and(|(key, value)| key == name && value.strip_suffix('"') == Some(namespace))
    })
}

const MC_IGNORABLE: &str =
    "mc:Ignorable=\"w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14\"";

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct CommentParaInfo {
    pub comment_id: f64,
    pub last_para_id: String,
    pub durable_id: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub parent_id: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub done: Option<bool>,
}

/// Root bindings and attributes outside the standard boilerplate.
fn custom_bindings_attributes(bindings: &[crate::paragraph::RawAttribute]) -> String {
    let mut custom = String::new();
    for binding in bindings {
        if binding.name != "mc:Ignorable" && is_safe_attribute_name(&binding.name) {
            custom.push(' ');
            custom.push_str(&binding.name);
            custom.push_str("=\"");
            custom.push_str(&escape_xml(&binding.value));
            custom.push('"');
        }
    }
    custom
}

fn story_ignorable(bindings: &[crate::paragraph::RawAttribute]) -> String {
    let mut prefixes = vec![
        "w14", "w15", "w16se", "w16cid", "w16", "w16cex", "w16sdtdh", "wp14",
    ];
    for attribute in bindings
        .iter()
        .filter(|attribute| attribute.name == "mc:Ignorable")
    {
        for prefix in attribute.value.split_whitespace() {
            if !prefixes.contains(&prefix)
                && (is_story_root_prefix(prefix)
                    || bindings
                        .iter()
                        .any(|binding| binding.name.strip_prefix("xmlns:") == Some(prefix)))
            {
                prefixes.push(prefix);
            }
        }
    }
    format!(" mc:Ignorable=\"{}\"", escape_xml(&prefixes.join(" ")))
}

pub fn serialize_document_body(
    body: &DocumentBody,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let mut output = String::new();
    for block in &body.content {
        output.push_str(&serialize_block_content(block, context)?);
    }
    if let Some(properties) = body.final_section_properties.as_ref() {
        output.push_str(&serialize_section_properties(Some(properties)));
    }
    Ok(output)
}

/// The root tag of a main part, declaring every prefix its paragraphs may be written with.
pub(super) fn document_root(body: &DocumentBody) -> String {
    let custom = custom_bindings_attributes(&body.custom_root_bindings);
    let ignorable = story_ignorable(&body.custom_root_bindings);
    format!("<w:document {DOCUMENT_NAMESPACES}{custom}{ignorable}>")
}

pub fn serialize_document_part(
    body: &DocumentBody,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let body_xml = serialize_document_body(body, context)?;
    let root = document_root(body);
    let body_xml = format!("<w:body>{body_xml}</w:body>");
    let canonical = || format!("{XML_DECLARATION}{root}{body_xml}</w:document>");
    let Some(source) = context.document_root() else {
        return Ok(canonical());
    };
    let Some(prefixes) = required_prefixes(&body_xml) else {
        return Ok(canonical());
    };
    let mut checked = prefixes.clone();
    if prefixes.contains("w14") {
        checked.insert("mc");
    }
    if root_binds(source, &root, &checked, true) != Some(true) {
        return Ok(canonical());
    }
    let Some(rooted) = root_with_prefixes(source, &root, &prefixes) else {
        return Ok(canonical());
    };
    let Some(tag) = root_tag(&rooted) else {
        return Ok(canonical());
    };
    let opened = if tag.empty {
        format!("{}>", &rooted[..tag.range.end - 2])
    } else {
        rooted.to_string()
    };
    Ok(format!("{opened}{body_xml}</{}>", tag.name))
}

pub fn serialize_header_footer_part(
    story: &HeaderFooter,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    serialize_header_footer_over(story, None, context)
}

/// As [`serialize_header_footer_part`], for a header that `had` this text watermark.
pub(super) fn serialize_header_footer_over(
    story: &HeaderFooter,
    had: Option<&Watermark>,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let mut content = String::new();
    for block in &story.content {
        content.push_str(&serialize_block_content(block, context)?);
    }
    if story.watermark.is_some() || had.is_some() {
        let part = |content: &str| header_footer_part(story, content);
        content = with_watermark(story.watermark.as_ref(), had, content, part);
    }
    if content.is_empty() {
        content.push_str("<w:p><w:pPr/></w:p>");
    }
    Ok(header_footer_part(story, &content))
}

fn header_footer_part(story: &HeaderFooter, content: &str) -> String {
    let root = if story.story_type == "header" {
        "w:hdr"
    } else {
        "w:ftr"
    };
    let custom = custom_bindings_attributes(&story.custom_root_bindings);
    let ignorable = if story
        .custom_root_bindings
        .iter()
        .any(|attribute| attribute.name == "mc:Ignorable")
    {
        story_ignorable(&story.custom_root_bindings)
    } else {
        String::new()
    };
    format!(
        "{XML_DECLARATION}\n<{root} {HEADER_FOOTER_NAMESPACES}{custom}{ignorable}>{content}</{root}>"
    )
}

pub fn serialize_footnotes_part(
    notes: &[Note],
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    serialize_notes_part(notes, "footnote", "footnotes", context)
}

pub fn serialize_endnotes_part(
    notes: &[Note],
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    serialize_notes_part(notes, "endnote", "endnotes", context)
}

fn serialize_notes_part(
    notes: &[Note],
    element_name: &'static str,
    root_name: &'static str,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let mut content = String::new();
    for note in notes {
        if let Some(xml) = note.verbatim_xml.as_deref() {
            validate_raw_subtree(xml, "w", element_name)?;
            content.push_str(xml);
            continue;
        }

        content.push_str("<w:");
        content.push_str(element_name);
        if note.note_type != "normal" {
            content.push_str(" w:type=\"");
            content.push_str(&escape_xml(&note.note_type));
            content.push('"');
        }
        content.push_str(" w:id=\"");
        content.push_str(&js_number(note.id));
        content.push('"');
        content.push_str(&custom_bindings_attributes(&note.custom_root_bindings));
        if note
            .custom_root_bindings
            .iter()
            .any(|attribute| attribute.name == "mc:Ignorable")
        {
            content.push_str(&story_ignorable(&note.custom_root_bindings));
        }
        content.push('>');
        for block in &note.content {
            content.push_str(&serialize_block_content(block, context)?);
        }
        content.push_str("</w:");
        content.push_str(element_name);
        content.push('>');
    }

    Ok(format!(
        "{XML_DECLARATION}<w:{root_name} {FULL_NAMESPACES} {MC_IGNORABLE}>{content}</w:{root_name}>"
    ))
}

/// Writes the comments part, dropping comment bookmarks it cannot write; [`try_serialize_comments_part`] reports them instead.
pub fn serialize_comments_part(comments: &[Comment], context: &mut SerializerContext) -> String {
    serialize_comments_with_info(comments, context).0
}

/// Writes the comments part, dropping comment bookmarks it cannot write; [`try_serialize_comments_with_info`] reports them instead.
pub fn serialize_comments_with_info(
    comments: &[Comment],
    context: &mut SerializerContext,
) -> (String, Vec<CommentParaInfo>) {
    let mut attempt = context.clone();
    if let Ok(written) = try_serialize_comments_with_info(comments, &mut attempt) {
        *context = attempt;
        return written;
    }
    let stripped: Vec<Comment> = comments
        .iter()
        .map(|comment| {
            let mut comment = comment.clone();
            strip_bookmark_blocks(&mut comment.block_content);
            comment
        })
        .collect();
    try_serialize_comments_with_info(&stripped, context).unwrap_or_default()
}

fn strip_bookmark_blocks(blocks: &mut Vec<BlockContent>) {
    blocks.retain(|block| !crate::block::is_bookmark_block(block));
    for block in blocks {
        match block {
            BlockContent::BlockSdt(control) => {
                strip_bookmark_blocks(&mut std::sync::Arc::make_mut(control).content);
            }
            BlockContent::Table(table) => {
                let table = std::sync::Arc::make_mut(table);
                table.trailing_bookmarks = None;
                for row in &mut table.rows {
                    row.leading_bookmarks = None;
                    row.trailing_bookmarks = None;
                    for cell in &mut row.cells {
                        cell.leading_bookmarks = None;
                        strip_bookmark_blocks(&mut cell.content);
                    }
                }
            }
            _ => {}
        }
    }
}

/// Writes the comments part, or reports a comment bookmark it cannot write.
pub fn try_serialize_comments_part(
    comments: &[Comment],
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    Ok(try_serialize_comments_with_info(comments, context)?.0)
}

/// Writes the comments part and its paragraph records, or reports a comment bookmark it cannot write.
pub fn try_serialize_comments_with_info(
    comments: &[Comment],
    context: &mut SerializerContext,
) -> Result<(String, Vec<CommentParaInfo>), ParseError> {
    if comments.iter().any(has_nested_bookmarks) {
        return Err(nested_comment_bookmarks());
    }
    serialize_comments_projection(comments, context)
}

/// Whether a comment holds bookmark boundaries inside a table or block control, which the comment writer cannot emit.
pub(crate) fn has_nested_bookmarks(comment: &Comment) -> bool {
    comment.block_content.iter().any(|block| {
        matches!(block, BlockContent::BlockSdt(_) | BlockContent::Table(_))
            && crate::block::contains_bookmark_block(block)
    })
}

pub(crate) fn nested_comment_bookmarks() -> ParseError {
    ParseError::Canonical("comment bookmarks in nested blocks cannot be serialized".to_owned())
}

/// The comments part as the writer emits it, without nested blocks; callers that write it check [`has_nested_bookmarks`].
pub(crate) fn serialize_comments_projection(
    comments: &[Comment],
    context: &mut SerializerContext,
) -> Result<(String, Vec<CommentParaInfo>), ParseError> {
    if comments.is_empty() {
        return Ok((String::new(), Vec::new()));
    }

    let mut top_level = Vec::new();
    let mut replies = Vec::new();
    for comment in comments {
        if comment.parent_id.is_none() {
            top_level.push(comment);
        } else {
            replies.push(comment);
        }
    }

    let mut para_infos = Vec::with_capacity(comments.len());
    let mut durable_ids: std::collections::HashSet<_> = comments
        .iter()
        .filter_map(|comment| comment.durable_id.as_ref())
        .map(|id| id.to_ascii_uppercase())
        .collect();
    let mut content = String::new();
    for comment in top_level.into_iter().chain(replies) {
        content.push_str(&serialize_comment(
            comment,
            &mut para_infos,
            &mut durable_ids,
            context,
        )?);
    }

    Ok((
        format!(
            "{XML_DECLARATION}<w:comments {FULL_NAMESPACES} {MC_IGNORABLE}>{content}</w:comments>"
        ),
        para_infos,
    ))
}

pub fn serialize_comments_extended_part(para_infos: &[CommentParaInfo]) -> String {
    if para_infos.is_empty() {
        return String::new();
    }
    let mut content = String::new();
    for info in para_infos {
        content.push_str("<w15:commentEx w15:paraId=\"");
        content.push_str(&info.last_para_id);
        content.push_str("\" w15:done=\"");
        content.push(if info.done == Some(true) { '1' } else { '0' });
        content.push('"');
        if let Some(parent_id) = info.parent_id
            && let Some(parent) = para_infos
                .iter()
                .rev()
                .find(|candidate| same_number(candidate.comment_id, parent_id))
        {
            content.push_str(" w15:paraIdParent=\"");
            content.push_str(&parent.last_para_id);
            content.push('"');
        }
        content.push_str(" />");
    }
    format!(
        "{XML_DECLARATION}<w15:commentsEx {FULL_NAMESPACES} {MC_IGNORABLE}>{content}</w15:commentsEx>"
    )
}

pub fn serialize_comments_ids_part(para_infos: &[CommentParaInfo]) -> String {
    if para_infos.is_empty() {
        return String::new();
    }
    let mut content = String::new();
    for info in para_infos {
        content.push_str("<w16cid:commentId w16cid:paraId=\"");
        content.push_str(&info.last_para_id);
        content.push_str("\" w16cid:durableId=\"");
        content.push_str(&info.durable_id);
        content.push_str("\" />");
    }
    format!(
        "{XML_DECLARATION}<w16cid:commentsIds {FULL_NAMESPACES} {MC_IGNORABLE}>{content}</w16cid:commentsIds>"
    )
}

pub fn serialize_comments_extensible_part(
    para_infos: &[CommentParaInfo],
    comments: &[Comment],
) -> String {
    if para_infos.is_empty() {
        return String::new();
    }
    let mut content = String::new();
    for info in para_infos {
        let Some(comment) = comments
            .iter()
            .rev()
            .find(|comment| same_number(comment.id, info.comment_id))
        else {
            continue;
        };
        let Some(date) = comment.date.as_deref().filter(|date| !date.is_empty()) else {
            continue;
        };
        let mut date_utc = date.to_owned();
        if !date_utc.ends_with('Z') {
            date_utc.push('Z');
        }
        strip_milliseconds(&mut date_utc);
        content.push_str("<w16cex:commentExtensible w16cex:durableId=\"");
        content.push_str(&info.durable_id);
        content.push_str("\" w16cex:dateUtc=\"");
        content.push_str(&escape_xml(&date_utc));
        content.push_str("\"/>");
    }
    format!(
        "{XML_DECLARATION}<w16cex:commentsExtensible {FULL_NAMESPACES} {MC_IGNORABLE}>{content}</w16cex:commentsExtensible>"
    )
}

fn serialize_comment(
    comment: &Comment,
    para_infos: &mut Vec<CommentParaInfo>,
    durable_ids: &mut std::collections::HashSet<String>,
    context: &mut SerializerContext,
) -> Result<String, ParseError> {
    let valid = |id: Option<&str>| {
        id.filter(|id| parse_paragraph_id(id).is_some())
            .map(str::to_owned)
    };
    // The companion parts key a comment by its last paragraph's ID; one
    // allocated from the comment ID reaches a fixed point across saves.
    let comment_para_id = valid(comment.content.last().and_then(|p| p.para_id.as_deref()))
        .or_else(|| valid(comment.para_id.as_deref()))
        .unwrap_or_else(|| {
            context.allocate_paragraph_id(&format!("comment:{}", js_number(comment.id)))
        });
    let mut output = String::new();
    output.push_str("<w:comment w:id=\"");
    output.push_str(&js_number(comment.id));
    output.push('"');
    if !comment.author.is_empty() {
        output.push_str(" w:author=\"");
        output.push_str(&escape_xml(&comment.author));
        output.push('"');
    }
    output.push_str(" w:initials=\"");
    output.push_str(&escape_xml(
        comment
            .initials
            .as_deref()
            .filter(|initials| !initials.is_empty())
            .unwrap_or_default(),
    ));
    output.push('"');
    if let Some(date) = comment.date.as_deref().filter(|date| !date.is_empty()) {
        let mut clean_date = date.to_owned();
        strip_milliseconds(&mut clean_date);
        output.push_str(" w:date=\"");
        output.push_str(&escape_xml(&clean_date));
        output.push('"');
    }
    output.push('>');

    if comment.content.is_empty() {
        output.push_str("<w:p w14:paraId=\"");
        output.push_str(&comment_para_id);
        output.push_str("\"><w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:annotationRef/></w:r></w:p>");
    }
    let last = comment.content.len().saturating_sub(1);
    let mut paragraphs = Vec::new();
    for (index, paragraph) in comment.content.iter().enumerate() {
        let para_id = if index == last {
            Some(comment_para_id.clone())
        } else {
            valid(paragraph.para_id.as_deref())
        };
        paragraphs.push(serialize_comment_paragraph(
            paragraph,
            para_id.as_deref(),
            index == 0,
        ));
    }
    let bookmarks = comment_bookmarks(comment, &paragraphs)?;
    for (index, paragraph) in paragraphs.iter().enumerate() {
        for xml in &bookmarks[index] {
            output.push_str(xml);
        }
        output.push_str(paragraph);
    }
    for xml in &bookmarks[paragraphs.len()] {
        output.push_str(xml);
    }
    output.push_str("</w:comment>");
    para_infos.push(CommentParaInfo {
        comment_id: comment.id,
        last_para_id: comment_para_id,
        durable_id: comment.durable_id.clone().unwrap_or_else(|| {
            loop {
                let id = context.allocate_hex_id();
                if durable_ids.insert(id.to_ascii_uppercase()) {
                    break id;
                }
            }
        }),
        parent_id: comment.parent_id,
        done: comment.done,
    });
    Ok(output)
}

fn comment_bookmarks<'a>(
    comment: &'a Comment,
    paragraphs: &[String],
) -> Result<Vec<Vec<&'a str>>, ParseError> {
    use std::collections::HashMap;

    let mut restored = vec![Vec::new(); paragraphs.len() + 1];
    if !comment
        .block_content
        .iter()
        .any(crate::block::is_bookmark_block)
    {
        return Ok(restored);
    }
    let marker = |xml: &str| {
        let parsed = tags(xml)?;
        let tag = parsed.first()?;
        let start = match tag.name {
            "w:bookmarkStart" => true,
            "w:bookmarkEnd" => false,
            _ => return None,
        };
        let id = super::splice::bookmark_id(xml)
            .map(|id| id.parse::<i64>().map_or(id.clone(), |id| id.to_string()));
        Some((id, start))
    };
    let key = |paragraph: &Paragraph, index: usize| {
        paragraph
            .para_id
            .as_ref()
            .filter(|_| paragraph.repeated_para_id != Some(true))
            .map(|id| format!("P{}", id.to_ascii_uppercase()))
            .unwrap_or_else(|| {
                paragraph
                    .source_ordinal
                    .map_or_else(|| format!("I{index}"), |ordinal| format!("O{ordinal}"))
            })
    };
    let live: HashMap<_, _> = comment
        .content
        .iter()
        .enumerate()
        .map(|(index, paragraph)| (key(paragraph, index), index))
        .collect();
    let mut present = HashMap::new();
    for (index, xml) in paragraphs.iter().enumerate() {
        for tag in tags(xml)
            .ok_or_else(|| ParseError::Canonical("invalid comment paragraph".to_owned()))?
        {
            if !tag.end
                && let Some((Some(id), start)) = marker(&xml[tag.range])
            {
                present.entry((id, start)).or_insert(index * 2 + 1);
            }
        }
    }
    let mut paragraph = 0;
    let anchors: Vec<_> = comment
        .block_content
        .iter()
        .map(|block| {
            if let BlockContent::Paragraph(block) = block {
                let position = live.get(&key(block, paragraph)).copied();
                paragraph += 1;
                position
            } else {
                None
            }
        })
        .collect();
    let mut next_anchor = vec![None; anchors.len()];
    let mut next = None;
    for (index, anchor) in anchors.iter().enumerate().rev() {
        next_anchor[index] = next;
        next = (*anchor).or(next);
    }
    let mut previous_anchor = vec![None; anchors.len()];
    let mut previous = None;
    for (index, anchor) in anchors.iter().enumerate() {
        previous_anchor[index] = previous;
        previous = (*anchor).or(previous);
    }
    let mut boundaries = Vec::new();
    let mut pairs: HashMap<String, [Option<usize>; 2]> = HashMap::new();
    for (index, block) in comment.block_content.iter().enumerate() {
        let BlockContent::RawXml(raw) = block else {
            continue;
        };
        if !crate::block::is_bookmark_block(block) {
            continue;
        }
        validate_replayed_fragment(&raw.xml)?;
        let (id, start) = marker(&raw.xml)
            .ok_or_else(|| ParseError::Canonical("invalid block bookmark".to_owned()))?;
        let id = id.unwrap_or_else(|| format!("\0{index}"));
        let pair = pairs.entry(id.clone()).or_default();
        let kind = usize::from(!start);
        if pair[kind].is_some() {
            return Err(ParseError::Canonical(format!(
                "duplicate block bookmark boundary for id {id}"
            )));
        }
        let mut position = next_anchor[index]
            .unwrap_or_else(|| previous_anchor[index].map_or(0, |position| position + 1));
        if let Some(counterpart) = present.get(&(id.clone(), !start)) {
            position = if start {
                position.min(counterpart / 2)
            } else {
                position.max(counterpart.div_ceil(2))
            };
        }
        pair[kind] = Some(boundaries.len());
        boundaries.push((
            raw.xml.as_str(),
            position,
            present.get(&(id, start)).copied(),
        ));
    }
    for pair in pairs.values() {
        let [Some(start), Some(end)] = *pair else {
            continue;
        };
        if boundaries[start].2.is_none()
            && boundaries[end].2.is_none()
            && boundaries[start].1 > boundaries[end].1
        {
            boundaries[end].1 = boundaries[start].1;
        }
    }
    for (xml, position, present) in boundaries {
        if present.is_none() {
            restored[position.min(paragraphs.len())].push(xml);
        }
    }
    Ok(restored)
}

fn serialize_comment_paragraph(
    paragraph: &Paragraph,
    para_id: Option<&str>,
    annotation_ref: bool,
) -> String {
    let mut output = String::from("<w:p");
    if let Some(para_id) = para_id {
        output.push_str(" w14:paraId=\"");
        output.push_str(para_id);
        output.push('"');
    }
    output.push('>');
    if annotation_ref {
        output.push_str(
            "<w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:annotationRef/></w:r>",
        );
    }
    // Re-emitting the authored reference run would add an empty run.
    for item in &paragraph.content {
        match item {
            ParagraphContent::Inline(InlineNode::Run(run)) if comment_run_has_content(run) => {
                output.push_str(&serialize_comment_run(run));
            }
            ParagraphContent::Inline(InlineNode::BookmarkStart(bookmark)) => {
                output.push_str(&super::paragraph::serialize_bookmark_start(bookmark));
            }
            ParagraphContent::Inline(InlineNode::BookmarkEnd(bookmark)) => {
                output.push_str(&super::paragraph::serialize_bookmark_end(bookmark));
            }
            _ => {}
        }
    }
    output.push_str("</w:p>");
    output
}

fn comment_run_has_content(run: &Run) -> bool {
    run.content
        .iter()
        .any(|content| matches!(content, RunContent::Text { .. } | RunContent::Break { .. }))
}

fn serialize_comment_run(run: &Run) -> String {
    let mut output = String::from("<w:r>");
    let bold = run
        .formatting
        .as_ref()
        .and_then(|formatting| formatting.bold)
        == Some(true);
    let italic = run
        .formatting
        .as_ref()
        .and_then(|formatting| formatting.italic)
        == Some(true);
    if bold || italic {
        output.push_str("<w:rPr>");
        if bold {
            output.push_str("<w:b/>");
        }
        if italic {
            output.push_str("<w:i/>");
        }
        output.push_str("</w:rPr>");
    }
    for content in &run.content {
        match content {
            RunContent::Text { text, .. } => {
                output.push_str("<w:t");
                if comment_text_needs_preserve(text) {
                    output.push_str(" xml:space=\"preserve\"");
                }
                output.push('>');
                output.push_str(&escape_xml(text));
                output.push_str("</w:t>");
            }
            RunContent::Break { .. } => output.push_str("<w:br/>"),
            _ => {}
        }
    }
    output.push_str("</w:r>");
    output
}

fn comment_text_needs_preserve(text: &str) -> bool {
    text.contains("  ")
        || text
            .chars()
            .next()
            .is_some_and(is_ecmascript_trim_character)
        || text
            .chars()
            .next_back()
            .is_some_and(is_ecmascript_trim_character)
}

fn is_ecmascript_trim_character(character: char) -> bool {
    matches!(
        character,
        '\u{0009}'
            | '\u{000A}'
            | '\u{000B}'
            | '\u{000C}'
            | '\u{000D}'
            | '\u{0020}'
            | '\u{00A0}'
            | '\u{1680}'
            | '\u{2000}'
            ..='\u{200A}'
                | '\u{2028}'
                | '\u{2029}'
                | '\u{202F}'
                | '\u{205F}'
                | '\u{3000}'
                | '\u{FEFF}'
    )
}

fn strip_milliseconds(date: &mut String) {
    let bytes = date.as_bytes();
    if bytes.len() >= 5
        && bytes[bytes.len() - 5] == b'.'
        && bytes[bytes.len() - 4..bytes.len() - 1]
            .iter()
            .all(u8::is_ascii_digit)
        && bytes[bytes.len() - 1] == b'Z'
    {
        date.replace_range(date.len() - 5.., "Z");
    }
}

fn same_number(left: f64, right: f64) -> bool {
    left == right || (left.is_nan() && right.is_nan())
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use crate::block::BlockContent;
    use crate::comments::Comment;
    use crate::formatting::TextFormatting;
    use crate::inline::{InlineNode, Run, RunContent, RunType};
    use crate::notes::Note;
    use crate::paragraph::{Paragraph, ParagraphContent};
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
    fn a_comment_reuses_its_parsed_identities_instead_of_minting() {
        let comment = Comment {
            id: 0.0,
            author: "Reviewer".to_owned(),
            initials: None,
            date: None,
            content: Vec::new(),
            parent_id: None,
            done: None,
            status: "active".to_owned(),
            author_id: None,
            durable_id: Some("2ECC71AA".to_owned()),
            para_id: Some("1CB626C9".to_owned()),
            date_utc: None,
            palette_index: 0.0,
            block_content: Vec::new(),
        };
        let (xml, infos) = try_serialize_comments_with_info(&[comment], &mut context()).unwrap();
        assert!(xml.contains(r#"w14:paraId="1CB626C9""#));
        assert_eq!(infos[0].last_para_id, "1CB626C9");
        assert_eq!(infos[0].durable_id, "2ECC71AA");
    }

    fn paragraph(text: &str) -> BlockContent {
        BlockContent::Paragraph(Arc::new(Paragraph {
            node_type: "paragraph".to_owned(),
            para_id: None,
            repeated_para_id: None,
            para_id_attribute: None,
            source_ordinal: None,
            field_origins: None,
            text_id: None,
            extra_attributes: Vec::new(),
            formatting: None,
            property_changes: None,
            p_pr_ins: None,
            p_pr_del: None,
            content: vec![ParagraphContent::Inline(InlineNode::Run(Run {
                node_type: RunType::Run,
                formatting: None,
                property_changes: None,
                content: vec![RunContent::Text {
                    text: text.to_owned(),
                    preserve_space: None,
                }],
                direction_scopes: Vec::new(),
            }))],
            list_rendering: None,
            rendered_page_break_before: None,
            section_properties: None,
        }))
    }

    fn comment(id: f64, parent_id: Option<f64>, text: &str) -> Comment {
        let BlockContent::Paragraph(mut paragraph) = paragraph(text) else {
            unreachable!()
        };
        if let ParagraphContent::Inline(InlineNode::Run(run)) =
            &mut Arc::make_mut(&mut paragraph).content[0]
        {
            run.formatting = Some(TextFormatting {
                bold: Some(true),
                italic: Some(true),
                ..TextFormatting::default()
            });
        }
        Comment {
            id,
            author: "Alice <&>".to_owned(),
            initials: None,
            date: Some("2024-01-01T12:30:45.123Z".to_owned()),
            content: vec![paragraph.as_ref().clone()],
            parent_id,
            done: Some(parent_id.is_none()),
            status: "active".to_owned(),
            author_id: None,
            durable_id: None,
            para_id: None,
            date_utc: None,
            palette_index: 0.0,
            block_content: vec![BlockContent::Paragraph(paragraph)],
        }
    }

    #[test]
    fn the_story_root_prefix_set_matches_both_boilerplates() {
        fn declared(boilerplate: &str) -> Vec<&str> {
            let mut prefixes: Vec<&str> = boilerplate
                .split("xmlns:")
                .skip(1)
                .filter_map(|entry| entry.split('=').next())
                .collect();
            prefixes.sort_unstable();
            prefixes
        }
        let mut pinned = STORY_ROOT_PREFIXES.to_vec();
        pinned.sort_unstable();
        assert_eq!(declared(DOCUMENT_NAMESPACES), pinned);
        assert_eq!(declared(HEADER_FOOTER_NAMESPACES), pinned);
    }

    #[test]
    fn document_part_pins_namespace_order_and_has_no_declaration_newline() {
        let xml = serialize_document_part(
            &DocumentBody {
                content: vec![paragraph("safe <&>")],
                ..DocumentBody::default()
            },
            &mut context(),
        )
        .unwrap();
        assert!(xml.starts_with(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:wpc="
        ));
        assert!(xml.contains("<w:t>safe &lt;&amp;&gt;</w:t>"));
        assert!(xml.ends_with("</w:body></w:document>"));
    }

    #[test]
    fn empty_header_has_declaration_newline_and_required_paragraph() {
        let xml = serialize_header_footer_part(
            &HeaderFooter {
                story_type: "header".to_owned(),
                hdr_ftr_type: "default".to_owned(),
                content: Vec::new(),
                watermark: None,
                watermark_box: None,
                custom_root_bindings: Vec::new(),
            },
            &mut context(),
        )
        .unwrap();
        assert!(xml.contains("standalone=\"yes\"?>\n<w:hdr xmlns:wpc="));
        assert!(xml.ends_with("<w:p><w:pPr/></w:p></w:hdr>"));
    }

    #[test]
    fn note_parts_pin_attribute_order_and_share_full_block_serialization() {
        let xml = serialize_footnotes_part(
            &[Note {
                story_type: "footnote".to_owned(),
                id: -1.0,
                note_type: "separator".to_owned(),
                content: vec![paragraph("safe <&>")],
                custom_root_bindings: Vec::new(),
                verbatim_xml: None,
                source_ordinal: None,
            }],
            &mut context(),
        )
        .unwrap();
        assert!(xml.starts_with(concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
            "<w:footnotes xmlns:wpc="
        )));
        assert!(xml.contains(
            "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:t>safe &lt;&amp;&gt;</w:t></w:r></w:p></w:footnote>"
        ));
        assert!(xml.ends_with("</w:footnotes>"));
    }

    #[test]
    fn note_verbatim_gate_accepts_one_expected_tree_and_rejects_opaque_injection() {
        let valid = Note {
            story_type: "endnote".to_owned(),
            id: 4.0,
            note_type: "normal".to_owned(),
            content: Vec::new(),
            custom_root_bindings: Vec::new(),
            verbatim_xml: Some(
                "<w:endnote w:id=\"4\"><w:customXml><w:p/></w:customXml></w:endnote>".to_owned(),
            ),
            source_ordinal: None,
        };
        let xml = serialize_endnotes_part(&[valid.clone()], &mut context()).unwrap();
        assert!(xml.contains(valid.verbatim_xml.as_deref().unwrap()));

        for hostile in [
            "<w:endnote/><w:endnote/>",
            "<w:footnote/>",
            "<!DOCTYPE x [<!ENTITY leak SYSTEM 'file:///etc/passwd'>]><w:endnote/>",
        ] {
            let mut note = valid.clone();
            note.verbatim_xml = Some(hostile.to_owned());
            assert!(serialize_endnotes_part(&[note], &mut context()).is_err());
        }
    }

    #[test]
    fn table_level_bookmarks_count_as_nested_comment_bookmarks() {
        let mut table = crate::table::Table::empty();
        table.trailing_bookmarks = Some(vec![r#"<w:bookmarkEnd w:id="1"/>"#.to_owned()]);
        let mut with_table = comment(1.0, None, "first");
        with_table.block_content = vec![paragraph("first"), BlockContent::Table(Arc::new(table))];
        assert!(has_nested_bookmarks(&with_table));
        assert!(try_serialize_comments_with_info(&[with_table.clone()], &mut context()).is_err());
        let (xml, _) = serialize_comments_with_info(&[with_table], &mut context());
        assert!(!xml.contains("w:bookmark"), "{xml}");
    }

    #[test]
    fn new_comments_do_not_reuse_saved_durable_ids() {
        let mut first = comment(1.0, None, "first");
        let (_, infos) = serialize_comments_with_info(&[first.clone()], &mut context());
        first.durable_id = Some(infos[0].durable_id.clone());
        first.para_id = Some(infos[0].last_para_id.clone());
        let (_, saved) =
            serialize_comments_with_info(&[first, comment(2.0, None, "second")], &mut context());
        assert_eq!(saved[0].durable_id, infos[0].durable_id);
        assert_eq!(saved[0].last_para_id, infos[0].last_para_id);
        assert_ne!(saved[0].durable_id, saved[1].durable_id);
    }

    #[test]
    fn comments_and_companions_share_scoped_ids_and_pinned_bytes() {
        let comments = vec![
            comment(2.0, Some(1.0), " reply "),
            comment(1.0, None, "top"),
        ];
        let (xml, infos) = try_serialize_comments_with_info(&comments, &mut context()).unwrap();
        assert!(xml.find("w:id=\"1\"").unwrap() < xml.find("w:id=\"2\"").unwrap());
        assert!(xml.contains("w:author=\"Alice &lt;&amp;&gt;\" w:initials=\"\""));
        assert!(xml.contains("w:date=\"2024-01-01T12:30:45Z\""));
        assert!(xml.contains("<w:rPr><w:b/><w:i/></w:rPr>"));
        assert!(xml.contains("<w:t xml:space=\"preserve\"> reply </w:t>"));
        assert!(!xml.contains("w:done"));
        assert_eq!(infos.len(), 2);
        assert_eq!(infos[0].comment_id, 1.0);
        assert_eq!(infos[1].comment_id, 2.0);
        assert_ne!(infos[0].last_para_id, infos[0].durable_id);

        let extended = serialize_comments_extended_part(&infos);
        assert!(extended.contains(&format!(
            "w15:paraId=\"{}\" w15:done=\"0\" w15:paraIdParent=\"{}\"",
            infos[1].last_para_id, infos[0].last_para_id
        )));
        let ids = serialize_comments_ids_part(&infos);
        let extensible = serialize_comments_extensible_part(&infos, &comments);
        for info in &infos {
            assert!(ids.contains(&info.last_para_id));
            assert!(ids.contains(&info.durable_id));
            assert!(extensible.contains(&info.durable_id));
        }
        assert!(!extensible.contains(".123"));

        let repeated = try_serialize_comments_with_info(&comments, &mut context()).unwrap();
        assert_eq!((xml, infos), repeated);
    }

    #[test]
    fn part_context_pins_the_clock_and_empty_comment_parts_stay_absent() {
        let mut context = context();
        assert_eq!(context.now(), "2000-01-01T00:00:00.000Z");
        assert_eq!(
            try_serialize_comments_with_info(&[], &mut context)
                .unwrap()
                .0,
            String::new()
        );
        assert!(serialize_comments_extended_part(&[]).is_empty());
        assert!(serialize_comments_ids_part(&[]).is_empty());
        assert!(serialize_comments_extensible_part(&[], &[]).is_empty());
    }
}
