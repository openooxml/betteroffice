use std::collections::HashMap;

use betteroffice_pptx::CommentFlavor;
use serde::{Deserialize, Serialize, Serializer};

use super::{Anchor, PptxAgentPresentation};
use crate::reading::{beginning, bounded, json_length, next_offset, utf16};
use crate::{Result, TextWindow};

const EMU_PER_POINT: f64 = 12_700.0;

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Overview {
    pub format: String,
    pub version: String,
    pub slides: usize,
    pub paragraphs: usize,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct ListOptions {
    /// `comments` lists the comments, one after the other.
    pub story: Option<String>,
    pub offset: usize,
    pub limit: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(untagged)]
pub enum List {
    Paragraphs(ParagraphList),
    Comments(CommentPage),
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphList {
    pub version: String,
    pub items: Vec<ParagraphItem>,
    pub total: usize,
    pub next_offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphItem {
    #[serde(rename = "ref")]
    pub reference: String,
    /// Counted from 1.
    pub slide: usize,
    pub slide_id: String,
    pub shape_id: String,
    pub story: String,
    pub anchor: Anchor,
    /// Its first 120 characters.
    pub text: String,
    /// Of the whole text.
    pub length: usize,
    pub editable: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentPage {
    pub version: String,
    pub flavor: CommentFlavor,
    pub items: Vec<CommentItem>,
    pub total: usize,
    pub next_offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentItem {
    pub id: String,
    #[serde(rename = "ref")]
    pub reference: String,
    pub story: String,
    pub author: String,
    pub initials: String,
    pub date: Option<String>,
    pub parent_id: Option<String>,
    pub resolved: bool,
    /// `active` or `resolved`. Absent in a deck with legacy comments, which have no status.
    pub status: Option<String>,
    /// Of its thread.
    pub position: Position,
    pub slide_id: String,
    /// Counted from 1.
    pub slide: usize,
    pub editable: bool,
    /// Its first 120 characters. `comments` gives the whole.
    #[serde(flatten)]
    pub window: TextWindow,
}

/// In points from the top left corner of the slide.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Position {
    #[serde(serialize_with = "number")]
    pub x: f64,
    #[serde(serialize_with = "number")]
    pub y: f64,
}

/// As JavaScript writes it: a whole number without a fraction.
fn number<S: Serializer>(value: &f64, serializer: S) -> std::result::Result<S::Ok, S::Error> {
    let whole = *value as i64;
    if whole as f64 == *value {
        serializer.serialize_i64(whole)
    } else {
        serializer.serialize_f64(*value)
    }
}

impl PptxAgentPresentation {
    pub fn overview(&self) -> Result<Overview> {
        let cache = self.indexed()?;
        let paragraphs = cache.paragraphs().iter();
        Ok(Overview {
            format: "pptx".to_owned(),
            version: self.presentation.version().to_string(),
            slides: self.presentation.slide_ids()?.len(),
            paragraphs: paragraphs.filter(|p| !p.range.story_id.is_empty()).count(),
        })
    }

    /// The paragraphs, or the comments.
    pub fn list(&self, options: &ListOptions) -> Result<List> {
        let limit = bounded(options.limit, 30, 100, "limit")?;
        if options.story.as_deref() == Some("comments") {
            let page = self.comment_page(options.offset, limit);
            return page.map(List::Comments);
        }
        let cache = self.indexed()?;
        let asked = match &options.story {
            Some(story) => cache.story(story)?,
            None => cache.paragraphs(),
        };
        let asked = asked.iter().filter(|p| !p.range.story_id.is_empty());
        let total = asked.clone().count();
        let items = asked.skip(options.offset).take(limit).map(|p| {
            let (text, length) = beginning(&p.text, 120);
            ParagraphItem {
                reference: format!("p{}", p.number),
                slide: p.slide,
                slide_id: p.range.slide_id.clone(),
                shape_id: p.range.shape_id.clone(),
                story: p.range.story_id.clone(),
                anchor: Anchor::Text(p.range.clone()),
                text,
                length,
                editable: p.editable,
            }
        });
        Ok(List::Paragraphs(ParagraphList {
            version: self.presentation.version().to_string(),
            items: items.collect(),
            total,
            next_offset: next_offset(options.offset, limit, total),
        }))
    }

    fn comment_page(&self, offset: usize, limit: usize) -> Result<CommentPage> {
        let deck = &self.presentation;
        let (all, flavor, slides) = (deck.comments()?, deck.comment_flavor()?, deck.slide_ids()?);
        let by_id: HashMap<_, _> = all.iter().map(|one| (one.id.as_str(), one)).collect();
        let (mut items, mut size) = (Vec::new(), 0);
        for one in all.iter().skip(offset).take(limit) {
            let first = one.parent_id.as_deref().and_then(|id| by_id.get(id));
            let first = first.map_or(one, |first| *first);
            let (text, length) = beginning(&one.text, 120);
            let end = utf16(&text);
            let status = if one.resolved { "resolved" } else { "active" };
            let item = CommentItem {
                id: one.id.clone(),
                reference: one.id.clone(),
                story: "comments".to_owned(),
                author: one.author.clone(),
                initials: one.initials.clone(),
                date: one.created.clone(),
                parent_id: one.parent_id.clone(),
                resolved: one.resolved,
                status: (flavor == CommentFlavor::Modern).then(|| status.to_owned()),
                position: Position {
                    x: first.x_emu as f64 / EMU_PER_POINT,
                    y: first.y_emu as f64 / EMU_PER_POINT,
                },
                slide_id: one.slide_id.clone(),
                slide: slides
                    .iter()
                    .position(|id| *id == one.slide_id)
                    .map_or(0, |at| at + 1),
                editable: false,
                window: TextWindow {
                    text,
                    start: 0,
                    end,
                    length,
                    next_start: (end < length).then_some(end),
                },
            };
            size += json_length(&item)?;
            if size > 24_000 && !items.is_empty() {
                break;
            }
            items.push(item);
        }
        Ok(CommentPage {
            version: deck.version().to_string(),
            flavor,
            total: all.len(),
            next_offset: next_offset(offset, items.len(), all.len()),
            items,
        })
    }
}
