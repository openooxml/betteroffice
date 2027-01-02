use std::collections::HashMap;

use betteroffice_docx::{Error as DocxError, ParagraphTarget};
use serde::{Deserialize, Serialize};
use serde_json::Value;

use super::comments::{Lines, written};
use super::reading::session;
use super::{Anchor, DocxAgentDocument};
use crate::reading::{beginning, bounded, next_offset};
use crate::{DocumentToolError as Error, Result};

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct OverviewOptions {
    /// Counts stories.
    pub offset: usize,
    pub limit: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Overview {
    pub format: String,
    pub version: String,
    /// In all stories.
    pub paragraphs: usize,
    pub stories: Vec<StoryLength>,
    pub next_offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct StoryLength {
    pub story: String,
    pub paragraphs: usize,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct ListOptions {
    /// `comments` lists the comments, one after the other.
    pub story: Option<String>,
    pub offset: usize,
    pub limit: Option<usize>,
    pub headings_only: bool,
    pub section_offset: usize,
    pub section_limit: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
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
    pub sections: SectionList,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphItem {
    #[serde(rename = "ref")]
    pub reference: String,
    /// Goes up when the paragraph changes.
    pub revision: u32,
    pub story: String,
    /// Counted from 1 in its story.
    pub paragraph: usize,
    pub anchor: Anchor,
    pub style: Option<String>,
    pub heading_level: Option<u8>,
    /// Its first 120 characters.
    pub text: String,
    /// Of the whole text.
    pub length: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list: Option<ListLevel>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ListLevel {
    pub level: u8,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionList {
    pub items: Vec<Section>,
    pub total: usize,
    pub next_offset: Option<usize>,
}

/// Its sizes are in twentieths of a point.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Section {
    /// Counted from 1.
    pub number: usize,
    pub first_paragraph: Option<String>,
    pub last_paragraph: Option<String>,
    pub orientation: String,
    pub page_width: i64,
    pub page_height: i64,
    pub margins: Margins,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Margins {
    pub top: i64,
    pub bottom: i64,
    pub left: i64,
    pub right: i64,
    pub header: i64,
    pub footer: i64,
    pub gutter: i64,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentPage {
    pub version: String,
    pub items: Vec<CommentItem>,
    pub total: usize,
    pub next_offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentItem {
    pub id: String,
    pub parent_id: Option<String>,
    pub done: bool,
    pub author: String,
    pub date: String,
    /// Its first 120 characters. `comments` gives the whole.
    pub text: String,
    pub length: usize,
    /// The `ref` of the paragraph it begins in, which is that of the next line where a suggestion
    /// joins the two.
    pub anchor: Option<String>,
}

fn section(number: usize, ends: [Option<String>; 2], resolved: &Value) -> Section {
    let size = |name: &str, default| resolved[name].as_f64().map_or(default, |size| size as i64);
    let [first_paragraph, last_paragraph] = ends;
    Section {
        number,
        first_paragraph,
        last_paragraph,
        orientation: resolved["orientation"]
            .as_str()
            .unwrap_or("portrait")
            .to_owned(),
        page_width: size("pageWidth", 12_240),
        page_height: size("pageHeight", 15_840),
        margins: Margins {
            top: size("marginTop", 1440),
            bottom: size("marginBottom", 1440),
            left: size("marginLeft", 1440),
            right: size("marginRight", 1440),
            header: size("headerDistance", 720),
            footer: size("footerDistance", 720),
            gutter: size("gutter", 0),
        },
    }
}

impl DocxAgentDocument {
    /// The stories of the document, each with the number of its paragraphs.
    pub fn overview(&self, options: &OverviewOptions) -> Result<Overview> {
        let limit = bounded(options.limit, 30, 100, "limit")?;
        let mut cache = self.reading();
        let version = cache.version.clone();
        let index = cache.index(&self.document, None)?;
        let mut stories = Vec::<StoryLength>::new();
        for p in &index.paragraphs {
            match stories.last_mut().filter(|last| last.story == p.story) {
                Some(last) => last.paragraphs += 1,
                None => stories.push(StoryLength {
                    story: p.story.clone(),
                    paragraphs: 1,
                }),
            }
        }
        let next_offset = next_offset(options.offset, limit, stories.len());
        Ok(Overview {
            format: "docx".to_owned(),
            version,
            paragraphs: index.paragraphs.len(),
            stories: stories
                .into_iter()
                .skip(options.offset)
                .take(limit)
                .collect(),
            next_offset,
        })
    }

    /// The paragraphs, with the sections of the document beside them, or the comments.
    pub fn list(&self, options: &ListOptions) -> Result<List> {
        if options.story.as_deref() == Some("comments") {
            return self.comment_page(options).map(List::Comments);
        }
        self.paragraph_list(options).map(List::Paragraphs)
    }

    fn paragraph_list(&self, options: &ListOptions) -> Result<ParagraphList> {
        let limit = bounded(options.limit, 30, 100, "limit")?;
        let section_limit = bounded(options.section_limit, 20, 100, "sectionLimit")?;
        let mut cache = self.reading();
        let version = cache.version.clone();
        let index = cache.index(&self.document, None)?;
        let asked = match &options.story {
            Some(story) => index.span(story)?,
            None => 0..index.paragraphs.len(),
        };
        let asked = asked
            .filter(|at| !options.headings_only || index.paragraphs[*at].outline_level.is_some());
        let asked: Vec<_> = asked.collect();
        let page = asked.iter().skip(options.offset).take(limit);
        let stories = page.clone().map(|&at| index.paragraphs[at].story.as_str());
        self.read_revisions(stories)?;
        let items = page.map(|&at| {
            let p = &index.paragraphs[at];
            let (text, length) = beginning(&p.text, 120);
            Ok(ParagraphItem {
                reference: p.para_id.clone(),
                revision: self.revision(&p.story, &p.para_id)?,
                story: p.story.clone(),
                paragraph: index.number(at),
                anchor: Anchor::Paragraph(ParagraphTarget {
                    story: p.story.clone(),
                    para_id: p.para_id.clone(),
                }),
                style: p.style_id.clone(),
                heading_level: p.outline_level.map(|level| level + 1),
                text,
                length,
                list: index.list_levels.get(&at).map(|&level| ListLevel { level }),
            })
        });
        let items = items.collect::<Result<_>>()?;
        let sections = session(&self.document, |doc, ids| {
            let mut lines = Lines::new(doc, ids, &index.paragraphs);
            let sections = doc.list_sections().map_err(Error::engine)?;
            let asked = sections.iter().enumerate();
            let asked = asked.skip(options.section_offset).take(section_limit);
            let items = asked.map(|(at, one)| {
                let ends = [one.first_paragraph, one.last_paragraph];
                let ends = ends.map(|number| lines.numbered("body", number.checked_sub(1)?));
                section(at + 1, ends, &one.resolved)
            });
            Ok(SectionList {
                items: items.collect(),
                total: sections.len(),
                next_offset: next_offset(options.section_offset, section_limit, sections.len()),
            })
        })?;
        Ok(ParagraphList {
            version,
            items,
            total: asked.len(),
            next_offset: next_offset(options.offset, limit, asked.len()),
            sections,
        })
    }

    fn comment_page(&self, options: &ListOptions) -> Result<CommentPage> {
        let limit = bounded(options.limit, 30, 100, "limit")?;
        let mut cache = self.reading();
        let version = cache.version.clone();
        let index = cache.index(&self.document, None)?;
        session(&self.document, |doc, ids| {
            let mut all = written(doc)?;
            all.sort_by(|a, b| a.comment.id.cmp(&b.comment.id));
            // The session lists those alone that stand on a stretch of text.
            let placed = doc.list_comments().map_err(DocxError::Operation)?;
            let mut lines = Lines::new(doc, ids, &index.paragraphs);
            let starts = placed.into_iter().filter_map(|one| {
                let start = one.ranges.into_iter().next()?.start;
                Some((one.id, lines.reads_in(&start.story, &start.para)?))
            });
            let mut starts: HashMap<_, _> = starts.collect();
            let total = all.len();
            let items = all.into_iter().skip(options.offset).take(limit).map(|one| {
                let (text, length) = beginning(&one.comment.text, 120);
                CommentItem {
                    anchor: starts.remove(&one.comment.id),
                    id: one.comment.id,
                    parent_id: one.parent,
                    done: one.resolved,
                    author: one.comment.author,
                    date: one.comment.date.unwrap_or_default(),
                    text,
                    length,
                }
            });
            Ok(CommentPage {
                version: version.clone(),
                items: items.collect(),
                total,
                next_offset: next_offset(options.offset, limit, total),
            })
        })
    }
}
