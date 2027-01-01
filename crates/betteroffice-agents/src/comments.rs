use std::collections::HashMap;

use serde::{Deserialize, Serialize};

use crate::reading::{bounded, invalid, json_length, window};
use crate::{DocumentToolError, ReadOptions, Result};

/// UTF-16 units of the text a comment is on.
const QUOTE: usize = 500;
/// A longer chain of replies is not one a file has.
const DEEPEST: usize = 128;

/// Which comment threads to list.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct CommentOptions {
    /// `false` for the open threads, `true` for the resolved ones. All when absent.
    pub resolved: Option<bool>,
    /// The threads this person started, by the exact name.
    pub author: Option<String>,
    pub offset: usize,
    /// 20 when absent, at most 100.
    pub limit: Option<usize>,
}

/// Who comments, and when. Both are what the file will say.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CommentBy {
    pub author: String,
    /// With an offset, such as `2024-01-31T09:30:00Z`. Written in UTC.
    pub date: String,
}

impl CommentBy {
    pub(crate) fn date(&self) -> Result<String> {
        docx_edit::compare::normalize_date(&self.date).map_err(invalid)
    }

    /// Refuses what no file can hold as a comment.
    pub(crate) fn check(&self, text: &str) -> Result<()> {
        let control = |c: char| c < ' ' && !matches!(c, '\n' | '\t');
        if self.author.trim().is_empty() || self.author.chars().any(char::is_control) {
            return Err(invalid("author must be a name on one line."));
        }
        if self.author.encode_utf16().count() > 200 {
            return Err(invalid("author must have at most 200 characters."));
        }
        if text.trim().is_empty() || text.chars().any(control) {
            return Err(invalid("text must have words, and no control characters."));
        }
        self.date().map(|_| ())
    }
}

pub(crate) fn unknown(id: &str) -> DocumentToolError {
    let message = format!("No comment has the ID {id}. List them with comments.");
    DocumentToolError::new("UNKNOWN_REF", message)
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentList<P> {
    pub version: String,
    pub threads: Vec<CommentThread<P>>,
    /// Of the threads the options ask for.
    pub total: usize,
    pub next_offset: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentThread<P> {
    pub id: String,
    #[serde(flatten)]
    pub place: P,
    pub author: String,
    /// As the file has it.
    pub date: Option<String>,
    pub text: String,
    pub resolved: bool,
    pub replies: Vec<CommentReply>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentReply {
    pub id: String,
    pub author: String,
    pub date: Option<String>,
    pub text: String,
}

/// A comment as a file has it.
pub(crate) struct Written<P> {
    pub parent: Option<String>,
    pub comment: CommentReply,
    pub resolved: bool,
    pub place: P,
}

impl<P> CommentThread<P> {
    pub(crate) fn placed<Q>(&self, place: Q) -> CommentThread<Q> {
        CommentThread {
            id: self.id.clone(),
            place,
            author: self.author.clone(),
            date: self.date.clone(),
            text: self.text.clone(),
            resolved: self.resolved,
            replies: self.replies.clone(),
        }
    }
}

/// The threads of `all`, in the order of their first comments. A reply to a reply belongs to the
/// thread, and one to a comment that is not there starts its own.
pub(crate) fn threads<P>(all: Vec<Written<P>>) -> Vec<CommentThread<P>> {
    let parents: HashMap<&str, Option<&str>> = (all.iter())
        .map(|one| (one.comment.id.as_str(), one.parent.as_deref()))
        .collect();
    let first = |id: &str| -> String {
        let mut at = id;
        for _ in 0..DEEPEST {
            match parents
                .get(at)
                .copied()
                .flatten()
                .filter(|id| parents.contains_key(id))
            {
                Some(parent) => at = parent,
                None => return at.to_owned(),
            }
        }
        id.to_owned()
    };
    let firsts: Vec<String> = all.iter().map(|one| first(&one.comment.id)).collect();
    let (mut threads, mut places) = (Vec::<CommentThread<P>>::new(), HashMap::new());
    let mut replies = Vec::new();
    for (one, first) in all.into_iter().zip(firsts) {
        if one.comment.id != first {
            replies.push((first, one.comment));
            continue;
        }
        places.insert(first, threads.len());
        threads.push(CommentThread {
            id: one.comment.id,
            place: one.place,
            author: one.comment.author,
            date: one.comment.date,
            text: one.comment.text,
            resolved: one.resolved,
            replies: Vec::new(),
        });
    }
    for (first, reply) in replies {
        threads[places[&first]].replies.push(reply);
    }
    threads
}

/// The start of the text a comment is on, and whether there is more.
pub(crate) fn quote(text: &str) -> Result<(String, bool)> {
    let shown = window(
        text,
        &ReadOptions {
            start: 0,
            length: Some(QUOTE),
        },
    )?;
    Ok((shown.text, shown.next_start.is_some()))
}

impl CommentOptions {
    /// The threads of `all` that are asked for, and where in them this answer ends.
    pub(crate) fn page<P>(
        &self,
        mut all: Vec<CommentThread<P>>,
    ) -> Result<(Vec<CommentThread<P>>, usize)> {
        let limit = bounded(self.limit, 20, 100, "limit")?;
        all.retain(|thread| {
            self.resolved.is_none_or(|asked| asked == thread.resolved)
                && self
                    .author
                    .as_ref()
                    .is_none_or(|asked| *asked == thread.author)
        });
        if self.offset > all.len() {
            return Err(invalid(format!("offset must be from 0 to {}.", all.len())));
        }
        let end = all.len().min(self.offset + limit);
        Ok((all, end))
    }
}

/// An answer with as many of `threads` as it can hold, and at least one.
pub(crate) fn list<P: Serialize>(
    version: String,
    offset: usize,
    total: usize,
    threads: impl Iterator<Item = Result<CommentThread<P>>>,
) -> Result<CommentList<P>> {
    let (mut held, mut size) = (Vec::new(), 0);
    for thread in threads {
        let thread = thread?;
        size += json_length(&thread)?;
        if size > 24_000 && !held.is_empty() {
            break;
        }
        held.push(thread);
    }
    let next = offset + held.len();
    Ok(CommentList {
        version,
        threads: held,
        total,
        next_offset: (next < total).then_some(next),
    })
}
