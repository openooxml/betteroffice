use std::collections::BTreeMap;

use betteroffice_docx::{Document, Error, RenderLayout};
use docx_edit::{EditError, EditingDoc, SegmentContent};

use super::Anchor;
use super::reading::{ModelId, session};
use crate::{DocumentToolError, Result};

/// The root and the paragraph ids of each story.
type Names = BTreeMap<String, (String, Vec<String>)>;

/// `anchor` with the ids of a layout of its document. A paragraph with no stored id is named by its
/// place when the file was read. A changed document is laid out from a saved copy, where the same
/// name can be another paragraph's.
pub(super) fn in_layout(
    document: &Document,
    layout: &RenderLayout<'_>,
    anchor: &Anchor,
) -> Result<Anchor> {
    let mut anchor = anchor.clone();
    rename([&mut anchor], || {
        Ok([names_in(document)?, names_of(layout)?])
    })?;
    Ok(anchor)
}

/// The way back from [`in_layout`].
pub(super) fn in_document<'a>(
    document: &Document,
    layout: &RenderLayout<'_>,
    anchors: impl IntoIterator<Item = &'a mut Anchor>,
) -> Result<()> {
    rename(anchors, || Ok([names_of(layout)?, names_in(document)?]))
}

fn rename<'a>(
    anchors: impl IntoIterator<Item = &'a mut Anchor>,
    names: impl FnOnce() -> Result<[Names; 2]>,
) -> Result<()> {
    // A stored id has no colon.
    let ids = anchors.into_iter().flat_map(ids);
    let mut places: Vec<_> = ids.filter(|(_, id)| id.contains(':')).collect();
    if places.is_empty() {
        return Ok(());
    }
    let [from, to] = names()?;
    for (story, id) in &mut places {
        **id = counterpart(&from, &to, story, id)?;
    }
    Ok(())
}

fn ids(anchor: &mut Anchor) -> Vec<(String, &mut String)> {
    match anchor {
        Anchor::Paragraph(target) => vec![(target.story.clone(), &mut target.para_id)],
        Anchor::Range(range) => [&mut range.start, &mut range.end]
            .map(|position| (range.story.clone(), &mut position.para_id))
            .into(),
    }
}

fn names_in(document: &Document) -> Result<Names> {
    session(document, names)
}

fn names_of(layout: &RenderLayout<'_>) -> Result<Names> {
    names(layout.engine.doc(), &|_, id| id.to_owned())
}

fn names(doc: &EditingDoc, model_id: &ModelId<'_>) -> Result<Names> {
    let mut names = Names::new();
    for info in doc.list_stories().stories {
        let units = doc.story_segment_units(&info.story).map_err(Error::Edit)?;
        let ids = units.iter().filter_map(|unit| match &unit.last()?.content {
            SegmentContent::Pilcrow(mark) => Some(model_id(&info.story, &mark.para_id)),
            _ => None,
        });
        let ids = ids.collect();
        names.insert(info.story, (info.root, ids));
    }
    Ok(names)
}

/// The id that `to` has where `from` has `id`.
fn counterpart(from: &Names, to: &Names, story: &str, id: &str) -> Result<String> {
    let Some((root, ids)) = from.get(story) else {
        return Err(Error::Edit(EditError::StoryNotFound(story.to_owned())).into());
    };
    let Some(place) = ids.iter().position(|other| other == id) else {
        return Err(Error::ParagraphNotFound(id.to_owned()).into());
    };
    if !lengths(from, root).eq(lengths(to, root)) {
        return Err(DocumentToolError::new(
            "UNSUPPORTED",
            "A paragraph with no stored id cannot be found again after this edit. Save the document and open it again.",
        ));
    }
    Ok(to[story].1[place].clone())
}

fn lengths<'a>(names: &'a Names, root: &'a str) -> impl Iterator<Item = (&'a str, usize)> {
    names
        .iter()
        .filter(move |(_, (own, _))| own == root)
        .map(|(story, (_, ids))| (story.as_str(), ids.len()))
}
