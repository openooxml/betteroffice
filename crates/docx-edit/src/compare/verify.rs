//! Verification of a saved comparison against both inputs.

use std::collections::{BTreeMap, HashMap};
use std::ops::Range;
use std::sync::Arc;

use yrs::{Any, Transact};

use super::format::{Formats, RunStyles, View};
use super::options::CompareLimits;
use super::text::{self, COMPLEX_SCRIPT_BOLD, COMPLEX_SCRIPT_ITALIC, Hunk, UnitAttrs};
use super::xml::BodyIndex;
use super::{
    CompareDiagnostic, CompareDiagnosticCode, CompareInput, RevisionNumbers, Whole, location,
    package, resolve,
};
use crate::ops::{Chunk, ChunkKind, capture_pilcrow};
use crate::structured::Severity;
use crate::target::{EditTextView, ParagraphView, StoryView, TextAtom, story_read_projection};
use crate::{DEL, EditingDoc, INS, story_ref};

/// A body paragraph a comparison changed, and what reading it back must show.
#[derive(Clone, Debug)]
pub(crate) struct ChangedParagraph {
    pub session: usize,
    pub block: usize,
    pub path: Vec<u32>,
    pub(super) whole: Option<Whole>,
    pub(super) mark: Option<Whole>,
    pub appended: bool,
    pub mark_id: Option<u32>,
    pub revised_text: String,
    pub revised_atoms: Vec<TextAtom>,
    /// The revised formatting of each UTF-16 unit, in comparable form.
    pub revised_attrs: Vec<String>,
    /// Effective run formatting from source XML: the original and the revised paragraph's.
    pub original_formats: Formats,
    pub revised_formats: Formats,
    /// The paragraph's changes, as positions in the change list.
    pub changes: Range<usize>,
    pub hunks: Vec<Hunk>,
    pub format_ids: Vec<u32>,
}

/// What a saved comparison must satisfy.
pub(crate) struct ComparePostconditions {
    pub original: Vec<u8>,
    pub revised: Option<Vec<u8>>,
    pub(super) fonts: Option<super::fonts::Expected>,
    pub document_part: String,
    pub author: String,
    pub date: String,
    pub paragraphs: Vec<ChangedParagraph>,
    /// The serialized revision ids of each change, in change order.
    pub change_ids: Vec<RevisionNumbers>,
}

const BODY: &str = "body";
const VERIFY_CLIENT_ID: u64 = 3;

fn mismatch(
    message: impl Into<String>,
    part: Option<&str>,
    path: Option<Vec<u32>>,
) -> Vec<CompareDiagnostic> {
    vec![CompareDiagnostic {
        code: CompareDiagnosticCode::RoundtripMismatch,
        severity: Severity::Error,
        message: message.into(),
        locations: vec![location(CompareInput::Output, part, path)],
    }]
}

/// Formatting in comparable form, without the complex-script bold and italic a comparison states
/// for its save, which a reopened document leaves implicit.
pub(crate) fn comparable(attrs: &UnitAttrs) -> String {
    text::attrs_key(&view_attrs(attrs, View::Accepted))
}

fn view_attrs(attrs: &UnitAttrs, view: View) -> BTreeMap<String, Any> {
    let mut normalized = (**attrs).clone();
    if let Some(Any::Array(changes)) = normalized.remove(crate::format::RPR_CHANGE)
        && view == View::Original
    {
        for change in changes.iter().rev() {
            for (key, value) in crate::format::previous_run_properties(&normalized, change) {
                if value == Any::Null {
                    normalized.remove(key.as_ref());
                } else {
                    normalized.insert(key.to_string(), value);
                }
            }
        }
    }
    normalized.remove(COMPLEX_SCRIPT_BOLD);
    normalized.remove(COMPLEX_SCRIPT_ITALIC);
    normalized
}

fn restores_attrs(saved: &UnitAttrs, original: &UnitAttrs) -> bool {
    let restored = view_attrs(saved, View::Original);
    let mut expected = view_attrs(original, View::Plain);
    if restored == expected {
        return true;
    }
    if let Some(Any::Array(changes)) = saved.get(crate::format::RPR_CHANGE)
        && !changes.is_empty()
    {
        for key in ["textColor", "underline"] {
            if let Some(Any::Map(mark)) = expected.get_mut(key)
                && mark.get("inheritedHyperlink") == Some(&Any::Bool(true))
            {
                Arc::make_mut(mark).remove("inheritedHyperlink");
            }
        }
    }
    restored == expected
}

fn seeded(bytes: &[u8]) -> Option<(EditingDoc, StoryView, StoryView)> {
    let doc = EditingDoc::new(VERIFY_CLIENT_ID);
    let (envelope, parts) = crate::seed::parse_docx_with_parts(bytes).ok()?;
    crate::seed::seed_parsed_docx_with(&doc, envelope, Some(&parts)).ok()?;
    let (accepted, original) = {
        let txn = doc.yrs_doc().transact();
        (
            StoryView::build(&doc, &txn, BODY, EditTextView::Accepted)?,
            StoryView::build(&doc, &txn, BODY, EditTextView::Original)?,
        )
    };
    Some((doc, accepted, original))
}

/// The body chunks overlapping `start..=end`.
fn chunks_within(chunks: &[Chunk], start: u32, end: u32) -> &[Chunk] {
    let first = chunks.partition_point(|chunk| chunk.end() <= start);
    let last = chunks.partition_point(|chunk| chunk.start <= end);
    &chunks[first..last.max(first)]
}

/// The paragraph id the source gives the paragraph.
fn source_id(doc: &EditingDoc, paragraph: &ParagraphView) -> Option<Any> {
    let txn = doc.yrs_doc().transact();
    let story = story_ref(&txn, BODY).ok()?;
    let chunks = doc.chunk_snapshot(BODY, &story, &txn);
    let mark = chunks_within(&chunks, paragraph.pilcrow, paragraph.pilcrow)
        .iter()
        .find(|chunk| chunk.start == paragraph.pilcrow)?;
    let ChunkKind::Pilcrow(map) = &mark.kind else {
        return None;
    };
    capture_pilcrow(map, &txn)
        .1
        .into_iter()
        .find_map(|(key, value)| (key == crate::identity::SOURCE_PARA_ID).then_some(value))
}

/// Embed kinds before the paragraph's first inline unit, and its mark's properties without
/// identity and bookkeeping.
pub(super) fn frame(
    doc: &EditingDoc,
    paragraph: &ParagraphView,
    whole: Option<Whole>,
) -> (Vec<String>, String) {
    let txn = doc.yrs_doc().transact();
    let Ok(story) = story_ref(&txn, BODY) else {
        return (Vec::new(), String::new());
    };
    let chunks = doc.chunk_snapshot(BODY, &story, &txn);
    let mut leading = Vec::new();
    let mut mark = String::new();
    for chunk in chunks_within(&chunks, paragraph.start, paragraph.pilcrow) {
        match &chunk.kind {
            ChunkKind::Embed(map) if chunk.start < paragraph.node_start => leading.push(
                map.as_ref()
                    .and_then(|map| crate::map_string(map, &txn, crate::KIND_KEY))
                    .unwrap_or_default(),
            ),
            ChunkKind::Pilcrow(map) if chunk.start == paragraph.pilcrow => {
                let (_, properties) = capture_pilcrow(map, &txn);
                let kept: BTreeMap<String, Any> = properties
                    .into_iter()
                    .filter(|(key, _)| {
                        !key.starts_with('_')
                            && key != "textId"
                            && key != crate::identity::SOURCE_PARA_ID
                            && !matches!(
                                (whole, key.as_str()),
                                (Some(Whole::Insertion), crate::PPR_INS)
                                    | (Some(Whole::Deletion), crate::PPR_DEL)
                            )
                    })
                    .collect();
                mark = text::attrs_key(&kept);
            }
            _ => {}
        }
    }
    (leading, mark)
}

/// Units the paragraph's stamped chunks cover in `view`'s offsets, with each stamp's revision.
fn stamped(doc: &EditingDoc, paragraph: &ParagraphView, key: &str) -> (Vec<Range<u32>>, Vec<Any>) {
    let txn = doc.yrs_doc().transact();
    let Ok(story) = story_ref(&txn, BODY) else {
        return (Vec::new(), Vec::new());
    };
    let chunks = doc.chunk_snapshot(BODY, &story, &txn);
    let mut ranges: Vec<Range<u32>> = Vec::new();
    let mut revisions = Vec::new();
    for chunk in chunks_within(&chunks, paragraph.node_start, paragraph.pilcrow) {
        let start = chunk.start.max(paragraph.node_start);
        let end = chunk.end().min(paragraph.pilcrow);
        if start >= end || !chunk.attr_active(key) {
            continue;
        }
        revisions.extend(chunk.attrs.get(key).cloned());
        let range = paragraph.offset_of_raw(start)..paragraph.offset_of_raw(end);
        match ranges.last_mut() {
            Some(last) if last.end == range.start => last.end = range.end,
            _ => ranges.push(range),
        }
    }
    (ranges, revisions)
}

fn revision_field<'a>(revision: &'a Any, field: &str) -> Option<&'a str> {
    match revision {
        Any::Map(map) => match map.get(field) {
            Some(Any::String(value)) => Some(value),
            _ => None,
        },
        _ => None,
    }
}

fn serialized_revisions(
    element: &docx_parse::XmlElement,
    author: &str,
    date: &str,
    found: &mut Vec<(bool, Option<u32>)>,
    formats: &mut Vec<u32>,
) -> Result<(), String> {
    for child in element.child_elements() {
        let local = child.local_name();
        if matches!(local, "ins" | "del" | "rPrChange") && child.matches_name("w", local) {
            if child.attribute(Some("w"), "author") != Some(author)
                || child.attribute(Some("w"), "date") != Some(date)
            {
                return Err(format!("a w:{local} is not attributed to the comparison"));
            }
            let id = child
                .attribute(Some("w"), "id")
                .and_then(|id| id.parse::<u32>().ok());
            if local == "rPrChange" {
                formats.push(id.ok_or("a w:rPrChange has no revision id")?);
            } else {
                found.push((local == "ins", id));
            }
        } else if super::xml::is_revision(local) {
            return Err(format!("the paragraph holds an unexpected w:{local}"));
        }
        serialized_revisions(child, author, date, found, formats)?;
    }
    Ok(())
}

fn check_xml(
    original: &[(String, Vec<u8>)],
    original_xml: &str,
    output_xml: &str,
    expected: &ComparePostconditions,
) -> Result<Vec<Range<usize>>, Vec<CompareDiagnostic>> {
    let part = expected.document_part.as_str();
    let fail = || mismatch("the body paragraphs cannot be read", Some(part), None);
    if let Some(revised) = &expected.revised {
        let parts = ooxml_opc::unzip_parts(revised).map_err(unreadable_output)?;
        let (_, wanted) = parts
            .iter()
            .find(|(name, _)| name == part)
            .ok_or_else(fail)?;
        if !resolve::matches(output_xml.as_bytes(), original_xml.as_bytes(), wanted, part) {
            return Err(mismatch(
                "resolving the tracked changes did not restore both inputs",
                Some(part),
                None,
            ));
        }
    }
    let styles = RunStyles::read(original).map_err(|message| {
        mismatch(
            format!("the original's styles cannot be read: {message}"),
            None,
            None,
        )
    })?;
    let a = package::parse(original_xml.as_bytes(), part).ok_or_else(fail)?;
    let b = package::parse(output_xml.as_bytes(), part).ok_or_else(fail)?;
    let source = BodyIndex::new(a.root().ok_or_else(fail)?, original_xml).ok_or_else(fail)?;
    let saved = BodyIndex::new(b.root().ok_or_else(fail)?, output_xml).ok_or_else(fail)?;
    let (mut cursor_original, mut cursor_output) = (0, 0);
    let mut spans = Vec::with_capacity(expected.paragraphs.len());
    let mut inserted = HashMap::<&[u32], u32>::new();
    let mut joining = None;
    for paragraph in &expected.paragraphs {
        let original_path = &paragraph.path;
        let mut path = original_path.clone();
        for (index, step) in path.iter_mut().enumerate() {
            if let Some(count) = inserted.get(&original_path[..index]) {
                *step = step.checked_add(*count).ok_or_else(fail)?;
            }
        }
        let mut before = source.span(original_xml, original_path).ok_or_else(fail)?;
        if paragraph.appended {
            let slot = path.last_mut().ok_or_else(fail)?;
            *slot = slot.checked_add(1).ok_or_else(fail)?;
            before.start = before.end;
        }
        let after = saved.span(output_xml, &path).ok_or_else(fail)?;
        if paragraph.whole == Some(Whole::Insertion) {
            before.end = before.start;
            let (_, parent) = original_path.split_last().ok_or_else(fail)?;
            *inserted.entry(parent).or_default() += 1;
        }
        if before.start < cursor_original
            || after.start < cursor_output
            || original_xml[cursor_original..before.start] != output_xml[cursor_output..after.start]
        {
            return Err(mismatch(
                "the main document part changed outside the changed paragraphs",
                Some(part),
                Some(path),
            ));
        }
        (cursor_original, cursor_output) = (before.end, after.end);
        spans.push(after);
        let (element, mut ns) = saved.element(&path).ok_or_else(fail)?;
        let front = paragraph.mark.filter(|_| paragraph.whole.is_none());
        let mut valid = true;
        for (view, removed, formats) in [
            (
                View::Original,
                Whole::Insertion,
                &paragraph.original_formats,
            ),
            (View::Accepted, Whole::Deletion, &paragraph.revised_formats),
        ] {
            if front == Some(removed) {
                joining = Some((element.clone(), ns.clone(), view, formats));
            } else {
                valid &= styles
                    .paragraph(element, &mut ns, view)
                    .as_ref()
                    .map(|r| &r.0)
                    == Some(formats);
            }
        }
        if paragraph.mark.is_none()
            && let Some((mut joined, mut context, view, formats)) = joining.take()
        {
            joined.children.retain(|node| {
                !matches!(node, docx_parse::XmlNode::Element(e) if e.matches_name("w", "pPr"))
            });
            if let Some(mut ppr) = element.child("w", "pPr").cloned() {
                ns.enter(element);
                let mut target = context.clone();
                target.enter(&joined);
                super::compose::bind(&mut ppr, &ns, &target);
                joined.children.insert(0, docx_parse::XmlNode::Element(ppr));
            }
            valid &= styles
                .paragraph(&joined, &mut context, view)
                .as_ref()
                .map(|r| &r.0)
                == Some(formats);
        }
        if !valid {
            return Err(mismatch(
                "a changed paragraph's effective formatting differs from the input it restores",
                Some(part),
                Some(path),
            ));
        }
    }
    if joining.is_some() || original_xml[cursor_original..] != output_xml[cursor_output..] {
        return Err(mismatch(
            "the main document part changed outside the changed paragraphs",
            Some(part),
            None,
        ));
    }
    Ok(spans)
}

fn unreadable_output(message: String) -> Vec<CompareDiagnostic> {
    mismatch(
        format!("the saved document cannot be read: {message}"),
        None,
        None,
    )
}

pub(crate) fn checked_output_archive(
    bytes: &[u8],
    limits: &CompareLimits,
) -> Result<ooxml_opc::RetainedPackage, Vec<CompareDiagnostic>> {
    if bytes.len() > limits.max_output_bytes {
        return Err(vec![CompareDiagnostic {
            code: CompareDiagnosticCode::LimitExceeded,
            severity: Severity::Error,
            message: format!(
                "the saved document has {} bytes, more than maxOutputBytes ({})",
                bytes.len(),
                limits.max_output_bytes
            ),
            locations: Vec::new(),
        }]);
    }
    let archive =
        ooxml_opc::RetainedPackage::from_bytes(bytes.into()).map_err(unreadable_output)?;
    let expanded = archive
        .parts()
        .try_fold(0u64, |total, (_, size)| total.checked_add(size));
    if expanded.is_none_or(|size| size > limits.max_expanded_bytes as u64) {
        return Err(vec![CompareDiagnostic {
            code: CompareDiagnosticCode::LimitExceeded,
            severity: Severity::Error,
            message: format!(
                "the saved document inflates to more than maxExpandedBytes ({})",
                limits.max_expanded_bytes
            ),
            locations: Vec::new(),
        }]);
    }
    Ok(archive)
}

/// Verifies `bytes`, a saved comparison, against `expected`.
pub(crate) fn verify_saved_comparison(
    bytes: &[u8],
    expected: &ComparePostconditions,
    limits: &CompareLimits,
) -> Result<(), Vec<CompareDiagnostic>> {
    let part = expected.document_part.as_str();
    let archive = checked_output_archive(bytes, limits)?;
    let output = archive
        .parts()
        .enumerate()
        .map(|(index, (path, _))| archive.read(index).map(|bytes| (path, bytes)))
        .collect::<Result<HashMap<_, _>, _>>()
        .map_err(unreadable_output)?;
    let original = ooxml_opc::unzip_parts(&expected.original).map_err(|message| {
        mismatch(
            format!("the original cannot be read: {message}"),
            None,
            None,
        )
    })?;
    if output.len() != original.len() {
        return Err(mismatch(
            "the saved document's parts differ from the original's",
            None,
            None,
        ));
    }
    for (path, bytes) in &original {
        let Some(saved) = output.get(path.as_str()) else {
            return Err(mismatch(format!("{path} is missing"), Some(path), None));
        };
        if path == part {
            continue;
        }
        let matches = match &expected.fonts {
            Some(fonts) if fonts.path() == path => fonts.matches(bytes, saved),
            _ => saved == bytes,
        };
        if !matches {
            return Err(mismatch(format!("{path} changed"), Some(path), None));
        }
    }
    let original_xml = original
        .iter()
        .find(|(path, _)| path == part)
        .and_then(|(_, bytes)| std::str::from_utf8(bytes).ok());
    let output_xml = output
        .get(part)
        .and_then(|bytes| std::str::from_utf8(bytes).ok());
    let (Some(original_xml), Some(output_xml)) = (original_xml, output_xml) else {
        return Err(mismatch(
            "the main document part cannot be read",
            Some(part),
            None,
        ));
    };
    let output_spans = check_xml(&original, original_xml, output_xml, expected)?;
    let (Some((saved, accepted, rejected)), Some((source, source_view, _))) =
        (seeded(bytes), seeded(&expected.original))
    else {
        return Err(mismatch("the saved document cannot be opened", None, None));
    };
    let revised = expected.revised.as_ref().map(|bytes| seeded(bytes));
    let revised = match revised {
        Some(Some((doc, view, _))) => Some((doc, view)),
        Some(None) => {
            return Err(mismatch(
                "the revised document cannot be opened",
                None,
                None,
            ));
        }
        None => None,
    };
    let mut changed = HashMap::new();
    let mut insertions = 0;
    for (paragraph, span) in expected.paragraphs.iter().zip(&output_spans) {
        let index = paragraph.session + insertions + usize::from(paragraph.appended);
        if changed.insert(index, (paragraph, span)).is_some() {
            return Err(mismatch(
                "two changes share a paragraph slot",
                Some(part),
                None,
            ));
        }
        insertions += usize::from(paragraph.whole == Some(Whole::Insertion));
    }
    let count = source_view.paragraphs.len() + insertions;
    let mut formats = expected
        .paragraphs
        .iter()
        .flat_map(|p| &p.format_ids)
        .peekable();
    if formats.peek().is_some() || revised.is_some() {
        let revisions = saved
            .list_changes(BODY)
            .map_err(|_| mismatch("the saved revisions cannot be read", Some(part), None))?;
        let marks = revisions.iter().filter_map(|change| {
            let kind = match change.kind {
                crate::queries::ChangeKind::ParagraphMarkInsertion => Whole::Insertion,
                crate::queries::ChangeKind::ParagraphMarkDeletion => Whole::Deletion,
                _ => return None,
            };
            Some((kind, &change.revision_id, &change.author, &change.date))
        });
        let mut planned = expected
            .paragraphs
            .iter()
            .filter_map(|p| p.mark.zip(p.mark_id));
        for (kind, id, author, date) in marks {
            if planned
                .next()
                .is_none_or(|(whole, number)| kind != whole || *id != number.to_string())
                || author != &expected.author
                || date != &expected.date
            {
                return Err(mismatch(
                    "the saved paragraph marks changed",
                    Some(part),
                    None,
                ));
            }
        }
        if planned.next().is_some() {
            return Err(mismatch(
                "a tracked paragraph mark was lost",
                Some(part),
                None,
            ));
        }
        let reopened = revisions
            .iter()
            .filter(|change| change.kind == crate::queries::ChangeKind::RunPropertiesChanged);
        for change in reopened {
            if formats.next().map(u32::to_string).as_ref() != Some(&change.revision_id)
                || change.author != expected.author
                || change.date != expected.date
            {
                return Err(mismatch(
                    "the saved run revisions changed",
                    Some(part),
                    None,
                ));
            }
        }
        if formats.next().is_some() {
            return Err(mismatch(
                "the saved run revisions changed",
                Some(part),
                None,
            ));
        }
    }
    if accepted.paragraphs.len() != count || rejected.paragraphs.len() != count {
        return Err(mismatch(
            "the saved body has a different number of paragraphs",
            Some(part),
            None,
        ));
    }
    if revised.is_some() {
        let txn = saved.yrs_doc().transact();
        let story = story_ref(&txn, BODY)
            .map_err(|_| mismatch("the saved body cannot be read", Some(part), None))?;
        let chunks = saved.chunk_snapshot(BODY, &story, &txn);
        for (view, removed) in [
            (EditTextView::Accepted, Whole::Deletion),
            (EditTextView::Original, Whole::Insertion),
        ] {
            let projection = story_read_projection(&txn, &chunks, view);
            for (index, paragraph) in accepted.paragraphs.iter().enumerate() {
                let planned = changed.get(&index).and_then(|(p, _)| p.mark);
                if projection.joined_pilcrows.contains(&paragraph.pilcrow)
                    != (planned == Some(removed))
                {
                    return Err(mismatch(
                        "the saved paragraph marks join different paragraphs than planned",
                        Some(part),
                        None,
                    ));
                }
            }
        }
    }
    let mut originals = source_view.paragraphs.iter();
    let mut wanted = revised.as_ref().map(|(_, view)| view.paragraphs.iter());
    let mut old_blocks = Vec::new();
    let mut new_blocks = Vec::new();
    let mut joined_properties = None;
    for index in 0..count {
        let (now, then) = (&accepted.paragraphs[index], &rejected.paragraphs[index]);
        let whole = changed.get(&index).and_then(|(p, _)| p.whole);
        let fail = |message: &str| {
            mismatch(
                message,
                Some(part),
                changed
                    .get(&index)
                    .map(|(paragraph, _)| paragraph.path.clone()),
            )
        };
        let tracked = changed.get(&index).and_then(|(p, _)| p.mark);
        let (blocks, properties) = frame(&saved, now, tracked);
        if tracked.is_none()
            && let Some(expected) = joined_properties.take()
            && properties != expected
        {
            return Err(fail("a joined paragraph has different properties"));
        }
        old_blocks.extend(blocks.iter().cloned());
        new_blocks.extend(blocks);
        let before = if whole == Some(Whole::Insertion) {
            // As in a split, the paragraph in front of a trailing addition keeps its id.
            if source_id(&saved, now).is_some() {
                return Err(fail("an inserted paragraph acquired a source id"));
            }
            if !then.text.is_empty() || !then.atoms.is_empty() {
                return Err(fail("rejecting an inserted paragraph leaves content"));
            }
            None
        } else {
            let before = originals
                .next()
                .ok_or_else(|| fail("an original paragraph was lost"))?;
            if then.text != before.text || then.atoms != before.atoms {
                return Err(fail(
                    "rejecting every change does not restore the original text",
                ));
            }
            if source_id(&saved, now) != source_id(&source, before) {
                return Err(fail("a paragraph's id changed"));
            }
            let (leading, mark) = frame(&source, before, None);
            if tracked == Some(Whole::Insertion) {
                joined_properties = Some(mark);
            } else if mark != properties {
                return Err(fail("a paragraph's original properties changed"));
            }
            if leading != old_blocks {
                return Err(fail(
                    "a paragraph's properties or surrounding blocks changed",
                ));
            }
            old_blocks.clear();
            Some(before)
        };
        if whole != Some(Whole::Deletion)
            && let (Some((doc, _)), Some(wanted)) = (&revised, &mut wanted)
        {
            let after = wanted
                .next()
                .ok_or_else(|| fail("an extra revised paragraph appeared"))?;
            let (leading, mark) = frame(doc, after, None);
            if tracked == Some(Whole::Deletion) {
                joined_properties = Some(mark);
            } else if mark != properties {
                return Err(fail("a paragraph's revised properties changed"));
            }
            if leading != new_blocks || after.text != now.text || after.atoms != now.atoms {
                return Err(fail(
                    "accepting changes does not restore the revised paragraph",
                ));
            }
            new_blocks.clear();
        }
        let Some((paragraph, span)) = changed.get(&index) else {
            if before.is_none_or(|p| now.text != p.text) || now.has_revisions() {
                return Err(fail("an unchanged paragraph changed"));
            }
            continue;
        };
        if now.text != paragraph.revised_text || now.atoms != paragraph.revised_atoms {
            return Err(fail(
                "accepting every change does not give the revised text",
            ));
        }
        if text::unit_attrs(&saved, BODY, now)
            .iter()
            .map(comparable)
            .ne(paragraph.revised_attrs.iter().map(String::as_str))
        {
            return Err(fail(
                "accepting every change does not give the revised formatting",
            ));
        }
        let restored = text::unit_attrs(&saved, BODY, then);
        let original = before
            .map(|p| text::unit_attrs(&source, BODY, p))
            .unwrap_or_default();
        if restored.len() != original.len()
            || !restored
                .iter()
                .zip(&original)
                .all(|(a, b)| restores_attrs(a, b))
        {
            return Err(fail(
                "rejecting every change does not restore the original formatting",
            ));
        }
        let (inserted, insertions) = stamped(&saved, now, INS);
        let (deleted, deletions) = stamped(&saved, then, DEL);
        let expected_ranges = |pick: fn(&Hunk) -> Range<u32>| -> Vec<Range<u32>> {
            paragraph
                .hunks
                .iter()
                .map(pick)
                .filter(|range| !range.is_empty())
                .collect()
        };
        if inserted != expected_ranges(|hunk| hunk.revised.clone())
            || deleted != expected_ranges(|hunk| hunk.original.clone())
        {
            return Err(fail("the tracked changes cover other text than planned"));
        }
        if insertions.iter().chain(&deletions).any(|revision| {
            revision_field(revision, "author") != Some(expected.author.as_str())
                || revision_field(revision, "date") != Some(expected.date.as_str())
        }) {
            return Err(fail("a tracked change is not attributed to the comparison"));
        }
        let fragment = package::parse(output_xml[(*span).clone()].as_bytes(), part);
        let Some(root) = fragment.as_ref().and_then(|document| document.root()) else {
            return Err(fail("a changed paragraph cannot be read"));
        };
        let mut found = Vec::new();
        let mut formats = Vec::new();
        serialized_revisions(
            root,
            &expected.author,
            &expected.date,
            &mut found,
            &mut formats,
        )
        .map_err(|message| fail(&message))?;
        if formats != paragraph.format_ids {
            return Err(fail(
                "the run formatting revisions differ from the planned ids",
            ));
        }
        let mark = resolve::tracked_mark(root);
        if mark.is_some() != paragraph.mark.is_some()
            || (paragraph.whole.is_some() && root.has_child("w", "r"))
        {
            return Err(fail("a paragraph revision was misplaced"));
        }
        if let Some(kind) = paragraph.mark {
            if paragraph.mark_id.is_none()
                || found.first() != Some(&(kind == Whole::Insertion, paragraph.mark_id))
                || mark.is_none_or(|m| m.matches_name("w", "ins") != (kind == Whole::Insertion))
            {
                return Err(fail("the paragraph mark differs from the planned revision"));
            }
            found.remove(0);
        }
        let mut serialized: Vec<(bool, Option<u32>)> = found;
        serialized.sort_unstable();
        let mut planned: Vec<(bool, Option<u32>)> = expected
            .change_ids
            .get(paragraph.changes.clone())
            .ok_or_else(|| fail("a planned revision id is missing"))?
            .iter()
            .flat_map(|ids| {
                ids.deletion
                    .map(|id| (false, Some(id)))
                    .into_iter()
                    .chain(ids.insertion.map(|id| (true, Some(id))))
            })
            .collect();
        planned.sort_unstable();
        if serialized != planned {
            return Err(fail(
                "the serialized revisions do not carry their planned ids",
            ));
        }
    }
    if joined_properties.is_some()
        || originals.next().is_some()
        || wanted.is_some_and(|mut rest| rest.next().is_some())
    {
        return Err(mismatch("a body paragraph was lost", Some(part), None));
    }
    Ok(())
}
