//! The paragraph ID plan a save carries: IDs for source paragraphs outside
//! the edited stories, applied by occurrence to serialized parts, and parts
//! written as their source bytes with only paragraph IDs patched in place.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::paragraph_identity::{
    paragraph_id_attributes, paragraph_occurrences, parse_paragraph_id,
    patch_paragraph_id_references, patch_paragraph_ids,
};
use crate::xml::ParseError;

crate::json::pairs! { IdList of IdPair (u32, String) }
crate::json::pairs! { OpenedList of OpenedPair (String, Option<String>) }
crate::json::pairs! { NameLists of StoryNames (Option<String>, Vec<Option<String>>) }
crate::json::pairs! { WatermarkList of WatermarkPair (String, Option<crate::vml::Watermark>) }

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13ParagraphIds {
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub removed_comment_ids: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub section_edits: Option<super::section_patch::SectionEdits>,
    /// IDs of source paragraphs by part and occurrence, applied to the parts
    /// this save serializes.
    #[serde(default)]
    pub assignments: Vec<S13ParagraphId>,
    /// Parts written as their source bytes with only paragraph IDs patched.
    #[serde(default)]
    pub patched_parts: Vec<S13PatchedPart>,
    /// Story parts written as their source bytes with only some paragraphs re-serialized.
    #[serde(default)]
    pub spliced_parts: Vec<S13SplicedPart>,
    /// Parts written from the model, whose changes are all run formatting: each is kept as its
    /// source instead when the written XML would drop structure.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub whole_parts: Vec<S13WholePart>,
    /// The paragraphs an edit changed or removed in parts with no splice plan: structure a whole
    /// write loses from them is the edit's, and only what it loses elsewhere is reported.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub touched_parts: Vec<S13TouchedPart>,
    /// New page numbers, written into the source before this save reads it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_numbers: Option<super::page_numbers::S13PageNumbers>,
    /// The text watermark each header of the opened file had, by relationship id, for a save over
    /// the file of an earlier one.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "WatermarkList")]
    pub opened_watermarks: Vec<(String, Option<crate::vml::Watermark>)>,
    /// The parts that the [`super::FieldOrigins`] of the paragraphs name, as they were opened, for a
    /// save over the file of an earlier one. Without its text a part is the one of the source.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "OpenedList")]
    pub opened_fields: Vec<(String, Option<String>)>,
}

/// Which units of a source paragraph the story still holds, and where they stand now.
#[doc(hidden)]
#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13StayedUnits {
    pub ordinal: u32,
    /// How many units the paragraph was opened with.
    pub width: u32,
    pub runs: Vec<S13StayedRun>,
    /// Whether it goes on behind the paragraph that stood ahead of it.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub joined_ahead: bool,
    /// Whether the paragraph that stood behind it goes on in it.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub joined_behind: bool,
    /// Whether somebody decided on its mark that it goes, where the mark had to stay.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub went: bool,
    /// Whether this is known for the markers beside passages alone: nothing is put back by it.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub markers_only: bool,
    /// Whether one person has the document open, and all changes the paragraph showed are decided.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub decided: bool,
}

impl S13StayedUnits {
    /// Whether nothing of the paragraph went to another one and none was joined to it.
    pub(crate) fn alone(&self) -> bool {
        let own = S13WrittenParagraph::Source(self.ordinal);
        !self.joined_ahead
            && !self.joined_behind
            && self.runs.iter().all(|run| run.paragraph == own)
    }

    /// The paragraphs its units stand in, and the one that is its own.
    pub(crate) fn paragraphs(&self) -> impl Iterator<Item = S13WrittenParagraph> {
        let own = S13WrittenParagraph::Source(self.ordinal);
        self.runs.iter().map(|run| run.paragraph).chain([own])
    }
}

/// The units `from..to` of a source paragraph, side by side at `at` in a paragraph this save
/// writes, which holds `width` units.
#[doc(hidden)]
#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13StayedRun {
    pub from: u32,
    pub to: u32,
    pub at: u32,
    pub width: u32,
    pub paragraph: S13WrittenParagraph,
}

/// A paragraph a save writes: by its `sourceOrdinal`, or by its place in
/// [`S13SplicedPart::inserted`].
#[doc(hidden)]
#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Hash, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
#[hyperfly(tag = "$is", content = "$of")]
pub enum S13WrittenParagraph {
    Source(u32),
    Inserted(u32),
}

/// A part of [`S13ParagraphIds::touched_parts`], with the ordinals of those paragraphs.
#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13TouchedPart {
    pub part: String,
    pub touched: Vec<u32>,
    /// `(ordinal, ID)` of each paragraph with a tracked change that nobody edited, by the ID this
    /// save writes for it.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "IdList")]
    pub unedited: Vec<(u32, String)>,
    /// What the shared document says of the paragraphs in `touched` that hold a tracked change.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub lines: Option<S13EditedLines>,
    /// The part as it was opened, whose paragraphs `unedited` and `lines` name, for a save over the
    /// file of an earlier one.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub opened: Option<String>,
    /// What `unedited` and `lines` call the paragraphs written without an ID, in the order they are
    /// written, under the note they stand in; `None` is one with an ID, and those in text boxes
    /// are left out.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "NameLists")]
    pub names: Vec<(Option<String>, Vec<Option<String>>)>,
}

/// The units left of edited paragraphs, in a part written without a plan for each paragraph.
#[doc(hidden)]
#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13EditedLines {
    pub stayed: Vec<S13StayedUnits>,
    /// `(ordinal, ID)` of each source paragraph `stayed` names, by the ID it is written with.
    #[hyperfly(via = "IdList")]
    pub edited: Vec<(u32, String)>,
    /// The IDs of the added paragraphs `stayed` names by their place here.
    pub made: Vec<String>,
}

/// A part of [`S13ParagraphIds::whole_parts`], with the ordinals of its changed paragraphs.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13WholePart {
    pub part: String,
    /// Lowercase hex SHA-256 of the source the plan was made from: the part is kept only as that.
    pub sha256: String,
    pub changed: Vec<u32>,
}

/// A story part whose model paragraphs each come from one source `w:p`, in source order, or are
/// new: it is written as its source XML with only the paragraphs that changed, or whose written
/// XML no longer agrees with their source on comments, revisions, notes or relationships,
/// replaced, the removed ones dropped and the new ones inserted.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13SplicedPart {
    pub part: String,
    /// Lowercase hex SHA-256 of the source part the ordinals address.
    pub sha256: String,
    /// The `sourceOrdinal` of every model paragraph written from the part.
    #[serde(default)]
    pub paragraphs: Vec<u32>,
    /// Of those, the ones whose content changed since the source was opened.
    #[serde(default)]
    pub changed: Vec<u32>,
    /// Where each model paragraph written without a `sourceOrdinal` goes, in writing order.
    #[serde(default)]
    pub inserted: Vec<S13SpliceAnchor>,
    /// The source paragraphs the model no longer holds.
    #[serde(default)]
    pub removed: Vec<u32>,
    /// `(removed source ordinal, first new session key)` for a cell with one source paragraph.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "IdList")]
    pub replaced: Vec<(u32, String)>,
    /// Edit scripts for changed paragraphs, applied to their source XML instead of
    /// re-serializing them.
    #[serde(default)]
    pub paragraph_patches: Vec<crate::paragraph_patch::ParagraphPatchV1>,
    /// Changed paragraphs no patch can express, written as today.
    #[serde(default)]
    pub legacy_paragraphs: Vec<crate::paragraph_patch::LegacyParagraphV1>,
    #[serde(default)]
    pub table_patches: Vec<S13TablePatch>,
    /// The ordinals among `changed` whose text, embeds and paragraph properties are as in the
    /// source, only their run formatting changed. Such a paragraph is kept as its source bytes
    /// when its written XML would drop structure the source holds.
    #[serde(default)]
    pub format_only: Vec<u32>,
    /// The changed and removed paragraphs that hold a tracked change, or all of a part with a
    /// passage only some may edit, where the shared document says which of their units are left.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub stayed: Vec<S13StayedUnits>,
    /// Where the document says whose each page and column break is.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub breaks: Option<S13ToldBreaks>,
}

/// What a document says of the page and column breaks of a part.
#[doc(hidden)]
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct S13ToldBreaks {
    /// For a paragraph kept as its source the numbers of its own that are gone, and whether each
    /// that now belongs in front of it is a page break.
    #[hyperfly(via = "ToldLines")]
    pub lines: Vec<(u32, Vec<u32>, Vec<bool>)>,
    /// The paragraphs of tables and controls of whose breaks nothing is told, where one of them holds
    /// a break or held one. Those are counted.
    pub counted: Vec<u32>,
}

/// The lines of [`S13ToldBreaks`] for a message, which has no form for a list of three types.
#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
pub struct ToldLines(Vec<ToldLine>);

#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
pub struct ToldLine {
    #[serde(rename = "$0")]
    ordinal: u32,
    #[serde(rename = "$1")]
    gone: Vec<u32>,
    #[serde(rename = "$2")]
    pages: Vec<bool>,
}

impl From<Vec<(u32, Vec<u32>, Vec<bool>)>> for ToldLines {
    fn from(lines: Vec<(u32, Vec<u32>, Vec<bool>)>) -> Self {
        let line = |(ordinal, gone, pages)| ToldLine {
            ordinal,
            gone,
            pages,
        };
        Self(lines.into_iter().map(line).collect())
    }
}

impl From<ToldLines> for Vec<(u32, Vec<u32>, Vec<bool>)> {
    fn from(ToldLines(lines): ToldLines) -> Self {
        let line = |line: ToldLine| (line.ordinal, line.gone, line.pages);
        lines.into_iter().map(line).collect()
    }
}

/// A table of a spliced part whose rows, cells or properties changed.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13TablePatch {
    /// A source paragraph in one of its own cells, not in a table nested in them.
    pub ordinal: u32,
    pub before: Value,
    /// Null when the table was deleted.
    pub after: Value,
    /// Whether the part may be written whole where this table cannot be written alone.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub whole: bool,
    /// Whether whole rows that came or went are all that changed in the part's tables, so that it
    /// keeps its marks when it is written whole.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub row_plan: bool,
}

/// Where a spliced part takes a paragraph its source lacks: right before or right after the
/// source paragraph with this ordinal.
#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
#[hyperfly(tag = "$is", content = "$of")]
pub enum S13SpliceAnchor {
    Before(u32),
    After(u32),
}

impl S13SpliceAnchor {
    pub(crate) fn ordinal(self) -> u32 {
        match self {
            Self::Before(ordinal) | Self::After(ordinal) => ordinal,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13ParagraphId {
    pub part: String,
    pub ordinal: u32,
    pub para_id: String,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13PatchedPart {
    pub part: String,
    /// `[ordinal, paraId]` pairs.
    #[serde(default)]
    #[hyperfly(via = "IdList")]
    pub para_ids: Vec<(u32, String)>,
}

pub(crate) const COMMENTS_PART: &str = "word/comments.xml";
const COMMENT_COMPANIONS: [&str; 2] = ["word/commentsExtended.xml", "word/commentsIds.xml"];

impl S13ParagraphIds {
    pub(crate) fn validate(&self) -> Result<(), ParseError> {
        let values = self.assignments.iter().map(|id| id.para_id.as_str()).chain(
            self.patched_parts
                .iter()
                .flat_map(|part| part.para_ids.iter().map(|(_, id)| id.as_str())),
        );
        for value in values {
            if parse_paragraph_id(value).is_none() {
                return Err(ParseError::Canonical(format!(
                    "S13 package save: {value:?} is not a paragraph ID"
                )));
            }
        }
        Ok(())
    }

    /// Assignments grouped by part.
    pub(crate) fn assignments_by_part(&self) -> HashMap<&str, BTreeMap<u32, String>> {
        let mut parts: HashMap<&str, BTreeMap<u32, String>> = HashMap::new();
        for id in &self.assignments {
            parts
                .entry(id.part.as_str())
                .or_default()
                .insert(id.ordinal, id.para_id.clone());
        }
        parts
    }
}

/// Sets the assigned ID on every model paragraph whose `sourceOrdinal` it
/// names, and patches raw XML carried from the source part at its occurrences.
pub(crate) fn apply_assignments<T: Serialize + hyperfly_core::typed::Typed>(
    node: &mut T,
    ids: &BTreeMap<u32, String>,
) -> Result<(), ParseError> {
    let mut value =
        serde_json::to_value(&*node).map_err(|error| ParseError::Canonical(error.to_string()))?;
    assign(&mut value, ids);
    *node = crate::json::read_model_tree(&value)
        .map_err(|error| ParseError::Canonical(error.to_string()))?;
    Ok(())
}

fn assign(value: &mut Value, ids: &BTreeMap<u32, String>) {
    match value {
        Value::Object(object) => {
            let ordinal = object
                .get("sourceOrdinal")
                .and_then(Value::as_u64)
                .and_then(|ordinal| u32::try_from(ordinal).ok());
            if let Some(ordinal) = ordinal {
                if object.get("type").and_then(Value::as_str) == Some("paragraph") {
                    if let Some(id) = ids.get(&ordinal) {
                        object.insert("paraId".to_owned(), Value::String(id.clone()));
                        object.remove("repeatedParaId");
                    }
                } else {
                    for key in ["xml", "verbatimXml"] {
                        if let Some(Value::String(xml)) = object.get_mut(key) {
                            patch_fragment(xml, ordinal, ids);
                        }
                    }
                }
            }
            for child in object.values_mut() {
                assign(child, ids);
            }
        }
        Value::Array(items) => {
            for item in items {
                assign(item, ids);
            }
        }
        _ => {}
    }
}

fn patch_fragment(xml: &mut String, base: u32, ids: &BTreeMap<u32, String>) {
    let Some(count) = paragraph_occurrences(xml).map(|occurrences| occurrences.len() as u32) else {
        return;
    };
    let local: BTreeMap<u32, String> = ids
        .range(base..base.saturating_add(count))
        .map(|(ordinal, id)| (ordinal - base, id.clone()))
        .collect();
    if !local.is_empty()
        && let Some(patched) = patch_paragraph_ids(xml, &local, false)
    {
        *xml = patched;
    }
}

/// Every valid paragraph ID a model subtree carries, raw XML included.
pub(crate) fn model_paragraph_ids<T: Serialize>(node: &T, ids: &mut BTreeSet<u32>) {
    if let Ok(value) = serde_json::to_value(node) {
        collect(&value, ids);
    }
}

fn collect(value: &Value, ids: &mut BTreeSet<u32>) {
    match value {
        Value::Object(object) => {
            for (key, child) in object {
                match (key.as_str(), child) {
                    ("paraId", Value::String(id)) => ids.extend(parse_paragraph_id(id)),
                    ("xml" | "verbatimXml", Value::String(xml)) => {
                        ids.extend(
                            paragraph_occurrences(xml)
                                .unwrap_or_default()
                                .iter()
                                .filter_map(|occurrence| occurrence.para_id.as_deref())
                                .filter_map(parse_paragraph_id),
                        );
                    }
                    _ => collect(child, ids),
                }
            }
        }
        Value::Array(items) => items.iter().for_each(|item| collect(item, ids)),
        _ => {}
    }
}

/// The source part with only the planned paragraph IDs patched in place.
pub(crate) fn patch_part(original: &[u8], ids: &[(u32, String)]) -> Option<Vec<u8>> {
    let xml = std::str::from_utf8(original).ok()?;
    let patches: BTreeMap<u32, String> = ids.iter().cloned().collect();
    patch_paragraph_ids(xml, &patches, true).map(String::into_bytes)
}

/// The comment parts with patched paragraph IDs, the companion references to
/// a changed ID renamed alongside. `None` when a changed ID the companions
/// reference is not unique among the comment paragraphs, so the reference
/// would be ambiguous.
pub(crate) fn patch_comment_parts(
    comments: &[u8],
    companions: &[(&'static str, Option<&[u8]>)],
    ids: &[(u32, String)],
) -> Option<Vec<(&'static str, Vec<u8>)>> {
    let xml = std::str::from_utf8(comments).ok()?;
    let occurrences = paragraph_occurrences(xml)?;
    let mut counts: HashMap<u32, usize> = HashMap::new();
    for id in occurrences
        .iter()
        .filter_map(|occurrence| occurrence.para_id.as_deref())
        .filter_map(parse_paragraph_id)
    {
        *counts.entry(id).or_default() += 1;
    }
    let referenced: BTreeSet<u32> = companions
        .iter()
        .filter_map(|(_, bytes)| *bytes)
        .flat_map(paragraph_id_attributes)
        .collect();
    let mut renames = HashMap::new();
    for (ordinal, id) in ids {
        let old = occurrences
            .get(*ordinal as usize)?
            .para_id
            .as_deref()
            .and_then(parse_paragraph_id);
        if let Some(old) = old
            && parse_paragraph_id(id) != Some(old)
            && referenced.contains(&old)
        {
            if counts.get(&old) != Some(&1) {
                return None;
            }
            renames.insert(old, id.clone());
        }
    }
    let mut parts = vec![(COMMENTS_PART, patch_part(comments, ids)?)];
    for (path, bytes) in companions {
        if let Some(bytes) = bytes {
            let patched =
                patch_paragraph_id_references(std::str::from_utf8(bytes).ok()?, &renames)?;
            if patched.as_bytes() != *bytes {
                parts.push((*path, patched.into_bytes()));
            }
        }
    }
    Some(parts)
}

pub(crate) fn comment_companions() -> [&'static str; 2] {
    COMMENT_COMPANIONS
}
