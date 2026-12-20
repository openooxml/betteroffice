mod drawing;
pub mod language;
mod lower;
mod properties;
mod text;
mod verify;

#[cfg(test)]
mod inherited_tests;
#[cfg(test)]
mod language_tests;
#[cfg(test)]
mod tests;

#[cfg(test)]
mod work {
    use std::cell::Cell;

    thread_local! {
        static WORK: Cell<u64> = const { Cell::new(0) };
    }

    pub(super) fn add(amount: usize) {
        WORK.with(|work| work.set(work.get() + amount as u64));
    }

    pub(super) fn reset() {
        WORK.with(|work| work.set(0));
    }

    pub(super) fn get() -> u64 {
        WORK.with(Cell::get)
    }
}

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::sync::OnceLock;

use serde_json::Value;

use crate::paragraph_identity::tags;
use crate::paragraph_patch::{
    AttrDeltaV1, Attrs, ParagraphPatchError, ParagraphPatchV1, PatchErrorCode, SlotV1, UnitV1,
    result_sha256, unit_sha256,
};

pub(crate) struct PatchContext {
    pub part: String,
    pub namespaces: BTreeMap<String, String>,
    pub package_depth: usize,
}

impl PatchContext {
    #[cfg(test)]
    fn word_document() -> Self {
        Self {
            part: "word/document.xml".to_owned(),
            namespaces: BTreeMap::from([("w".to_owned(), lower::WORD.to_owned())]),
            package_depth: 0,
        }
    }
}

/// The namespace bindings in scope at any offset of one part, read in one pass over its tags.
pub(crate) struct NamespaceScopes {
    /// Each scope as its parent and the bindings its element declares; scope 0 is the empty
    /// root. Holding only the declarations keeps the index as large as the declarations in the
    /// part, however many elements redeclare a namespace.
    scopes: Vec<(usize, Vec<(String, String)>)>,
    changes: Vec<(usize, usize)>,
}

impl NamespaceScopes {
    pub(crate) fn new(source: &str) -> Self {
        let mut scopes = vec![(0, Vec::new())];
        let mut changes = Vec::new();
        let mut open = vec![0];
        for tag in tags(source).unwrap_or_default() {
            let before = open.last().copied().unwrap_or(0);
            if tag.end {
                open.pop();
            } else if !tag.empty {
                let declared: Vec<(String, String)> = tag
                    .attributes
                    .into_iter()
                    .filter_map(|(name, range)| {
                        let prefix = name
                            .strip_prefix("xmlns:")
                            .or_else(|| (name == "xmlns").then_some(""))?;
                        let value = lower::decode(&source[range]).ok()?;
                        Some((prefix.to_owned(), value))
                    })
                    .collect();
                if declared.is_empty() {
                    open.push(before);
                } else {
                    scopes.push((before, declared));
                    open.push(scopes.len() - 1);
                }
            }
            let after = open.last().copied().unwrap_or(0);
            if after != before {
                changes.push((tag.range.start, after));
            }
        }
        Self { scopes, changes }
    }

    pub(crate) fn context(&self, part: &str, offset: usize) -> PatchContext {
        let passed = self.changes.partition_point(|(start, _)| *start < offset);
        let mut scope = passed.checked_sub(1).map_or(0, |at| self.changes[at].1);
        let mut chain = Vec::new();
        while scope != 0 {
            chain.push(scope);
            scope = self.scopes[scope].0;
        }
        let mut namespaces = BTreeMap::new();
        for scope in chain.into_iter().rev() {
            for (prefix, value) in &self.scopes[scope].1 {
                namespaces.insert(prefix.clone(), value.clone());
            }
        }
        PatchContext {
            part: part.to_owned(),
            namespaces,
            package_depth: 0,
        }
    }

    #[cfg(test)]
    fn declared_bytes(&self) -> usize {
        self.scopes
            .iter()
            .flat_map(|(_, declared)| declared)
            .map(|(prefix, value)| prefix.len() + value.len())
            .sum()
    }
}

pub(super) struct Failure {
    code: PatchErrorCode,
    detail: String,
}

impl Failure {
    fn new(code: PatchErrorCode, detail: impl Into<String>) -> Self {
        let mut detail = detail.into();
        if code.is_unsupported()
            && ![
                "restyle:",
                "field:",
                "tc:",
                "drawing:",
                "sdt:",
                "math:",
                "key:",
                "hyperlink:",
                "marker:",
                "ambiguous:",
            ]
            .iter()
            .any(|prefix| detail.starts_with(prefix))
        {
            detail = format!("ambiguous: {detail}");
        }
        Self { code, detail }
    }

    fn structure(detail: impl Into<String>) -> Self {
        Self::new(PatchErrorCode::UnsupportedStructure, detail)
    }
}

pub(crate) fn patch_paragraph_v1(
    source_paragraph: &str,
    patch: &ParagraphPatchV1,
    context: &PatchContext,
    boundary_bookmark: bool,
) -> Result<String, ParagraphPatchError> {
    patch_inner(source_paragraph, patch, context, None, boundary_bookmark).map_err(|failure| {
        ParagraphPatchError {
            part: context.part.clone(),
            ordinal: Some(patch.ordinal),
            code: failure.code,
            detail: failure.detail,
        }
    })
}

#[doc(hidden)]
pub struct ParagraphPatchSource {
    xml: String,
    scopes: OnceLock<NamespaceScopes>,
}

impl ParagraphPatchSource {
    pub fn new(xml: String) -> Self {
        Self {
            xml,
            scopes: OnceLock::new(),
        }
    }

    pub fn as_str(&self) -> &str {
        &self.xml
    }

    pub fn paragraph_xml(&self, start: usize) -> Option<&str> {
        let paragraph = self.xml.get(start..)?;
        Some(&paragraph[super::s13::element_span(paragraph, &[])?])
    }

    pub fn base_preserving_more_runs(
        &self,
        start: usize,
        base: &ParagraphPatchV1,
        recorded: &ParagraphPatchV1,
        depth: usize,
    ) -> Option<String> {
        if base.result_sha256 != recorded.result_sha256 {
            return None;
        }
        let source = self.paragraph_xml(start)?;
        let mut context = self
            .scopes
            .get_or_init(|| NamespaceScopes::new(&self.xml))
            .context("", start);
        context.package_depth = depth;
        let (base_xml, base) = preview(source, base, &context)?;
        let Some((_, recorded)) = preview(source, recorded, &context) else {
            return Some(base_xml);
        };
        if base.kept.len() <= recorded.kept.len()
            || !base.kept.is_superset(&recorded.kept)
            || base.cell_runs.len() != recorded.cell_runs.len()
            || base.enclosing_markup != recorded.enclosing_markup
        {
            return None;
        }
        let mut previous_pair = None;
        for (&base_run, &recorded_run) in base.cell_runs.iter().zip(&recorded.cell_runs) {
            if previous_pair.replace((base_run, recorded_run)) == Some((base_run, recorded_run)) {
                continue;
            }
            if base.run_properties[base_run] != recorded.run_properties[recorded_run] {
                return None;
            }
        }
        Some(base_xml)
    }
}

struct Preview {
    kept: BTreeSet<usize>,
    cell_runs: Vec<usize>,
    run_properties: Vec<String>,
    enclosing_markup: Vec<(Range<usize>, String)>,
}

fn preview(
    source: &str,
    patch: &ParagraphPatchV1,
    context: &PatchContext,
) -> Option<(String, Preview)> {
    let mut preview = None;
    let output = patch_inner(source, patch, context, Some(&mut preview), false).ok()?;
    Some((output, preview?))
}

impl Preview {
    fn new(
        source: &str,
        before: &lower::Lowered,
        output: &str,
        after: &lower::Lowered,
        patch: &ParagraphPatchV1,
    ) -> Option<Self> {
        if before.xml.nodes.iter().any(|node| {
            node.namespace == lower::WORD
                && match node.local.as_str() {
                    "proofErr" | "smartTag" => true,
                    "r" => node
                        .attributes
                        .iter()
                        .any(|attribute| !attribute.identifier && !attribute.run_revision),
                    "t" => node
                        .attributes
                        .iter()
                        .any(|attribute| !attribute.identifier && attribute.name != "xml:space"),
                    _ => false,
                }
        }) {
            return None;
        }
        let mut edits = patch.text_edits.iter().peekable();
        let mut shift = 0;
        let kept = before
            .runs
            .iter()
            .enumerate()
            .filter_map(|(original, run)| {
                while let Some(edit) = edits.next_if(|edit| edit.to <= run.from) {
                    let inserted = edit
                        .insert
                        .iter()
                        .map(|insert| insert.text.encode_utf16().count() as i64)
                        .sum::<i64>();
                    shift += inserted - i64::from(edit.to - edit.from);
                }
                if run.from == run.to || edits.peek().is_some_and(|edit| edit.from < run.to) {
                    return None;
                }
                let from = u32::try_from(i64::from(run.from) + shift).ok()?;
                let to = from.checked_add(run.to - run.from)?;
                let at = after.runs.partition_point(|candidate| candidate.to <= from);
                let candidate = after.runs.get(at)?;
                (candidate.from == from
                    && candidate.to == to
                    && source[before.xml.nodes[run.node].span.clone()]
                        == output[after.xml.nodes[candidate.node].span.clone()])
                .then_some(original)
            })
            .collect();
        let cell_at = |byte| after.cells.partition_point(|cell| cell.raw.start < byte);
        let enclosing_markup = after
            .xml
            .nodes
            .iter()
            .skip(1)
            .filter_map(|node| {
                if (node.word("r") || node.word("t"))
                    && !node.attributes.iter().any(|attribute| attribute.identifier)
                {
                    return None;
                }
                let from = cell_at(node.span.start);
                let to = cell_at(node.span.end);
                (from < to || node.is_range_marker())
                    .then(|| (from..to, output[node.open.clone()].to_owned()))
            })
            .collect();
        Some(Self {
            kept,
            cell_runs: after.cells.iter().map(|cell| cell.run).collect(),
            run_properties: after
                .runs
                .iter()
                .map(|run| {
                    run.properties
                        .map(|at| output[after.xml.nodes[at].span.clone()].to_owned())
                        .unwrap_or_default()
                })
                .collect(),
            enclosing_markup,
        })
    }
}

fn patch_inner(
    source: &str,
    patch: &ParagraphPatchV1,
    context: &PatchContext,
    preview: Option<&mut Option<Preview>>,
    boundary_bookmark: bool,
) -> Result<String, Failure> {
    let mut lowered = lower::lower(
        source,
        context,
        &patch.seed.units,
        properties::language_only(patch),
    )?;
    drawing::bind(source, &lowered, &patch.seed.units, context.package_depth)?;
    drawing::validate_edits(source, &lowered, patch, context.package_depth)?;
    let source_units: Vec<_> = lowered.cells.iter().map(|cell| cell.unit.clone()).collect();
    if !same_content(&source_units, &patch.seed.units)
        || unit_sha256(&patch.seed.units) != patch.seed.unit_sha256
    {
        return Err(Failure::new(
            PatchErrorCode::SeedMismatch,
            "source units differ from seed",
        ));
    }
    verify::markers(
        source,
        &lowered,
        &patch.seed.properties,
        PatchErrorCode::SeedMismatch,
    )?;
    unchanged_inheritance(patch, &lowered.xml)?;
    verify::seed(source, &lowered, &patch.seed.units, &patch.seed.properties)?;
    for (cell, unit) in lowered.cells.iter_mut().zip(flatten(&patch.seed.units)) {
        cell.unit = unit;
    }
    if boundary_bookmark {
        verify_boundary_bookmark(source, &lowered, patch)?;
    }
    let (mut output, units) = text::write(source, &lowered, patch, boundary_bookmark)?;
    let mut properties = patch.seed.properties.clone();
    apply_deltas(&mut properties, &patch.para_deltas)?;
    if !boundary_bookmark {
        shift_markers(&mut properties, &patch.text_edits)?;
    } else {
        let end = properties
            .get_mut("bookmarks")
            .and_then(|markers| markers.get_mut(1))
            .ok_or_else(|| Failure::structure("marker: missing bookmark end"))?;
        if end["offset"] != 0 {
            let length = units.iter().try_fold(0u32, |length, unit| {
                let UnitV1::Text { text, .. } = unit else {
                    return None;
                };
                length.checked_add(u32::try_from(text.encode_utf16().count()).ok()?)
            });
            let length =
                length.ok_or_else(|| Failure::structure("marker: invalid result length"))?;
            end["offset"] = serde_json::json!(length);
        }
    }
    if !patch.para_deltas.is_empty() {
        let xml = lower::Xml::parse(&output, &context.namespaces)?;
        let ppr = xml.child(0, "pPr")?;
        let original = ppr.map_or("", |at| &output[xml.nodes[at].span.clone()]);
        let replacement = properties::paragraph_properties(
            original,
            &patch.para_deltas,
            &patch.para_inherit,
            &properties,
            &patch.seed.inherit.paragraph,
            patch.inheritance.is_current(),
        )?;
        output = if let Some(at) = ppr {
            apply_bytes(&output, vec![(xml.nodes[at].span.clone(), replacement)])?
        } else {
            insert_into_root(&output, &xml.nodes[0], &replacement, true)?
        };
    }
    if result_sha256(&units, &properties) != patch.result_sha256 {
        return Err(Failure::new(
            PatchErrorCode::ResultMismatch,
            "result digest differs from plan",
        ));
    }
    let verified = lower::lower(&output, context, &units, properties::language_only(patch))?;
    drawing::bind(&output, &verified, &units, context.package_depth)?;
    verify::visible_text(source, &lowered, &patch.text_edits, &output, &verified)?;
    verify::markers(
        &output,
        &verified,
        &properties,
        PatchErrorCode::ResultMismatch,
    )?;
    if let Some(preview) = preview {
        *preview = Preview::new(source, &lowered, &output, &verified, patch);
    }
    let actual: Vec<_> = verified.cells.into_iter().map(|cell| cell.unit).collect();
    if !same_content(&actual, &units) {
        return Err(Failure::new(
            PatchErrorCode::ResultMismatch,
            "written units differ from result",
        ));
    }
    Ok(output)
}

fn unchanged_inheritance(patch: &ParagraphPatchV1, xml: &lower::Xml) -> Result<(), Failure> {
    let restyle = || Failure::structure("restyle: style or inheritance changed");
    let style_delta = |deltas: &[AttrDeltaV1], keys: &[&str]| {
        deltas.iter().any(|delta| {
            delta
                .path
                .first()
                .is_some_and(|key| keys.contains(&key.as_str()))
        })
    };
    let style_only = matches!(patch.para_deltas.as_slice(), [delta]
        if delta.path == ["pStyle"])
        && patch.text_edits.is_empty()
        && patch.run_edits.is_empty()
        && match patch.seed.properties.get("numPr") {
            None => {
                !patch.seed.inherit.paragraph.contains_key("numPr")
                    && !patch.para_inherit.contains_key("numPr")
            }
            Some(Value::Object(_)) => match xml.child(0, "pPr")? {
                Some(ppr) => xml.child(ppr, "numPr")?.is_some(),
                None => false,
            },
            _ => false,
        };
    let paragraph_restyle = style_delta(&patch.para_deltas, &["pStyle"])
        && !style_delta(&patch.para_deltas, &["styleId", "numPr"])
        && (style_only
            || patch.para_inherit != patch.seed.inherit.paragraph
            || patch.mark_inherit != patch.seed.inherit.paragraph_mark
            || patch
                .run_edits
                .iter()
                .zip(patch.seed.inherit.runs.iter())
                .any(|(edit, inherit)| edit.inherit != *inherit));
    if style_delta(&patch.para_deltas, &["styleId", "numPr"])
        || (style_delta(&patch.para_deltas, &["pStyle"]) && !paragraph_restyle)
        || (!paragraph_restyle
            && (patch.para_inherit != patch.seed.inherit.paragraph
                || patch.mark_inherit != patch.seed.inherit.paragraph_mark))
        || (!patch.seed.inherit.runs.is_empty()
            && patch.seed.inherit.runs.len() != patch.seed.units.len())
    {
        return Err(restyle());
    }
    let empty = Attrs::new();
    let mut offset = 0;
    let runs: Vec<_> = patch
        .seed
        .units
        .iter()
        .enumerate()
        .map(|(at, unit)| {
            let from = offset;
            offset += match unit {
                UnitV1::Text { text, .. } => text.encode_utf16().count() as u32,
                UnitV1::Atom { .. } => 1,
            };
            let inherit = patch.seed.inherit.runs.get(at).unwrap_or(&empty);
            (from, offset, unit_attrs(unit), inherit)
        })
        .collect();
    for edit in &patch.run_edits {
        if style_delta(&edit.deltas, &["runStyle", "styleId"])
            || runs.iter().any(|(from, to, attrs, inherit)| {
                *from < edit.to
                    && edit.from < *to
                    && ((edit.inherit != **inherit && !paragraph_restyle)
                        || edit.target.get("runStyle") != attrs.get("runStyle"))
            })
        {
            return Err(restyle());
        }
    }
    let mut mark_attrs = Attrs::new();
    if let Some(style) = patch
        .seed
        .properties
        .get("defaultTextFormatting")
        .or_else(|| patch.seed.inherit.paragraph.get("defaultTextFormatting"))
        .and_then(|formatting| formatting.get("styleId"))
    {
        mark_attrs.insert(
            "runStyle".to_owned(),
            serde_json::json!({ "styleId": style }),
        );
    }
    for edit in &patch.text_edits {
        let (attrs, inherit) = match edit.donor {
            crate::paragraph_patch::DonorV1::At { at } => runs
                .iter()
                .find(|(from, to, _, _)| *from <= at && at < *to)
                .map_or((&empty, &empty), |(_, _, attrs, inherit)| {
                    (*attrs, *inherit)
                }),
            crate::paragraph_patch::DonorV1::Pilcrow => {
                (&mark_attrs, &patch.seed.inherit.paragraph_mark)
            }
        };
        if edit.insert.iter().any(|insert| {
            (!paragraph_restyle && insert.inherit != *inherit)
                || insert.attrs.get("runStyle") != attrs.get("runStyle")
        }) {
            return Err(restyle());
        }
    }
    Ok(())
}

fn verify_boundary_bookmark(
    source: &str,
    lowered: &lower::Lowered,
    patch: &ParagraphPatchV1,
) -> Result<(), Failure> {
    let failure = || Failure::structure("marker: expected one boundary bookmark");
    let pair = patch.seed.properties.get("bookmarks").ok_or_else(failure)?;
    let collapsed = pair[1]["offset"] == 0;
    let nodes = &lowered.xml.nodes;
    let children = &nodes[0].children[usize::from(lowered.ppr.is_some())..];
    let (first, rest) = children.split_first().ok_or_else(failure)?;
    let (last, runs) = if collapsed {
        rest.split_first()
    } else {
        rest.split_last()
    }
    .ok_or_else(failure)?;
    let start = &nodes[*first];
    let end = &nodes[*last];
    let [UnitV1::Text { attrs, .. }, tail @ ..] = patch.seed.units.as_slice() else {
        return Err(failure());
    };
    let id = pair[0]["id"]
        .as_u64()
        .filter(|&id| id <= i32::MAX as u64)
        .ok_or_else(failure)?
        .to_string();
    let deleted = matches!(patch.text_edits.as_slice(), [edit]
        if edit.from == 0 && edit.to == lowered.len && edit.insert.is_empty());
    if lowered.len == 0
        || lowered.markers != [0, if collapsed { 0 } else { lowered.len }]
        || (!collapsed && !tail.is_empty())
        || tail.iter().any(|unit| match unit {
            UnitV1::Text { attrs: other, .. } => other != attrs,
            UnitV1::Atom { atom_kind, .. } => atom_kind != "break",
        })
        || pair[0]["id"] != pair[1]["id"]
        || pair[0]["name"].as_str().is_none_or(str::is_empty)
        || !lowered.fences.is_empty()
        || patch.seed.properties.contains_key("markers")
        || !patch.para_deltas.is_empty()
        || !patch.run_edits.is_empty()
        || patch.text_edits.is_empty()
        || !start.word("bookmarkStart")
        || !end.word("bookmarkEnd")
        || start.attributes.len() != 2
        || end.attributes.len() != 1
        || start.attr(source, "w:id").as_ref() != Some(&id)
        || end.attr(source, "w:id").as_ref() != Some(&id)
        || (runs.len() != 1
            && (collapsed
                || !matches!(patch.text_edits.as_slice(), [edit]
                    if edit.from > 0 && edit.from == edit.to)))
        || runs.iter().any(|&at| {
            !nodes[at].word("r")
                || nodes[at].children.iter().any(|&child| {
                    let node = &nodes[child];
                    !(node.word("t") || node.word("rPr") || (collapsed && node.word("br")))
                })
        })
        || (!deleted
            && !patch.text_edits.iter().all(|edit| {
                edit.from == edit.to
                    && edit.from < lowered.len
                    && edit
                        .insert
                        .iter()
                        .all(|run| &run.attrs == attrs && valid_xml_text(&run.text))
            }))
    {
        return Err(failure());
    }
    Ok(())
}

fn shift_markers(
    properties: &mut Attrs,
    edits: &[crate::paragraph_patch::TextEditV1],
) -> Result<(), Failure> {
    for key in ["bookmarks", "markers"] {
        let Some(markers) = properties.get_mut(key) else {
            continue;
        };
        let markers = markers
            .as_array_mut()
            .ok_or_else(|| Failure::new(PatchErrorCode::InvalidPlan, format!("invalid {key}")))?;
        for marker in markers {
            let offset = if key == "bookmarks" {
                marker.get_mut("offset")
            } else {
                marker.get_mut(0)
            }
            .ok_or_else(|| Failure::new(PatchErrorCode::InvalidPlan, "missing marker offset"))?;
            let at = offset
                .as_u64()
                .and_then(|at| u32::try_from(at).ok())
                .ok_or_else(|| {
                    Failure::new(PatchErrorCode::InvalidPlan, "invalid marker offset")
                })?;
            let mut shifted = i64::from(at);
            for edit in edits {
                if edit.from <= at && at <= edit.to {
                    return Err(Failure::structure("marker: text edit touches a marker"));
                }
                if edit.to < at {
                    let inserted = edit
                        .insert
                        .iter()
                        .map(|run| run.text.encode_utf16().count())
                        .sum::<usize>();
                    let inserted = i64::try_from(inserted).map_err(|_| {
                        Failure::new(PatchErrorCode::InvalidPlan, "marker offset overflow")
                    })?;
                    shifted = shifted
                        .checked_add(inserted - i64::from(edit.to - edit.from))
                        .ok_or_else(|| {
                            Failure::new(PatchErrorCode::InvalidPlan, "marker offset overflow")
                        })?;
                }
            }
            *offset = serde_json::json!(u32::try_from(shifted).map_err(|_| {
                Failure::new(PatchErrorCode::InvalidPlan, "marker offset overflow")
            })?);
        }
    }
    Ok(())
}

fn same_content(left: &[UnitV1], right: &[UnitV1]) -> bool {
    let left = flatten(left);
    let right = flatten(right);
    left.len() == right.len()
        && left
            .iter()
            .zip(&right)
            .all(|(left, right)| match (left, right) {
                (UnitV1::Text { text: left, .. }, UnitV1::Text { text: right, .. }) => {
                    left == right
                }
                (
                    UnitV1::Atom {
                        atom_kind: left_kind,
                        payload: left,
                        ..
                    },
                    UnitV1::Atom {
                        atom_kind: right_kind,
                        payload: right,
                        ..
                    },
                ) => {
                    left_kind == right_kind
                        && left.len() == right.len()
                        && left.iter().all(|(key, value)| {
                            right.get(key).is_some_and(|right| {
                                value == right
                                    || (value.is_number()
                                        && right.is_number()
                                        && value.as_f64() == right.as_f64())
                            })
                        })
                }
                _ => false,
            })
}

fn flatten(units: &[UnitV1]) -> Vec<UnitV1> {
    let mut result = Vec::new();
    for unit in units {
        match unit {
            UnitV1::Text { text, attrs } => {
                result.extend(text.chars().map(|scalar| UnitV1::Text {
                    text: scalar.to_string(),
                    attrs: attrs.clone(),
                }));
            }
            _ => result.push(unit.clone()),
        }
    }
    result
}

fn unit_attrs(unit: &UnitV1) -> &Attrs {
    match unit {
        UnitV1::Text { attrs, .. } | UnitV1::Atom { attrs, .. } => attrs,
    }
}

fn unit_attrs_mut(unit: &mut UnitV1) -> &mut Attrs {
    match unit {
        UnitV1::Text { attrs, .. } | UnitV1::Atom { attrs, .. } => attrs,
    }
}

fn apply_deltas(attrs: &mut Attrs, deltas: &[AttrDeltaV1]) -> Result<(), Failure> {
    let mut seen: Vec<&[String]> = Vec::new();
    for delta in deltas {
        #[cfg(test)]
        work::add(1);
        if delta.path.is_empty()
            || seen
                .iter()
                .any(|path| path.starts_with(&delta.path) || delta.path.starts_with(path))
        {
            return Err(Failure::new(
                PatchErrorCode::PatchConflict,
                "overlapping property paths",
            ));
        }
        seen.push(&delta.path);
        if path_value(attrs, &delta.path) != properties::slot(&delta.before) {
            return Err(Failure::new(
                PatchErrorCode::PropertyConflict,
                format!("stale property {}", delta.path.join(".")),
            ));
        }
        let first = &delta.path[0];
        if delta.path.len() == 1 {
            match &delta.after {
                SlotV1::Missing => {
                    attrs.remove(first);
                }
                SlotV1::Present { value } => {
                    attrs.insert(first.clone(), value.clone());
                }
            }
        } else {
            let mut value = attrs
                .entry(first.clone())
                .or_insert_with(|| serde_json::json!({}));
            for key in &delta.path[1..delta.path.len() - 1] {
                value = object_mut(value)?
                    .entry(key.clone())
                    .or_insert_with(|| serde_json::json!({}));
            }
            let object = object_mut(value)?;
            let key = delta.path.last().unwrap();
            match &delta.after {
                SlotV1::Missing => {
                    object.remove(key);
                }
                SlotV1::Present { value } => {
                    object.insert(key.clone(), value.clone());
                }
            }
        }
    }
    Ok(())
}

fn object_mut(value: &mut Value) -> Result<&mut serde_json::Map<String, Value>, Failure> {
    value
        .as_object_mut()
        .ok_or_else(|| Failure::new(PatchErrorCode::PropertyConflict, "nonobject property path"))
}

fn path_value<'a>(attrs: &'a Attrs, path: &[String]) -> Option<&'a Value> {
    let mut value = attrs.get(path.first()?)?;
    for key in &path[1..] {
        value = value.get(key)?;
    }
    Some(value)
}

fn attr_deltas(before: &Attrs, after: &Attrs) -> Vec<AttrDeltaV1> {
    let keys: BTreeSet<_> = before.keys().chain(after.keys()).collect();
    let slot = |value: Option<&Value>| match value {
        Some(value) => SlotV1::Present {
            value: value.clone(),
        },
        None => SlotV1::Missing,
    };
    keys.into_iter()
        .filter(|key| before.get(*key) != after.get(*key))
        .map(|key| AttrDeltaV1 {
            path: vec![key.clone()],
            before: slot(before.get(key)),
            after: slot(after.get(key)),
        })
        .collect()
}

fn apply_bytes(source: &str, mut edits: Vec<(Range<usize>, String)>) -> Result<String, Failure> {
    edits.sort_by_key(|(span, _)| (span.start, span.end));
    let mut output = String::new();
    let mut cursor = 0;
    for (span, replacement) in edits {
        #[cfg(test)]
        work::add(1);
        if span.start < cursor
            || span.start > span.end
            || span.end > source.len()
            || !source.is_char_boundary(span.start)
            || !source.is_char_boundary(span.end)
        {
            return Err(Failure::new(
                PatchErrorCode::PatchConflict,
                "overlapping byte edits",
            ));
        }
        #[cfg(test)]
        work::add(span.start - cursor + replacement.len());
        output.push_str(&source[cursor..span.start]);
        output.push_str(&replacement);
        cursor = span.end;
    }
    #[cfg(test)]
    work::add(source.len() - cursor);
    output.push_str(&source[cursor..]);
    Ok(output)
}

fn insert_into_root(
    source: &str,
    root: &lower::Node,
    fragment: &str,
    first: bool,
) -> Result<String, Failure> {
    if fragment.is_empty() {
        return Ok(source.to_owned());
    }
    if root.empty {
        let opener = source[root.open.clone()]
            .trim_end_matches('>')
            .trim_end_matches('/');
        Ok(format!("{opener}>{fragment}</{}>", root.name))
    } else {
        let at = if first {
            root.open.end
        } else {
            root.close.start
        };
        apply_bytes(source, vec![(at..at, fragment.to_owned())])
    }
}

fn valid_xml_text(text: &str) -> bool {
    text.chars().all(|scalar| {
        matches!(scalar, '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}'
            | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
    })
}
