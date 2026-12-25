use std::collections::BTreeMap;

use serde_json::Value;

use crate::paragraph_patch::{ParagraphPatchV1, PatchErrorCode, UnitV1, unit_sha256};
use crate::serializer::shape_edit::{self, kept_shape_source};
use crate::xml::{ParseBudget, ParseLimits, parse_xml};

use super::lower::{Cell, Lowered, Node, Xml};
use super::{Failure, apply_bytes, flatten};

const DIAGRAM: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

pub(super) fn is_smart_art(source: &str, xml: &Xml, node: &Node) -> bool {
    if !node.word("drawing") {
        return false;
    }
    let mut pending = node.children.clone();
    while let Some(at) = pending.pop() {
        #[cfg(test)]
        super::work::add(1);
        let child = &xml.nodes[at];
        if child.namespace == DRAWING
            && child.local == "graphicData"
            && child.attr(source, "uri").as_deref() == Some(DIAGRAM)
            && child
                .children
                .iter()
                .any(|&at| xml.nodes[at].namespace == DIAGRAM && xml.nodes[at].local == "relIds")
        {
            return true;
        }
        pending.extend(&child.children);
    }
    false
}

fn canonical(xml: &str) -> Option<String> {
    let limits = ParseLimits::default();
    let document = parse_xml(xml.as_bytes(), "drawing", &mut ParseBudget::new(&limits)).ok()?;
    Some(document.root()?.to_raw_inline_xml())
}

/// The namespaces in scope at `node`, its own declarations included.
fn scope(source: &str, lowered: &Lowered, node: Option<usize>) -> BTreeMap<String, String> {
    let mut namespaces = lowered.xml.root_namespaces.clone();
    let mut ancestors = Vec::new();
    let mut next = node;
    while let Some(at) = next {
        #[cfg(test)]
        super::work::add(1);
        ancestors.push(at);
        next = lowered.xml.nodes[at].parent;
    }
    for at in ancestors.into_iter().rev() {
        let ancestor = &lowered.xml.nodes[at];
        for attribute in &ancestor.attributes {
            if let Some(prefix) = attribute.name.strip_prefix("xmlns:") {
                if let Some(value) = ancestor.attr(source, &attribute.name) {
                    namespaces.insert(prefix.to_owned(), value);
                }
            } else if attribute.name == "xmlns"
                && let Some(value) = ancestor.attr(source, "xmlns")
            {
                namespaces.insert(String::new(), value);
            }
        }
    }
    namespaces
}

/// Writes the changed shapes, and returns the paragraph and patch as if they had been there.
pub(super) fn apply_atom_edits(
    source: &str,
    lowered: &Lowered,
    patch: &ParagraphPatchV1,
    depth: usize,
) -> Result<(String, ParagraphPatchV1), Failure> {
    let invalid = || Failure::new(PatchErrorCode::InvalidPlan, "invalid shape edit");
    let mut applied = patch.clone();
    let mut writes = Vec::new();
    for edit in std::mem::take(&mut applied.atom_edits) {
        let cell = lowered
            .cells
            .iter()
            .find(|cell| cell.from == edit.at)
            .ok_or_else(invalid)?;
        let xml = edit
            .payload
            .get("shapeJson")
            .and_then(Value::as_str)
            .and_then(|json| crate::json::reparse_scanned_model::<Value>(json, depth).ok())
            .and_then(|shape| kept_shape_source(&shape))
            .ok_or_else(invalid)?;
        let node = &lowered.xml.nodes[cell.node];
        let around = scope(source, lowered, node.parent);
        let xml =
            shape_edit::opened(&xml, &source[node.span.clone()], &around).ok_or_else(invalid)?;
        writes.push((node.span.clone(), xml));
        let mut offset = 0;
        let unit = applied.seed.units.iter_mut().find_map(|unit| {
            let from = offset;
            offset += match unit {
                UnitV1::Text { text, .. } => text.encode_utf16().count() as u32,
                UnitV1::Atom { .. } => 1,
            };
            match unit {
                UnitV1::Atom {
                    atom_kind, payload, ..
                } if from == edit.at && atom_kind == "shape" => Some(payload),
                _ => None,
            }
        });
        *unit.ok_or_else(invalid)? = edit.payload;
    }
    applied.seed.unit_sha256 = unit_sha256(&applied.seed.units);
    Ok((apply_bytes(source, writes)?, applied))
}

fn equivalent(source: &str, lowered: &Lowered, node: usize, left: &str, right: &str) -> bool {
    let namespaces = scope(source, lowered, Some(node));
    let mut wrapper = String::from("<sourceContext");
    for (prefix, namespace) in namespaces {
        wrapper.push_str(&format!(
            " {}=\"{}\"",
            if prefix.is_empty() {
                "xmlns".to_owned()
            } else {
                format!("xmlns:{prefix}")
            },
            crate::serializer::xml_writer::escape_xml(&namespace)
        ));
    }
    wrapper.push('>');
    let events = |xml: &str| {
        crate::serializer::canonical_xml_events(&format!("{wrapper}{xml}</sourceContext>"), false)
    };
    match (events(left), events(right)) {
        (Ok(left), Ok(right)) => left == right,
        _ => false,
    }
}

fn seeded_smart_art(unit: &UnitV1, depth: usize) -> bool {
    let UnitV1::Atom {
        atom_kind, payload, ..
    } = unit
    else {
        return false;
    };
    match atom_kind.as_str() {
        "shape" => payload
            .get("shapeJson")
            .and_then(Value::as_str)
            .and_then(|json| crate::json::reparse_scanned_model::<Value>(json, depth).ok())
            .is_some_and(|shape| {
                ["drawingXml", "drawingRunXml"]
                    .iter()
                    .any(|key| shape.get(key).and_then(Value::as_str).is_some())
            }),
        "opaqueDrawing" => payload
            .get("xml")
            .and_then(Value::as_str)
            .is_some_and(|xml| xml.contains(DIAGRAM)),
        _ => false,
    }
}

fn smart_art_cell(source: &str, lowered: &Lowered, cell: &Cell, depth: usize) -> bool {
    let node = &lowered.xml.nodes[cell.node];
    node.word("drawing")
        && (is_smart_art(source, &lowered.xml, node) || seeded_smart_art(&cell.unit, depth))
}

pub(super) fn bind(
    source: &str,
    lowered: &Lowered,
    units: &[UnitV1],
    depth: usize,
) -> Result<(), Failure> {
    if !lowered
        .cells
        .iter()
        .any(|cell| smart_art_cell(source, lowered, cell, depth))
    {
        return Ok(());
    }
    for (at, expected) in flatten(units)
        .into_iter()
        .enumerate()
        .take(lowered.cells.len())
    {
        let cell = &lowered.cells[at];
        if !smart_art_cell(source, lowered, cell, depth) {
            continue;
        }
        let UnitV1::Atom {
            atom_kind, payload, ..
        } = &expected
        else {
            return Err(Failure::new(
                PatchErrorCode::SeedMismatch,
                "drawing: missing SmartArt atom",
            ));
        };
        let shape = payload
            .get("shapeJson")
            .and_then(Value::as_str)
            .and_then(|json| crate::json::reparse_scanned_model::<Value>(json, depth).ok());
        let xml = match atom_kind.as_str() {
            "shape" => shape
                .as_ref()
                .and_then(|shape| {
                    shape
                        .get("drawingRunXml")
                        .or_else(|| shape.get("drawingXml"))
                })
                .and_then(Value::as_str),
            "opaqueDrawing" => payload.get("xml").and_then(Value::as_str),
            _ => None,
        };
        let actual = canonical(&source[lowered.xml.nodes[cell.node].span.clone()]);
        let xml = xml.and_then(|xml| {
            let whole_run = shape
                .as_ref()
                .and_then(|shape| shape.get("drawingRunXml"))
                .and_then(Value::as_str)
                .is_some()
                || (atom_kind == "opaqueDrawing"
                    && payload.get("kind").and_then(Value::as_str) == Some("drawingRun"));
            if whole_run {
                let limits = ParseLimits::default();
                let parsed = parse_xml(
                    xml.as_bytes(),
                    "drawing run",
                    &mut ParseBudget::new(&limits),
                )
                .ok()?;
                Some(
                    parsed
                        .root()?
                        .child_by_local_name("drawing")?
                        .to_raw_inline_xml(),
                )
            } else {
                canonical(xml)
            }
        });
        if !xml
            .as_deref()
            .zip(actual.as_deref())
            .is_some_and(|(expected, actual)| {
                equivalent(source, lowered, cell.node, expected, actual)
            })
        {
            return Err(Failure::new(
                PatchErrorCode::SeedMismatch,
                "drawing: SmartArt XML differs from seed",
            ));
        }
        if let Some(xml) = shape
            .as_ref()
            .and_then(|shape| shape.get("drawingRunXml"))
            .and_then(Value::as_str)
            && !equivalent(
                source,
                lowered,
                lowered.runs[cell.run].node,
                xml,
                &source[lowered.xml.nodes[lowered.runs[cell.run].node].span.clone()],
            )
        {
            return Err(Failure::new(
                PatchErrorCode::SeedMismatch,
                "drawing: SmartArt run differs from seed",
            ));
        }
    }
    Ok(())
}

pub(super) fn validate_edits(
    source: &str,
    lowered: &Lowered,
    patch: &ParagraphPatchV1,
    depth: usize,
) -> Result<(), Failure> {
    let drawings: Vec<_> = lowered
        .cells
        .iter()
        .filter(|cell| smart_art_cell(source, lowered, cell, depth))
        .collect();
    if drawings.is_empty() {
        return Ok(());
    }
    for edit in &patch.run_edits {
        if drawings
            .iter()
            .any(|cell| edit.from < cell.to && cell.from < edit.to)
        {
            return Err(Failure::structure("drawing: formatting touches SmartArt"));
        }
    }
    let properties = |run: usize| {
        lowered.runs[run]
            .properties
            .map(|at| &lowered.xml.nodes[at])
            .filter(|node| !node.children.is_empty() || !node.attributes.is_empty())
            .map(|node| &source[node.span.clone()])
    };
    for edit in &patch.text_edits {
        let mut runs = lowered
            .cells
            .iter()
            .filter(|cell| edit.from <= cell.from && cell.to <= edit.to)
            .map(|cell| cell.run);
        if let Some(first) = runs.next()
            && runs.any(|run| properties(run) != properties(first))
        {
            return Err(Failure::structure("drawing: text edit crosses source runs"));
        }
    }
    Ok(())
}
