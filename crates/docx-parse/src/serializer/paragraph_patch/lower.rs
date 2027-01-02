use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use serde_json::json;

use crate::paragraph_identity::{W14_NAMESPACE, tags};
use crate::paragraph_patch::{Attrs, PatchErrorCode, UnitV1};
use crate::serializer::xml_writer::escape_xml;
use crate::xml::{ParseBudget, ParseLimits, parse_xml};

use super::{Failure, PatchContext};

pub(super) const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML: &str = "http://www.w3.org/XML/1998/namespace";

#[derive(Clone)]
pub(in crate::serializer) struct Attribute {
    pub name: String,
    pub identifier: bool,
    pub run_revision: bool,
    pub value: Range<usize>,
    pub token: Range<usize>,
}

#[derive(Clone)]
pub(in crate::serializer) struct Node {
    pub name: String,
    pub namespace: String,
    pub local: String,
    pub span: Range<usize>,
    pub open: Range<usize>,
    pub close: Range<usize>,
    pub empty: bool,
    pub attributes: Vec<Attribute>,
    pub children: Vec<usize>,
    pub parent: Option<usize>,
}

impl Node {
    pub fn word(&self, name: &str) -> bool {
        self.namespace == WORD && self.local == name
    }

    pub fn is_range_marker(&self) -> bool {
        self.namespace == WORD
            && matches!(
                self.local.as_str(),
                "bookmarkStart"
                    | "bookmarkEnd"
                    | "commentRangeStart"
                    | "commentRangeEnd"
                    | "permStart"
                    | "permEnd"
            )
    }

    pub fn attr(&self, source: &str, name: &str) -> Option<String> {
        self.attributes
            .iter()
            .find(|attribute| attribute.name == name)
            .and_then(|attribute| decode(&source[attribute.value.clone()]).ok())
    }
}

pub(in crate::serializer) struct Xml {
    pub nodes: Vec<Node>,
    pub root_namespaces: BTreeMap<String, String>,
}

impl Xml {
    pub fn parse(source: &str, namespaces: &BTreeMap<String, String>) -> Result<Self, Failure> {
        #[cfg(test)]
        super::work::add(source.len());
        let scanned = tags(source).ok_or_else(|| Failure::structure("malformed XML"))?;
        let mut nodes: Vec<Node> = Vec::new();
        let mut stack: Vec<(usize, BTreeMap<String, String>)> = Vec::new();
        let mut root_namespaces = BTreeMap::new();
        for tag in scanned {
            #[cfg(test)]
            super::work::add(1);
            if tag.end {
                let (at, _) = stack
                    .pop()
                    .ok_or_else(|| Failure::structure("unmatched end tag"))?;
                if nodes[at].name != tag.name {
                    return Err(Failure::structure("mismatched end tag"));
                }
                nodes[at].span.end = tag.range.end;
                nodes[at].close = tag.range;
                continue;
            }
            let mut scope = stack
                .last()
                .map_or_else(|| namespaces.clone(), |(_, scope)| scope.clone());
            for (name, range) in &tag.attributes {
                if let Some(prefix) = name.strip_prefix("xmlns:") {
                    scope.insert(prefix.to_owned(), decode(&source[range.clone()])?);
                } else if *name == "xmlns" {
                    scope.insert(String::new(), decode(&source[range.clone()])?);
                }
            }
            let (prefix, local) = tag.name.split_once(':').unwrap_or(("", tag.name));
            let namespace = scope.get(prefix).cloned().unwrap_or_default();
            let mut attributes = Vec::new();
            for (name, range) in tag.attributes {
                let before = &source[tag.range.start..range.start - 1];
                let offset = before
                    .rfind(name)
                    .ok_or_else(|| Failure::structure("attribute token"))?;
                let mut start = tag.range.start + offset;
                while start > tag.range.start && source.as_bytes()[start - 1].is_ascii_whitespace()
                {
                    start -= 1;
                }
                attributes.push(Attribute {
                    name: name.to_owned(),
                    identifier: is_identifier(name, &scope),
                    run_revision: name.starts_with("w:rsid")
                        && scope.get("w").map(String::as_str) == Some(WORD),
                    token: start..range.end + 1,
                    value: range,
                });
            }
            let at = nodes.len();
            if let Some((parent, _)) = stack.last() {
                nodes[*parent].children.push(at);
            } else if !nodes.is_empty() {
                return Err(Failure::structure("multiple XML roots"));
            } else {
                root_namespaces = scope.clone();
            }
            nodes.push(Node {
                name: tag.name.to_owned(),
                namespace,
                local: local.to_owned(),
                span: tag.range.clone(),
                open: tag.range.clone(),
                close: tag.range.end..tag.range.end,
                empty: tag.empty,
                attributes,
                children: Vec::new(),
                parent: stack.last().map(|(at, _)| *at),
            });
            if !tag.empty {
                stack.push((at, scope));
            }
        }
        if !stack.is_empty() || nodes.is_empty() {
            return Err(Failure::structure("incomplete XML"));
        }
        Ok(Self {
            nodes,
            root_namespaces,
        })
    }

    pub fn child(&self, parent: usize, name: &str) -> Result<Option<usize>, Failure> {
        let children: Vec<_> = self.nodes[parent]
            .children
            .iter()
            .copied()
            .filter(|at| {
                #[cfg(test)]
                super::work::add(1);
                self.nodes[*at].word(name)
            })
            .collect();
        if children.len() > 1 {
            return Err(Failure::new(
                PatchErrorCode::PropertyConflict,
                format!("duplicate {name}"),
            ));
        }
        Ok(children.first().copied())
    }
}

fn is_identifier(name: &str, namespaces: &BTreeMap<String, String>) -> bool {
    let Some((prefix, local)) = name.split_once(':') else {
        return false;
    };
    let namespace = namespaces
        .get(prefix)
        .map(String::as_str)
        .unwrap_or(match prefix {
            "xml" => XML,
            "w" => WORD,
            "w14" => W14_NAMESPACE,
            _ => "",
        });
    match namespace {
        XML | WORD => local == "id",
        W14_NAMESPACE => matches!(local, "paraId" | "textId"),
        _ => false,
    }
}

#[derive(Clone)]
pub(super) struct Cell {
    pub from: u32,
    pub to: u32,
    pub run: usize,
    pub node: usize,
    pub raw: Range<usize>,
    pub unit: UnitV1,
    pub retained: bool,
}

pub(super) struct SourceRun {
    pub node: usize,
    pub properties: Option<usize>,
    pub scope: usize,
    pub from: u32,
    pub to: u32,
}

pub(super) struct Lowered {
    pub xml: Xml,
    pub runs: Vec<SourceRun>,
    pub cells: Vec<Cell>,
    pub fences: Vec<u32>,
    pub markers: Vec<u32>,
    pub len: u32,
    pub ppr: Option<usize>,
    pub field_text_runs: BTreeSet<usize>,
    /// The source of each field that fills whole runs, by its cell.
    pub field_spans: BTreeMap<usize, Range<usize>>,
    fields: Vec<bool>,
    seeded_field: bool,
    keeps_picture: bool,
}

pub(super) fn lower(
    source: &str,
    context: &PatchContext,
    units: &[UnitV1],
    language_only: bool,
) -> Result<Lowered, Failure> {
    let xml = Xml::parse(source, &context.namespaces)?;
    if !xml.nodes[0].word("p") {
        return Err(Failure::structure("paragraph is not an editable w:p"));
    }
    let passage = |node: &Node| node.word("permStart") || node.word("permEnd");
    let passage = xml.nodes.iter().any(passage);
    let mut passed = 0;
    for node in &xml.nodes {
        #[cfg(test)]
        super::work::add(1);
        if node.span.start < passed || (node.word("sdt") && node.parent == Some(0)) {
            continue;
        }
        // A simple field is kept as it stands or refused below, whatever it holds. Beside a passage
        // only some may edit it is not looked past.
        if drawing(node)
            || (!passage && node.word("fldSimple"))
            || (language_only && node.word("rPrChange"))
            || unread_change(&xml, node)
        {
            passed = node.span.end;
            continue;
        }
        let unsupported_word = node.namespace == WORD
            && matches!(
                node.local.as_str(),
                "ins"
                    | "del"
                    | "moveFrom"
                    | "moveTo"
                    | "moveFromRangeStart"
                    | "moveFromRangeEnd"
                    | "moveToRangeStart"
                    | "moveToRangeEnd"
                    | "rPrChange"
                    | "pPrChange"
                    | "txbxContent"
                    | "sdt"
            );
        if unsupported_word
            || node.namespace == "http://schemas.openxmlformats.org/officeDocument/2006/math"
        {
            let reason = match node.local.as_str() {
                "drawing" | "pict" | "txbxContent" => "drawing",
                "sdt" => "sdt",
                _ if node.namespace == WORD => "tc",
                _ => "math",
            };
            return Err(Failure::structure(format!(
                "{reason}: unsupported element {}",
                node.name
            )));
        }
    }
    let ppr = xml.child(0, "pPr")?;
    let mut result = Lowered {
        xml,
        runs: Vec::new(),
        cells: Vec::new(),
        fences: Vec::new(),
        markers: Vec::new(),
        len: 0,
        ppr,
        field_text_runs: BTreeSet::new(),
        field_spans: BTreeMap::new(),
        fields: Vec::new(),
        seeded_field: false,
        // A line without content would take its look from runs the editor does not show.
        keeps_picture: context.keeps_picture && !units.is_empty(),
    };
    visit(source, 0, 0, &super::flatten(units), &mut result)?;
    if !result.fields.is_empty() {
        return Err(Failure::structure("field: unclosed complex field"));
    }
    Ok(result)
}

/// Whether `node` is markup of another application, which has no place in the text.
fn foreign(xml: &Xml, node: &Node) -> bool {
    crate::inline::is_foreign_name(&node.name)
        && !xml.nodes.iter().any(|inner| {
            inner.namespace == WORD
                && node.span.start < inner.span.start
                && inner.span.end < node.span.end
        })
}

/// Whether `node` is a change inside a link, which a document that others can have open leaves out
/// of its text.
pub(super) fn unread_change(xml: &Xml, node: &Node) -> bool {
    !crate::xml::reads_fields_in_changes()
        && ["ins", "del", "moveFrom", "moveTo"]
            .iter()
            .any(|name| node.word(name))
        && node
            .parent
            .is_some_and(|parent| xml.nodes[parent].word("hyperlink"))
}

fn drawing(node: &Node) -> bool {
    node.word("drawing")
        || node.word("pict")
        || (node.namespace == crate::xml::namespaces::MC && node.local == "AlternateContent")
}

/// Whether the node at `at` is a picture, alone in its run, that a header's paragraph lacks in the
/// model, where it is only the watermark.
fn is_left_out(source: &str, xml: &Xml, at: usize) -> bool {
    let node = &xml.nodes[at];
    let is_alone = |run: usize| {
        let mut children = xml.nodes[run].children.iter();
        children.all(|&child| child == at || xml.nodes[child].word("rPr"))
    };
    if !node.word("pict") || !node.parent.is_some_and(is_alone) {
        return false;
    }
    let limits = ParseLimits::default();
    let picture = &source[node.span.clone()];
    parse_xml(picture.as_bytes(), "header", &mut ParseBudget::new(&limits))
        .ok()
        .and_then(|picture| Some(crate::paragraph::is_only_watermark(picture.root()?)))
        .unwrap_or_default()
}

fn visit(
    source: &str,
    parent: usize,
    scope: usize,
    units: &[UnitV1],
    result: &mut Lowered,
) -> Result<(), Failure> {
    for at in result.xml.nodes[parent].children.clone() {
        #[cfg(test)]
        super::work::add(1);
        let node = &result.xml.nodes[at];
        if node.word("pPr") {
            continue;
        }
        if node.word("hyperlink") || node.word("dir") || node.word("bdo") {
            visit(source, at, at, units, result)?;
        } else if node.word("smartTag") {
            visit(source, at, scope, units, result)?;
        } else if node.word("proofErr") || node.word("smartTagPr") {
            continue;
        } else if node.word("sdt") && parent == 0 {
            retain_text_control(at, units, result)?;
        } else if node.word("fldSimple") {
            retain_simple_field(at, scope, units, result)?;
        } else if node.word("r") {
            lower_run(source, at, scope, units, result)?;
        } else if node.is_range_marker() {
            result.markers.push(result.len);
        } else if foreign(&result.xml, node) {
            continue;
        } else if unread_change(&result.xml, node) {
            result.fences.push(result.len);
        } else {
            return Err(Failure::structure(format!(
                "unsupported element {}",
                node.name
            )));
        }
    }
    Ok(())
}

fn retain_simple_field(
    at: usize,
    scope: usize,
    units: &[UnitV1],
    result: &mut Lowered,
) -> Result<(), Failure> {
    let unit = units
        .get(result.cells.len())
        .filter(|unit| result.fields.is_empty() && field_atom(unit, "simple"))
        .ok_or_else(|| Failure::structure("field: unsupported element w:fldSimple"))?;
    let span = result.xml.nodes[at].span.clone();
    result.field_spans.insert(result.cells.len(), span.clone());
    result.cells.push(Cell {
        from: result.len,
        to: result.len + 1,
        run: result.runs.len(),
        node: at,
        raw: span,
        unit: unit.clone(),
        retained: true,
    });
    result.runs.push(SourceRun {
        node: at,
        properties: None,
        scope,
        from: result.len,
        to: result.len + 1,
    });
    result.len += 1;
    Ok(())
}

fn retain_text_control(at: usize, units: &[UnitV1], result: &mut Lowered) -> Result<(), Failure> {
    let invalid = || Failure::structure("sdt: expected a retained inline text control");
    let xml = &result.xml;
    let child = |parent: usize, name: &str| xml.child(parent, name).map_err(|_| invalid());
    let props = child(at, "sdtPr")?.ok_or_else(invalid)?;
    let content = child(at, "sdtContent")?.ok_or_else(invalid)?;
    let end = xml.nodes[at]
        .children
        .get(1)
        .copied()
        .filter(|&at| xml.nodes[at].word("sdtEndPr"));
    let children: &[usize] = match end {
        Some(end) => &[props, end, content],
        None => &[props, content],
    };
    child(props, "showingPlcHdr")?;
    let unit = units
        .get(result.cells.len())
        .filter(|unit| matches!(unit, UnitV1::Atom{atom_kind,..} if atom_kind == "sdt"))
        .ok_or_else(invalid)?;
    let checkbox = matches!(unit, UnitV1::Atom { payload, .. } if crate::content_control::is_checkbox(payload));
    if !result.fields.is_empty()
        || xml.nodes[at].children.as_slice() != children
        || (!checkbox && child(props, "text")?.is_none())
        || xml.nodes[props]
            .children
            .iter()
            .any(|&at| xml.nodes[at].local == "dataBinding")
        || (!checkbox && child(props, "lock")?.is_some())
    {
        return Err(invalid());
    }
    for &run in &xml.nodes[content].children {
        if !xml.nodes[run].word("r") {
            return Err(invalid());
        }
        child(run, "t")?;
        if xml.nodes[run].children.iter().any(|&key| {
            let element = &xml.nodes[key];
            !element.word("t") && !element.word("rPr")
        }) {
            return Err(invalid());
        }
    }
    result.cells.push(Cell {
        from: result.len,
        to: result.len + 1,
        run: result.runs.len(),
        node: at,
        raw: xml.nodes[at].span.clone(),
        unit: unit.clone(),
        retained: true,
    });
    result.runs.push(SourceRun {
        node: at,
        properties: None,
        scope: at,
        from: result.len,
        to: result.len + 1,
    });
    result.len += 1;
    Ok(())
}

fn lower_run(
    source: &str,
    at: usize,
    scope: usize,
    units: &[UnitV1],
    result: &mut Lowered,
) -> Result<(), Failure> {
    let run = result.runs.len();
    let properties = result.xml.child(at, "rPr")?;
    let from = result.len;
    for child in result.xml.nodes[at].children.clone() {
        #[cfg(test)]
        super::work::add(1);
        let node = &result.xml.nodes[child];
        if node.word("rPr") {
            continue;
        }
        if node.word("fldChar") {
            match node.attr(source, "w:fldCharType").as_deref() {
                Some("begin") => {
                    if let Some(unit) = units
                        .get(result.cells.len())
                        .filter(|unit| result.fields.is_empty() && field_atom(unit, "complex"))
                    {
                        result.cells.push(Cell {
                            from: result.len,
                            to: result.len + 1,
                            run,
                            node: child,
                            raw: node.span.clone(),
                            unit: unit.clone(),
                            retained: true,
                        });
                        result.len += 1;
                        result.seeded_field = true;
                    }
                    result.fields.push(false);
                }
                Some("separate") => {
                    let mode = result
                        .fields
                        .last_mut()
                        .ok_or_else(|| Failure::structure("field: unmatched separator"))?;
                    *mode = true;
                }
                Some("end") => {
                    result
                        .fields
                        .pop()
                        .ok_or_else(|| Failure::structure("field: unmatched end"))?;
                    if result.fields.is_empty() && std::mem::take(&mut result.seeded_field) {
                        let field = result.cells.len() - 1;
                        if let Some(span) = whole_runs(&result.xml, result.cells[field].node, child)
                        {
                            result.field_spans.insert(field, span);
                        }
                    }
                }
                _ => return Err(Failure::structure("field: invalid field character")),
            }
            continue;
        }
        if node.word("instrText") {
            if result.fields.is_empty() {
                return Err(Failure::structure("field: instruction outside a field"));
            }
            continue;
        }
        if result.seeded_field {
            if node.word("t") {
                result.field_text_runs.insert(run);
            }
            continue;
        }
        if result.fields.contains(&false) {
            return Err(Failure::structure("field: unsupported field code content"));
        }
        if drawing(node) {
            // Its bytes stay where they are, as those of every run without content.
            if result.keeps_picture && is_left_out(source, &result.xml, child) {
                continue;
            }
            // The part digest binds retained atoms to bytes that the patch never rewrites.
            let unit = units
                .get(result.cells.len())
                .filter(|unit| {
                    matches!(unit, UnitV1::Atom { atom_kind, .. } if matches!(
                        atom_kind.as_str(),
                        "image" | "shape" | "shapeGroup" | "chart" | "opaqueDrawing" | "horizontalRule"
                    ))
                })
                .ok_or_else(|| Failure::structure("drawing: source differs from seeded atom"))?;
            result.cells.push(Cell {
                from: result.len,
                to: result.len + 1,
                run,
                node: child,
                raw: node.span.clone(),
                unit: unit.clone(),
                retained: true,
            });
            result.len += 1;
            continue;
        }
        if foreign(&result.xml, node) {
            continue;
        }
        if node.namespace != WORD {
            return Err(Failure::structure(format!(
                "unsupported run child {}",
                node.name
            )));
        }
        let mut emitted = Vec::new();
        match node.local.as_str() {
            "t" => {
                if !node.children.is_empty() {
                    return Err(Failure::structure("nested text element"));
                }
                if !node.empty {
                    emitted = decoded_scalars(source, node.open.end..node.close.start)?;
                }
            }
            "tab" => emitted.push(("\t".to_owned(), node.span.clone())),
            "softHyphen" => emitted.push(("\u{ad}".to_owned(), node.span.clone())),
            "noBreakHyphen" => emitted.push(("\u{2011}".to_owned(), node.span.clone())),
            "sym" => {
                let scalar = node
                    .attr(source, "w:char")
                    .and_then(|value| u32::from_str_radix(&value, 16).ok())
                    .and_then(char::from_u32)
                    .ok_or_else(|| Failure::structure("invalid symbol scalar"))?;
                emitted.push((scalar.to_string(), node.span.clone()));
            }
            "br" | "cr" => {
                if node
                    .attr(source, "w:type")
                    .is_some_and(|kind| kind == "page" || kind == "column")
                {
                    result.fences.push(result.len);
                    continue;
                }
                push_atom(result, run, child, "break", Attrs::new());
                continue;
            }
            "footnoteReference" | "endnoteReference" => {
                let id = node
                    .attr(source, "w:id")
                    .and_then(|value| value.parse::<i64>().ok())
                    .ok_or_else(|| Failure::structure("invalid note reference"))?;
                let key = if node.word("footnoteReference") {
                    "footnoteRefId"
                } else {
                    "endnoteRefId"
                };
                let payload = BTreeMap::from([(key.to_owned(), json!(id))]);
                push_atom(result, run, child, "noteRef", payload);
                continue;
            }
            "commentReference" => {
                let mut payload = json!({
                    "fieldType": "COMMENT", "instruction": "", "displayText": "",
                    "fieldKind": "simple", "fldLock": false, "dirty": false,
                    "displayMode": "result", "hasCachedResult": false,
                    "modelKind": "commentReference"
                });
                if let Some(id) = node
                    .attr(source, "w:id")
                    .and_then(|value| value.parse::<i64>().ok())
                {
                    payload["commentId"] = json!(id);
                }
                push_atom(
                    result,
                    run,
                    child,
                    "field",
                    serde_json::from_value(payload).unwrap(),
                );
                continue;
            }
            "footnoteRef" | "endnoteRef" | "lastRenderedPageBreak" | "proofErr" => continue,
            _ => {
                return Err(Failure::structure(format!(
                    "unsupported run child {}",
                    node.name
                )));
            }
        }
        for (text, raw) in emitted {
            let width = text.encode_utf16().count() as u32;
            result.cells.push(Cell {
                from: result.len,
                to: result.len + width,
                run,
                node: child,
                raw,
                unit: UnitV1::Text {
                    text,
                    attrs: Attrs::new(),
                },
                retained: !result.fields.is_empty(),
            });
            result.len += width;
        }
    }
    result.runs.push(SourceRun {
        node: at,
        properties,
        scope,
        from,
        to: result.len,
    });
    Ok(())
}

/// The runs from the one `begin` opens to the one `end` closes, if they are siblings.
fn whole_runs(xml: &Xml, begin: usize, end: usize) -> Option<Range<usize>> {
    let (first, last) = (xml.nodes[begin].parent?, xml.nodes[end].parent?);
    let opens =
        xml.nodes[first].children.iter().find(|&&at| {
            !xml.nodes[at].word("rPr") && !xml.nodes[at].word("lastRenderedPageBreak")
        }) == Some(&begin);
    let closes = xml.nodes[last].children.last() == Some(&end);
    (opens && closes && xml.nodes[first].parent == xml.nodes[last].parent)
        .then(|| xml.nodes[first].span.start..xml.nodes[last].span.end)
}

fn field_atom(unit: &UnitV1, kind: &str) -> bool {
    let UnitV1::Atom {
        atom_kind, payload, ..
    } = unit
    else {
        return false;
    };
    atom_kind == "field"
        && payload.get("modelKind").and_then(serde_json::Value::as_str) == Some("field")
        && payload.get("fieldKind").and_then(serde_json::Value::as_str) == Some(kind)
}

fn push_atom(result: &mut Lowered, run: usize, node: usize, kind: &str, payload: Attrs) {
    result.cells.push(Cell {
        from: result.len,
        to: result.len + 1,
        run,
        node,
        raw: result.xml.nodes[node].span.clone(),
        unit: UnitV1::Atom {
            atom_kind: kind.to_owned(),
            payload,
            attrs: Attrs::new(),
        },
        retained: !result.fields.is_empty(),
    });
    result.len += 1;
}

pub(super) fn decode(text: &str) -> Result<String, Failure> {
    quick_xml::escape::unescape(text)
        .map(|value| value.into_owned())
        .map_err(|_| Failure::structure("invalid XML entity"))
}

/// The length of the comment or processing instruction `xml` starts with.
fn aside(xml: &str) -> Option<usize> {
    let terminator = if xml.starts_with("<!--") {
        "-->"
    } else if xml.starts_with("<?") {
        "?>"
    } else {
        return None;
    };
    Some(xml.find(terminator)? + terminator.len())
}

/// The comments and processing instructions of `xml`, one after another.
pub(super) fn asides(xml: &str) -> String {
    let mut found = String::new();
    let mut rest = xml;
    while let Some(at) = rest.find('<') {
        rest = &rest[at..];
        let end = aside(rest);
        found.push_str(&rest[..end.unwrap_or(0)]);
        rest = &rest[end.unwrap_or(1)..];
    }
    found
}

/// `source` with the text of its CDATA sections escaped instead.
pub(super) fn cdata_as_text(source: &str) -> Cow<'_, str> {
    let mut output = String::new();
    let mut rest = source;
    while let Some((before, section)) = rest.split_once("<![CDATA[")
        && let Some((text, after)) = section.split_once("]]>")
    {
        output.push_str(before);
        output.push_str(&escape_xml(text));
        rest = after;
    }
    if output.is_empty() {
        return Cow::Borrowed(source);
    }
    output.push_str(rest);
    Cow::Owned(output)
}

/// The scalars of a text element's content with their source; a comment or processing instruction
/// goes with the scalar in front of it, or with the first one.
pub(super) fn decoded_scalars(
    source: &str,
    span: Range<usize>,
) -> Result<Vec<(String, Range<usize>)>, Failure> {
    let mut result: Vec<(String, Range<usize>)> = Vec::new();
    let mut cursor = span.start;
    let mut leading = None;
    let mut carriage_return = false;
    while cursor < span.end {
        #[cfg(test)]
        super::work::add(1);
        if let Some(length) = aside(&source[cursor..span.end]) {
            match result.last_mut() {
                Some((_, raw)) => raw.end = cursor + length,
                None => leading = leading.or(Some(cursor)),
            }
            cursor += length;
            continue;
        }
        let end = if source.as_bytes()[cursor] == b'&' {
            cursor
                + source[cursor..span.end]
                    .find(';')
                    .ok_or_else(|| Failure::structure("unterminated entity"))?
                + 1
        } else {
            cursor + source[cursor..span.end].chars().next().unwrap().len_utf8()
        };
        let value = decode(&source[cursor..end])?;
        if value.chars().count() != 1 {
            return Err(Failure::structure("entity is not one scalar"));
        }
        if carriage_return && value == "\n" {
            result.last_mut().unwrap().1.end = end;
            carriage_return = false;
        } else {
            carriage_return = value == "\r";
            let normalized = if value == "\r" || value == "\n" {
                " ".to_owned()
            } else {
                value
            };
            result.push((normalized, leading.take().unwrap_or(cursor)..end));
        }
        cursor = end;
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_picture_that_only_the_watermark_holds_has_no_width_while_the_header_keeps_it() {
        let picture = r#"<w:pict><v:shape id="WordPictureWatermark9"><v:imagedata r:id="rId5"/></v:shape></w:pict>"#;
        let words = "<w:r><w:t>Text</w:t></w:r>";
        let units = [UnitV1::Text {
            text: "Text".to_owned(),
            attrs: Attrs::new(),
        }];
        let width_of = |line: &str, units: &[UnitV1], keeps_picture: bool| {
            let mut context = PatchContext::word_document();
            context.keeps_picture = keeps_picture;
            let line = format!("<w:p>{line}</w:p>");
            let lowered = lower(&line, &context, units, false).ok()?;
            Some((lowered.len, lowered.runs.len()))
        };
        let width = |line: &str, keeps_picture: bool| width_of(line, &units, keeps_picture);
        let alone = format!("<w:r><w:rPr><w:noProof/></w:rPr>{picture}</w:r>");
        for line in [format!("{alone}{words}"), format!("{words}{alone}")] {
            assert_eq!(width(&line, true), Some((4, 2)));
            assert_eq!(width(&line, false), None);
        }
        let logo = alone.replace("WordPictureWatermark9", "Logo");
        assert_eq!(width(&format!("{logo}{words}"), true), None);
        let shared = format!("<w:r>{picture}<w:t>Text</w:t></w:r>");
        assert_eq!(width(&shared, true), None);
        assert_eq!(width_of(&alone, &[], true), None);
    }
}
