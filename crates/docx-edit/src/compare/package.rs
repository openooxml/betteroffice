//! Package inspection: content types, tracked changes, inspection limits and parts outside the
//! main document.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use docx_parse::namespaces::{W, W14, W15};
use docx_parse::{XmlElement, XmlNode};

use super::xml::{Namespaces, W_STRICT, canonical, canonical_string, is_revision, w_text_units};
use super::{CompareDiagnosticCode, CompareInput, Diagnostics, Package, Stop, fonts, location};
use crate::structured::Severity;
use crate::structured::source::relationship_part;

const CORE: &str = "application/vnd.openxmlformats-package.core-properties+xml";
const EXTENDED: &str = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const WORD: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
const SETTINGS: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const WEB_SETTINGS: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml";
pub(super) const FORMATTING_DIFFERENCE: &str = "shared formatting definitions differ";

pub(crate) fn parse(bytes: &[u8], part: &str) -> Option<docx_parse::XmlDocument> {
    let limits = docx_parse::ParseLimits::default();
    docx_parse::parse_xml(bytes, part, &mut docx_parse::ParseBudget::new(&limits)).ok()
}

/// Each part's content type by `[Content_Types].xml`, or `None` when that part is unusable.
pub(crate) fn content_types(parts: &[(String, Vec<u8>)]) -> Option<HashMap<String, String>> {
    let (_, bytes) = parts
        .iter()
        .find(|(path, _)| path == "[Content_Types].xml")?;
    let document = parse(bytes, "[Content_Types].xml")?;
    let root = document.root()?;
    let mut defaults = HashMap::new();
    let mut overrides = HashMap::new();
    for child in root.child_elements() {
        let content_type = child.attribute(None, "ContentType");
        match (child.local_name(), content_type) {
            ("Default", Some(content_type)) => {
                let extension = child.attribute(None, "Extension")?.to_ascii_lowercase();
                defaults.insert(extension, content_type.to_owned());
            }
            ("Override", Some(content_type)) => {
                let name = child.attribute(None, "PartName")?;
                let name = name.strip_prefix('/').unwrap_or(name).to_ascii_lowercase();
                overrides.insert(name, content_type.to_owned());
            }
            _ => {}
        }
    }
    let mut types = HashMap::with_capacity(parts.len());
    for (path, _) in parts {
        if path == "[Content_Types].xml" {
            continue;
        }
        let lower = path.to_ascii_lowercase();
        let extension = lower.rsplit_once('.').map(|(_, extension)| extension);
        let content_type = overrides
            .get(&lower)
            .or_else(|| extension.and_then(|extension| defaults.get(extension)))?;
        types.insert(path.clone(), content_type.clone());
    }
    Some(types)
}

pub(crate) fn is_xml(content_type: &str) -> bool {
    let content_type = content_type.to_ascii_lowercase();
    content_type.ends_with("+xml")
        || content_type == "application/xml"
        || content_type == "text/xml"
}

/// Paragraphs and text an inspection may still read: per input and combined.
pub(crate) struct InspectionBudget {
    pub paragraphs: usize,
    pub max_paragraphs: usize,
    pub text_units: usize,
}

/// Whether `bytes` open like an XML document.
fn looks_like_xml(bytes: &[u8]) -> bool {
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    bytes.iter().find(|byte| !byte.is_ascii_whitespace()) == Some(&b'<')
}

/// Parses every part of `package` that its content type or its content says is XML, refusing
/// tracked changes and unreadable XML-typed parts and charging paragraphs (per input) and text
/// (combined) to `budget` as it reads. Returns whether properties may be shown.
pub(crate) fn scan(
    package: &Package,
    budget: &mut InspectionBudget,
    diagnostics: &mut Diagnostics,
) -> Result<bool, Stop> {
    let mut shows_properties = false;
    budget.paragraphs = budget.max_paragraphs;
    let name = package.name();
    for (path, bytes) in &package.parts {
        let typed = package
            .content_types
            .get(path)
            .is_some_and(|content_type| is_xml(content_type));
        if !typed && !looks_like_xml(bytes) {
            continue;
        }
        let Some(document) = parse(bytes, path) else {
            if !typed {
                continue;
            }
            diagnostics.block(
                CompareDiagnosticCode::InvalidDocx,
                format!("{path} in the {name} document is not readable XML"),
                vec![location(package.input, Some(path), None)],
            )?;
            return Err(Stop);
        };
        let Some(root) = document.root() else {
            continue;
        };
        let mut walk = Walk {
            ns: Namespaces::default(),
            path: Vec::new(),
            revision: None,
            fields: Fields::default(),
            budget,
        };
        if walk.visit(root).is_err() {
            return Err(diagnostics.exhausted(format!(
                "the {name} document holds more paragraphs or text than maxParagraphs and maxTextUnits allow"
            )));
        }
        shows_properties |= walk.fields.shown || !walk.fields.stack.is_empty();
        if let Some((element_path, element)) = walk.revision {
            diagnostics.block(
                CompareDiagnosticCode::ExistingRevisions,
                format!(
                    "{path} in the {name} document already holds tracked changes (w:{element}); accept or reject them first"
                ),
                vec![location(package.input, Some(path), Some(element_path))],
            )?;
        }
    }
    Ok(shows_properties)
}

#[derive(Default)]
struct Fields {
    stack: Vec<bool>,
    code: String,
    shown: bool,
}

impl Fields {
    fn append(&mut self, text: &str) {
        self.code.extend(
            text.chars()
                .filter(char::is_ascii_alphabetic)
                .map(|ch| ch.to_ascii_uppercase()),
        );
    }

    fn finish(&mut self) {
        const NAMES: &[&str] = &[
            "TITLE",
            "SUBJECT",
            "AUTHOR",
            "KEYWORDS",
            "COMMENTS",
            "DOCPROPERTY",
            "INFO",
            "LASTSAVEDBY",
            "CREATEDATE",
            "SAVEDATE",
            "PRINTDATE",
            "EDITTIME",
            "REVNUM",
            "TEMPLATE",
            "INCLUDE",
            "AUTOTEXT",
            "GLOSSARY",
        ];
        self.shown = NAMES.iter().any(|&name| self.code.contains(name));
        self.code.clear();
    }

    fn visit(&mut self, element: &XmlElement, ns: &Namespaces, name: (Option<&str>, &str)) {
        if self.shown {
            return;
        }
        let open = self.stack.last() == Some(&true);
        match name {
            (_, "dataBinding") | (Some(W | W_STRICT), "altChunk" | "subDoc") => self.shown = true,
            (uri, _) if open && !matches!(uri, Some(W | W_STRICT | W14)) => self.shown = true,
            (Some(W | W_STRICT), "t") if open => self.shown = true,
            (Some(W | W_STRICT), "fldSimple") => {
                let mut instructions = element.attributes.iter().filter(|(key, _)| {
                    !key.starts_with("xmlns:") && docx_parse::xml::local_name(key) == "instr"
                });
                if let Some((_, code)) = instructions.next()
                    && !open
                    && instructions.next().is_none()
                {
                    self.append(code);
                    self.finish();
                } else {
                    self.shown = true;
                }
            }
            (Some(W | W_STRICT), "fldChar") => {
                let kind = element.attributes.iter().find_map(|(key, value)| {
                    matches!(ns.resolve(key, true), (Some(W | W_STRICT), "fldCharType"))
                        .then_some(value.as_str())
                });
                match kind {
                    Some("begin") if !open => self.stack.push(true),
                    Some("separate") if open => {
                        *self.stack.last_mut().unwrap() = false;
                        self.finish();
                    }
                    Some("end") => match self.stack.pop() {
                        Some(true) => self.finish(),
                        Some(false) => {}
                        None => self.shown = true,
                    },
                    _ => self.shown = true,
                }
            }
            (Some(W | W_STRICT), "instrText") if open => {
                for child in &element.children {
                    match child {
                        XmlNode::Text(text) | XmlNode::CData(text) => self.append(text),
                        XmlNode::Element(_) => self.shown = true,
                    }
                }
            }
            (Some(W | W_STRICT), "instrText") => self.shown = true,
            _ => {}
        }
    }
}

struct Walk<'a> {
    ns: Namespaces,
    path: Vec<u32>,
    revision: Option<(Vec<u32>, String)>,
    fields: Fields,
    budget: &'a mut InspectionBudget,
}

struct Exhausted;

impl Walk<'_> {
    fn visit(&mut self, element: &XmlElement) -> Result<(), Exhausted> {
        let mark = self.ns.enter(element);
        let name = self.ns.resolve(&element.name, false);
        if let (Some(W | W_STRICT), local) = name {
            if self.revision.is_none() && is_revision(local) {
                self.revision = Some((self.path.clone(), local.to_owned()));
            }
            if local == "p" {
                self.budget.paragraphs = self.budget.paragraphs.checked_sub(1).ok_or(Exhausted)?;
            }
            if let Some(units) = w_text_units(local, element) {
                self.budget.text_units =
                    self.budget.text_units.checked_sub(units).ok_or(Exhausted)?;
            }
        }
        self.fields.visit(element, &self.ns, name);
        let mut index = 0u32;
        for child in &element.children {
            if let XmlNode::Element(child) = child {
                self.path.push(index);
                let result = self.visit(child);
                self.path.pop();
                result?;
                index += 1;
            }
        }
        self.ns.leave(mark);
        Ok(())
    }
}

enum Bookkeeping {
    /// Revision history and statistics.
    Counter,
    /// Visible through fields or bindings.
    Property,
    /// Editing state or web export only.
    Setting,
}

fn bookkeeping(content_type: &str, uri: Option<&str>, local: &str) -> Option<Bookkeeping> {
    use Bookkeeping::{Counter, Property, Setting};

    const CP: &str = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    const DC: &str = "http://purl.org/dc/elements/1.1/";
    const TERMS: &str = "http://purl.org/dc/terms/";
    const APP: &str = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
    match (content_type, uri?, local) {
        (CORE, TERMS, "modified")
        | (CORE, CP, "lastModifiedBy" | "revision" | "lastPrinted")
        | (EXTENDED, APP, "TotalTime" | "Pages" | "Words" | "Lines" | "Paragraphs")
        | (EXTENDED, APP, "Characters" | "CharactersWithSpaces")
        | (SETTINGS, W | W_STRICT, "rsids") => Some(Counter),
        (CORE, DC, "title" | "subject" | "creator" | "description" | "language" | "identifier")
        | (CORE, TERMS, "created")
        | (CORE, CP, "keywords" | "category" | "contentStatus" | "version")
        | (EXTENDED, APP, "Application" | "AppVersion" | "Template" | "Company" | "Manager")
        | (EXTENDED, APP, "HeadingPairs" | "TitlesOfParts" | "ScaleCrop")
        | (EXTENDED, APP, "LinksUpToDate" | "SharedDoc") => Some(Property),
        (SETTINGS, W | W_STRICT, "proofState" | "zoom")
        | (SETTINGS, W14 | W15, "docId")
        | (WEB_SETTINGS, W | W_STRICT, "optimizeForBrowser" | "relyOnVML" | "allowPNG")
        | (WEB_SETTINGS, W | W_STRICT, "doNotRelyOnCSS" | "doNotSaveAsSingleFile")
        | (WEB_SETTINGS, W | W_STRICT, "doNotOrganizeInFolder" | "doNotUseLongFileNames")
        | (WEB_SETTINGS, W | W_STRICT, "pixelsPerInch" | "targetScreenSz")
        | (WEB_SETTINGS, W | W_STRICT, "saveSmartTagsAsXml" | "encoding") => Some(Setting),
        _ => None,
    }
}

fn metadata_difference(
    path: &str,
    content_type: &str,
    left: &[u8],
    right: &[u8],
) -> Option<(String, bool)> {
    if !matches!(content_type, CORE | EXTENDED | SETTINGS | WEB_SETTINGS) {
        return None;
    }
    let mut fields = BTreeMap::new();
    let mut without_metadata = |bytes: &[u8], side: usize| {
        let mut root = parse(bytes, path)?.roots.into_iter().next()?;
        let mut ns = Namespaces::default();
        let mark = ns.enter(&root);
        root.children.retain(|child| {
            let XmlNode::Element(element) = child else {
                return true;
            };
            let mark = ns.enter(element);
            let (uri, local) = ns.resolve(&element.name, false);
            let kind = bookkeeping(content_type, uri, local);
            ns.leave(mark);
            let Some(kind) = kind else {
                return true;
            };
            let (_, values) = fields
                .entry(element.local_name().to_owned())
                .or_insert_with(|| (kind, [String::new(), String::new()]));
            canonical(element, &mut ns, &mut values[side]);
            false
        });
        ns.leave(mark);
        Some(canonical_string(&root, &mut ns))
    };
    if without_metadata(left, 0)? != without_metadata(right, 1)? {
        return None;
    }
    fields.retain(|_, (_, values)| values[0] != values[1]);
    if fields
        .values()
        .all(|(kind, _)| matches!(kind, Bookkeeping::Counter))
    {
        return Some((String::new(), false));
    }
    let guarded = fields
        .values()
        .any(|(kind, _)| matches!(kind, Bookkeeping::Property));
    Some((fields.into_keys().collect::<Vec<_>>().join(", "), guarded))
}

fn classify(
    path: &str,
    content_type: Option<&str>,
    document_part: &str,
) -> (CompareDiagnosticCode, &'static str) {
    let kind = content_type
        .and_then(|content_type| content_type.strip_prefix(WORD))
        .unwrap_or_default();
    if matches!(
        kind,
        "header+xml"
            | "footer+xml"
            | "footnotes+xml"
            | "endnotes+xml"
            | "comments+xml"
            | "commentsExtended+xml"
            | "commentsIds+xml"
            | "commentsExtensible+xml"
            | "people+xml"
            | "document.glossary+xml"
    ) {
        (
            CompareDiagnosticCode::OutOfScopeChange,
            "content outside the body is not compared",
        )
    } else if matches!(
        kind,
        "styles+xml" | "stylesWithEffects+xml" | "numbering+xml" | "fontTable+xml"
    ) || content_type == Some("application/vnd.openxmlformats-officedocument.theme+xml")
    {
        (
            CompareDiagnosticCode::FormattingChange,
            FORMATTING_DIFFERENCE,
        )
    } else if path == relationship_part(document_part) {
        (
            CompareDiagnosticCode::StructureChange,
            "the main document's relationships differ",
        )
    } else {
        (
            CompareDiagnosticCode::OpaquePartChange,
            "a package part differs and is not compared",
        )
    }
}

/// Diagnoses every difference between the packages outside the main document part.
pub(super) fn compare_parts(
    original: &Package,
    revised: &Package,
    shows_properties: bool,
    diagnostics: &mut Diagnostics,
) -> Result<Option<fonts::Plan>, Stop> {
    fn index(package: &Package) -> HashMap<&str, &[u8]> {
        package
            .parts
            .iter()
            .map(|(path, bytes)| (path.as_str(), bytes.as_slice()))
            .collect()
    }
    let (before, after) = (index(original), index(revised));
    let paths: BTreeSet<&str> = before.keys().chain(after.keys()).copied().collect();
    let mut metadata = Vec::new();
    let mut fonts = None;
    for path in paths {
        let (left, right) = (before.get(path).copied(), after.get(path).copied());
        if path == original.document_part && path == revised.document_part {
            continue;
        }
        if left == right {
            continue;
        }
        let content_type = original
            .content_types
            .get(path)
            .or_else(|| revised.content_types.get(path))
            .map(String::as_str);
        let (code, mut reason) = classify(path, content_type, &original.document_part);
        if let (Some(left), Some(right), Some(kind)) = (left, right, content_type)
            && original.content_types.get(path) == revised.content_types.get(path)
        {
            if kind.strip_prefix(WORD) == Some("fontTable+xml")
                && fonts.is_none()
                && let Some(plan) = fonts::Plan::inspect(path, left, right)
            {
                fonts = Some(plan);
                continue;
            }
            if let Some((names, guarded)) = metadata_difference(path, kind, left, right) {
                if shows_properties && guarded {
                    reason = "the document may show its properties in a field, a bound content control or imported content";
                } else {
                    metadata.push((path, names));
                    continue;
                }
            }
        }
        let message = match (left, right) {
            (None, _) => format!("{path} exists only in the revised document: {reason}"),
            (_, None) => format!("{path} exists only in the original document: {reason}"),
            _ => format!("{path} differs: {reason}"),
        };
        let mut locations = Vec::new();
        if left.is_some() {
            locations.push(location(CompareInput::Original, Some(path), None));
        }
        if right.is_some() {
            locations.push(location(CompareInput::Revised, Some(path), None));
        }
        diagnostics.block(code, message, locations)?;
    }
    if original.document_part != revised.document_part {
        diagnostics.block(
            CompareDiagnosticCode::StructureChange,
            "the main document parts have different names",
            vec![
                location(CompareInput::Original, Some(&original.document_part), None),
                location(CompareInput::Revised, Some(&revised.document_part), None),
            ],
        )?;
    }
    for (path, names) in metadata {
        let message = if names.is_empty() {
            format!("{path} differs only in bookkeeping; the original's is kept")
        } else {
            format!("{path} differs in {names}; the original's values are kept")
        };
        diagnostics.push(
            CompareDiagnosticCode::MetadataDifference,
            Severity::Info,
            message,
            vec![location(CompareInput::Revised, Some(path), None)],
        )?;
    }
    Ok(fonts)
}
