use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::rc::Rc;

use ooxml_fidelity::{Census, Part, XmlElement, is_xml_part, losses, parse_part};
use ooxml_opc::unzip_parts;
use serde::{Deserialize, Serialize};

use crate::{
    DocumentToolError, DocxAgentDocument, PptxAgentPresentation, Result, XlsxAgentWorkbook,
    open_docx,
};

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct VerifyReport {
    pub reopened: bool,
    pub bytes: u64,
    pub checks: Vec<String>,
    pub unchecked: Vec<String>,
    pub parts: PartChanges,
    pub lost: Vec<StructureLoss>,
}

#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PartChanges {
    pub identical: u32,
    pub changed: Vec<String>,
    pub added: Vec<String>,
    pub removed: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct StructureLoss {
    pub part: String,
    /// An element, or the ID of a relationship that the part names and does not have.
    pub name: String,
    pub source: u64,
    pub saved: u64,
}

#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct VerifyOptions {
    /// Whether a Word document is compared with the file it was opened from. Yes when absent.
    pub structure: Option<bool>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ReopenReport {
    pub reopened: bool,
    pub bytes: u64,
    /// In all stories of a Word document.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub paragraphs: Option<usize>,
    pub checks: Vec<String>,
    pub unchecked: Vec<String>,
    /// Of a Word document that was compared with its file.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub parts: Option<PartChanges>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub lost: Option<Vec<StructureLoss>>,
}

impl ReopenReport {
    fn of(bytes: &[u8], unchecked: &[&str]) -> Self {
        let names = |names: &[&str]| names.iter().map(|name| name.to_string()).collect();
        Self {
            reopened: true,
            bytes: bytes.len() as u64,
            paragraphs: None,
            checks: names(&["save", "reopen"]),
            unchecked: names(unchecked),
            parts: None,
            lost: None,
        }
    }
}

impl DocxAgentDocument {
    /// Saves the document, or what a proposal would make of it, and opens the result. Compares it
    /// with the file the document was opened from: see [`Self::verify_against`].
    pub fn verify(&self, proposal: Option<&str>, options: &VerifyOptions) -> Result<ReopenReport> {
        let bytes = self.export(proposal)?;
        let reopened = open_docx(&bytes)?.overview(&Default::default())?;
        let mut report = ReopenReport::of(&bytes, &["visual fidelity", "semantic correctness"]);
        report.paragraphs = Some(reopened.paragraphs);
        if options.structure == Some(false) {
            report.unchecked.push("structure".to_owned());
            return Ok(report);
        }
        let compared = verify(self.document().source_bytes(), &bytes)?;
        let unread = compared.unchecked.into_iter();
        let unread = unread.filter(|what| what.starts_with("the content of "));
        report.unchecked.extend(unread);
        report.checks = compared.checks;
        (report.parts, report.lost) = (Some(compared.parts), Some(compared.lost));
        Ok(report)
    }

    /// Saves, opens the result and compares each part with `source`, the original file: an
    /// attached document does not retain it. `lost` counts elements in the parts that stay, by
    /// name: it includes what the edits deleted, and what they added can hide a loss.
    pub fn verify_against(&self, source: &[u8], proposal: Option<&str>) -> Result<VerifyReport> {
        let bytes = self.export(proposal)?;
        betteroffice_docx::Document::open(&bytes)?;
        verify(source, &bytes)
    }
}

impl PptxAgentPresentation {
    /// Saves the presentation, or what a proposal would make of it, and opens the result.
    pub fn verify(&self, proposal: Option<&str>) -> Result<ReopenReport> {
        let bytes = self.export(proposal)?;
        betteroffice_pptx::Presentation::open(&bytes)?;
        let unchecked = ["visual fidelity", "semantic correctness"];
        Ok(ReopenReport::of(&bytes, &unchecked))
    }

    /// Saves, opens the result and compares each part with `source`, the original file: an
    /// attached presentation does not retain it. `lost` counts elements in the parts that stay, by
    /// name: it includes what the edits deleted, and what they added can hide a loss.
    pub fn verify_against(&self, source: &[u8], proposal: Option<&str>) -> Result<VerifyReport> {
        let bytes = self.export(proposal)?;
        betteroffice_pptx::Presentation::open(&bytes)?;
        verify(source, &bytes)
    }
}

impl XlsxAgentWorkbook {
    /// Saves the workbook, or what a proposal would make of it, and opens the result.
    pub fn verify(&self, proposal: Option<&str>) -> Result<ReopenReport> {
        let bytes = self.export(proposal)?;
        betteroffice_xlsx::Workbook::open(&bytes)?;
        let unchecked = [
            "visual fidelity",
            "semantic correctness",
            "formula correctness",
        ];
        Ok(ReopenReport::of(&bytes, &unchecked))
    }

    /// Saves, opens the result and compares each part with `source`, the original file: an
    /// attached workbook does not retain it. `lost` counts elements in the parts that stay, by
    /// name: it includes what the edits deleted, and what they added can hide a loss.
    pub fn verify_against(&self, source: &[u8], proposal: Option<&str>) -> Result<VerifyReport> {
        let bytes = self.export(proposal)?;
        betteroffice_xlsx::Workbook::open(&bytes)?;
        verify(source, &bytes)
    }
}

fn verify(source: &[u8], saved: &[u8]) -> Result<VerifyReport> {
    let source = unzip_parts(source).map_err(|_| {
        DocumentToolError::new("INVALID_ARGUMENT", "The source is not an Office file.")
    })?;
    let bytes = saved.len() as u64;
    let saved = unzip_parts(saved).map_err(DocumentToolError::engine)?;
    Ok(compare_parts(source, saved, bytes))
}

fn compare_parts(mut source: Vec<Part>, mut saved: Vec<Part>, bytes: u64) -> VerifyReport {
    source.sort_by(|a, b| a.0.cmp(&b.0));
    saved.sort_by(|a, b| a.0.cmp(&b.0));
    let (was, is) = (Package::new(&source), Package::new(&saved));
    let mut saved = saved.iter().peekable();
    let mut parts = PartChanges::default();
    let mut lost = Vec::new();
    let mut unchecked = vec![
        "visual fidelity".to_owned(),
        "semantic correctness".to_owned(),
        "text and attribute values".to_owned(),
    ];
    for before in &source {
        while let Some((name, _)) = saved.next_if(|part| part.0 < before.0) {
            parts.added.push(name.clone());
        }
        let Some(after) = saved.next_if(|part| part.0 == before.0) else {
            parts.removed.push(before.0.clone());
            continue;
        };
        if before.1 == after.1 {
            parts.identical += 1;
            continue;
        }
        match part_losses(&was, &is, [before, after]) {
            Some(losses) => lost.extend(losses),
            None => unchecked.push(format!("the content of {}", before.0)),
        }
        parts.changed.push(before.0.clone());
    }
    parts.added.extend(saved.map(|(name, _)| name.clone()));
    let touched = [&parts.changed, &parts.added, &parts.removed];
    let owners: BTreeSet<_> = touched
        .into_iter()
        .flatten()
        .map(|name| owner(name))
        .collect();
    for after in owners.iter().filter_map(|name| is.find(name)) {
        let part = &after.0;
        let now = is.broken_references(after);
        let before = was
            .find(part)
            .map_or(Some(BTreeSet::new()), |one| was.broken_references(one));
        match (now, before) {
            (Some(now), _) if now.is_empty() => {}
            (Some(now), Some(before)) => {
                lost.extend(now.difference(&before).map(|id| StructureLoss {
                    part: part.clone(),
                    name: id.clone(),
                    source: 1,
                    saved: 0,
                }))
            }
            _ if !names_relationships(part) => {}
            _ => {
                let what = format!("the content of {part}");
                if !unchecked.contains(&what) {
                    unchecked.push(what);
                }
            }
        }
    }
    lost.sort_by(|a, b| (&a.part, &a.name).cmp(&(&b.part, &b.name)));
    VerifyReport {
        reopened: true,
        bytes,
        checks: vec!["save".into(), "reopen".into(), "structure".into()],
        unchecked,
        parts,
        lost,
    }
}

fn part_losses(
    was: &Package,
    is: &Package,
    [source, saved]: [&Part; 2],
) -> Option<Vec<StructureLoss>> {
    if !is_xml_part(&source.0) {
        return None;
    }
    let (before, after) = (was.content(source)?, is.content(saved)?);
    let joined = after.lines.saturating_sub(before.lines);
    let dropped = losses(&before.census, &after.census).into_iter();
    let dropped = dropped.filter(|loss| {
        let paragraph = loss.namespace == WORD && loss.local == "p";
        !paragraph || loss.before - loss.after > joined
    });
    let dropped = dropped.map(|loss| StructureLoss {
        part: source.0.clone(),
        name: match before.prefixes.get(&loss.namespace) {
            Some(prefix) if !prefix.is_empty() => format!("{prefix}:{}", loss.local),
            _ => loss.local,
        },
        source: loss.before as u64,
        saved: loss.after as u64,
    });
    Some(dropped.collect())
}

/// The part whose relationships `name` holds, or else `name` itself, in small letters.
fn owner(name: &str) -> String {
    let name = name.to_ascii_lowercase();
    let rels = name.strip_suffix(".rels");
    let place = rels.and_then(|rest| rest.rsplit_once("_rels/"));
    place.map_or_else(|| name.clone(), |(folder, file)| format!("{folder}{file}"))
}

fn names_relationships(part: &str) -> bool {
    let name = part.to_ascii_lowercase();
    is_xml_part(&name) || name.ends_with(".vml")
}

/// The parts of a file by name, without regard to capitals. Each is read once at most.
struct Package<'a> {
    parts: HashMap<String, &'a Part>,
    contents: RefCell<HashMap<*const Part, Option<Rc<Content>>>>,
}

#[derive(Default)]
struct Content {
    census: Census,
    /// The first prefix of each namespace.
    prefixes: BTreeMap<String, String>,
    /// The IDs of relationships that it names.
    references: BTreeSet<String>,
    /// The IDs of relationships that it holds.
    relationships: BTreeSet<String>,
    /// The line breaks in content controls that hold text alone, whose lines a save writes as one
    /// paragraph.
    lines: usize,
}

impl<'a> Package<'a> {
    fn new(parts: &'a [Part]) -> Self {
        let parts = parts.iter().map(|part| (part.0.to_ascii_lowercase(), part));
        Self {
            parts: parts.collect(),
            contents: RefCell::default(),
        }
    }

    fn find(&self, name: &str) -> Option<&'a Part> {
        self.parts.get(&name.to_ascii_lowercase()).copied()
    }

    fn content(&self, part: &Part) -> Option<Rc<Content>> {
        let mut contents = self.contents.borrow_mut();
        let content = contents.entry(part).or_insert_with(|| {
            if !names_relationships(&part.0) {
                return None;
            }
            #[cfg(test)]
            tests::READ.set(tests::READ.get() + 1);
            let root = parse_part(&part.1, &part.0, &Default::default()).ok()?;
            let mut content = Content::default();
            content.add(&root, false);
            Some(Rc::new(content))
        });
        content.clone()
    }

    /// The IDs of relationships that `part` names and does not have. None where that cannot be read.
    fn broken_references(&self, part: &Part) -> Option<BTreeSet<String>> {
        let mut named = self.content(part)?.references.clone();
        let (folder, file) = match part.0.rsplit_once('/') {
            Some((folder, file)) => (format!("{folder}/"), file),
            None => (String::new(), &*part.0),
        };
        if let Some(rels) = self.find(&format!("{folder}_rels/{file}.rels")) {
            let held = self.content(rels)?;
            named.retain(|id| !held.relationships.contains(id));
        }
        Some(named)
    }
}

impl Content {
    /// Counts `element`, which stands in a content control that holds text alone where `text` says so.
    fn add(&mut self, element: &XmlElement, text: bool) {
        let name = (namespace(element.namespace.clone()), element.local.clone());
        *self.census.entry(name).or_default() += 1;
        for (prefix, uri) in &element.bindings {
            let prefixes = self.prefixes.entry(namespace(uri.clone()));
            prefixes.or_insert_with(|| prefix.clone());
        }
        let named = element
            .attributes
            .iter()
            .filter(|one| !one.value.is_empty());
        let named = named.filter(|one| namespace(one.namespace.clone()) == RELATIONSHIPS);
        self.references.extend(named.map(|one| one.value.clone()));
        if element.local == "Relationship"
            && let Some(id) = element.attribute("", "Id")
        {
            self.relationships.insert(id.to_owned());
        }
        let word = namespace(element.namespace.clone()) == WORD;
        let plain = element.attributes.iter().all(|one| one.local != "type");
        self.lines += usize::from(text && word && element.local == "br" && plain);
        let text = match &*element.local {
            "sdt" if word => holds_text_alone(element),
            _ => text,
        };
        for child in element.element_children() {
            self.add(child, text);
        }
    }
}

fn holds_text_alone(control: &XmlElement) -> bool {
    let mut settings = control.element_children();
    let settings = settings.find(|child| child.local == "sdtPr");
    let mut kinds = settings.into_iter().flat_map(XmlElement::element_children);
    kinds.any(|kind| {
        let kinds = ["text", "date", "dropDownList", "comboBox", "checkbox"];
        kinds.contains(&&*kind.local)
    })
}

fn namespace(uri: String) -> String {
    if let Some(path) = uri.strip_prefix("http://purl.oclc.org/ooxml/")
        && let Some((family, name)) = path.split_once('/')
    {
        return format!("http://schemas.openxmlformats.org/{family}/2006/{name}");
    }
    uri
}

#[cfg(test)]
mod tests {
    use super::*;

    thread_local! {
        /// How often a part was read.
        pub(super) static READ: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    }

    fn part(name: &str, body: &str) -> Part {
        (name.to_owned(), body.as_bytes().to_vec())
    }

    #[test]
    fn the_lines_of_a_text_control_may_become_one_paragraph() {
        let body = |kind: &str, lines: &str| {
            let names = format!(r#"xmlns:w="{WORD}""#);
            let settings = format!("<w:sdtPr>{kind}</w:sdtPr>");
            let control = format!("<w:sdt>{settings}<w:sdtContent>{lines}</w:sdtContent></w:sdt>");
            vec![part(
                "word/document.xml",
                &format!("<w:document {names}>{control}<w:p/></w:document>"),
            )]
        };
        let (two, one) = ("<w:p/><w:p/>", "<w:p><w:r><w:br/></w:r></w:p>");
        let lost = |kind, lines: [&str; 2]| {
            let [source, saved] = lines.map(|lines| body(kind, lines));
            compare_parts(source, saved, 0).lost
        };
        assert!(lost("<w:text/>", [two, one]).is_empty());
        assert_eq!(lost("", [two, one]).len(), 1);
        assert_eq!(lost("<w:text/>", [two, "<w:p/>"]).len(), 1);
        let more = format!("<w:p/>{two}");
        assert_eq!(lost("<w:text/>", [&more, one])[0].name, "w:p");
    }

    #[test]
    fn a_reference_without_its_relationship_is_lost() {
        let names = r#"xmlns:w="w" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        let strict =
            r#"xmlns:w="w" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships""#;
        let body = |names: &str, ids: [&str; 3]| {
            let ids = ids.map(|id| format!(r#"<w:x r:id="{id}"/>"#));
            part(
                "word/document.xml",
                &format!("<w:d {names}>{}</w:d>", ids.concat()),
            )
        };
        let rels = |ids: &[&str]| {
            let ids = ids
                .iter()
                .map(|id| format!(r#"<Relationship Id="{id}" Type="t" Target="x"/>"#));
            let ids: String = ids.collect();
            part(
                "word/_rels/document.xml.rels",
                &format!("<Relationships>{ids}</Relationships>"),
            )
        };
        let source = || vec![body(names, ["a", "gone", "a"]), rels(&["a", "b"])];
        for (saved, lost) in [
            (
                vec![body(names, ["b", "gone", ""]), rels(&["a", "b"])],
                &[][..],
            ),
            (
                vec![body(names, ["c", "gone", ""]), rels(&["a", "b"])],
                &["c"],
            ),
            (
                vec![body(strict, ["c", "a", ""]), rels(&["a", "b"])],
                &["c"],
            ),
            (
                vec![body(names, ["a", "gone", "a"]), rels(&["b", "d"])],
                &["a"],
            ),
            (vec![body(names, ["a", "gone", "a"])], &["a"]),
            (
                vec![
                    body(names, ["a", "gone", "b"]),
                    part(
                        "word/_rels/document.xml.rels",
                        r#"<R><Relationship Id="a"/><NotRelationship Id="b" Type="t" Target="x"/></R>"#,
                    ),
                ],
                &["b"],
            ),
        ] {
            let found = compare_parts(source(), saved, 0).lost.into_iter();
            let found = found.filter(|one| one.part == "word/document.xml");
            assert_eq!(found.map(|one| one.name).collect::<Vec<_>>(), lost);
        }
    }

    #[test]
    fn a_reference_is_found_in_every_part_that_can_have_one() {
        let names =
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        let named = |name: &str, id: &str| part(name, &format!(r#"<x {names} r:id="{id}"/>"#));
        let rels = |name: &str| {
            let held =
                ["a", "b"].map(|id| format!(r#"<Relationship Id="{id}" Type="t" Target="x"/>"#));
            part(
                name,
                &format!("<Relationships>{}</Relationships>", held.concat()),
            )
        };
        let lost = |source: Vec<Part>, saved: Vec<Part>| {
            let report = compare_parts(source, saved, 0);
            let named = report.lost.into_iter().map(|one| (one.part, one.name));
            let told = report.unchecked.into_iter().skip(3);
            (named.collect::<Vec<_>>(), told.collect::<Vec<_>>())
        };
        let nothing = || (Vec::new(), Vec::new());

        let other = "word/_rels/Document.xml.rels";
        let source = vec![named("word/document.xml", "a"), rels(other)];
        let saved = vec![named("word/document.xml", "b"), rels(other)];
        assert_eq!(lost(source, saved), nothing());

        let like = |more: &str| {
            let held = format!(r#"<R><NotRelationship Id="a" Type="t"{more}/></R>"#);
            vec![
                named("word/document.xml", "a"),
                part("word/_rels/document.xml.rels", &held),
            ]
        };
        assert_eq!(lost(like(r#" Target="x""#), like("")), nothing());

        let drawing = "word/drawings/vmlDrawing1.vml";
        let source = vec![
            named(drawing, "a"),
            rels("word/drawings/_rels/vmlDrawing1.vml.rels"),
        ];
        let saved = vec![named(drawing, "a")];
        assert_eq!(
            lost(source, saved),
            (vec![(drawing.to_owned(), "a".to_owned())], Vec::new())
        );

        let source = vec![part("word/document.xml", r#"<x r:id="gone"/>"#)];
        let saved = vec![named("word/document.xml", "gone")];
        let told = vec!["the content of word/document.xml".to_owned()];
        assert_eq!(lost(source, saved), (Vec::new(), told));
    }

    #[test]
    fn a_part_is_read_once_in_each_version() {
        let names =
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        let file = |words: &str, target: &str| {
            let rels = format!(r#"<R><Relationship Id="a" Type="t" Target="{target}"/></R>"#);
            vec![
                part(
                    "word/document.xml",
                    &format!(r#"<d {names} r:id="a">{words}</d>"#),
                ),
                part("word/_rels/document.xml.rels", &rels),
            ]
        };
        READ.set(0);
        let report = compare_parts(file("One", "x"), file("Two", "y"), 0);
        assert_eq!((report.parts.changed.len(), READ.get()), (2, 4));
    }

    #[test]
    fn binary_and_unreadable_changes_are_unchecked() {
        let source = vec![
            part("xl/vbaProject.bin", "a"),
            part("broken.xml", "<root>"),
            part("saved.rels", "<Relationships/>"),
            part("old.xml", "<old/>"),
        ];
        let saved = vec![
            part("saved.rels", "<Relationships>"),
            part("new.xml", "<new/>"),
            part("xl/vbaProject.bin", "b"),
            part("broken.xml", "<root/>"),
        ];
        let report = compare_parts(source, saved, 0);
        assert_eq!(
            report.parts.changed,
            ["broken.xml", "saved.rels", "xl/vbaProject.bin"]
        );
        assert_eq!(report.parts.added, ["new.xml"]);
        assert_eq!(report.parts.removed, ["old.xml"]);
        assert_eq!(
            &report.unchecked[3..],
            [
                "the content of broken.xml",
                "the content of saved.rels",
                "the content of xl/vbaProject.bin",
            ]
        );
        assert!(report.lost.is_empty());
    }

    #[test]
    fn strict_and_transitional_names_share_a_count_in_both_directions() {
        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        let transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mixed = format!(r#"<d xmlns:s="{strict}" xmlns:w="{transitional}"><s:p/><w:p/></d>"#);
        for uri in [strict, transitional] {
            let same = format!(r#"<d xmlns:a="{uri}"><a:p/><a:p/></d>"#);
            let source = vec![part("a.xml", &mixed), part("b.xml", &same)];
            let saved = vec![part("b.xml", &mixed), part("a.xml", &same)];
            let report = compare_parts(source, saved, 0);
            assert_eq!(report.parts.changed, ["a.xml", "b.xml"]);
            assert!(report.lost.is_empty());
            assert_eq!(report.unchecked.len(), 3);
        }
    }

    #[test]
    fn losses_use_source_prefixes_and_sort_by_part_then_name() {
        let source = vec![
            part("z.xml", r#"<root xmlns="urn:d"><item/></root>"#),
            part(
                "a.xml",
                r#"<root xmlns:z="urn:a"><z:p/><alt:p xmlns:alt="urn:z"/></root>"#,
            ),
        ];
        let saved = vec![
            part("z.xml", r#"<root xmlns="urn:d"/>"#),
            part("a.xml", r#"<root xmlns:other="urn:z"/>"#),
        ];
        let report = compare_parts(source, saved, 0);
        let names: Vec<_> = report
            .lost
            .iter()
            .map(|loss| (loss.part.as_str(), loss.name.as_str()))
            .collect();
        assert_eq!(
            names,
            [("a.xml", "alt:p"), ("a.xml", "z:p"), ("z.xml", "item")]
        );
    }

    #[test]
    fn repeated_names_pair_in_input_order() {
        let source = vec![
            part("a.xml", "<b/>"),
            part("b.xml", "<b/>"),
            part("a.xml", "<a/>"),
            part("a.xml", "<c/>"),
        ];
        let saved = vec![
            part("a.xml", "<a/>"),
            part("a.xml", "<b/>"),
            part("b.xml", "<b/>"),
            part("b.xml", "<c/>"),
        ];
        let report = compare_parts(source, saved, 0);
        assert_eq!(report.parts.identical, 1);
        assert_eq!(report.parts.changed, ["a.xml", "a.xml"]);
        assert_eq!(report.parts.added, ["b.xml"]);
        assert_eq!(report.parts.removed, ["a.xml"]);
        let lost = report.lost.iter().map(|one| (&*one.part, &*one.name));
        assert_eq!(lost.collect::<Vec<_>>(), [("a.xml", "a"), ("a.xml", "b")]);
    }
}
