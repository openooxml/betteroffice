use std::collections::BTreeMap;
use std::slice;

use ooxml_fidelity::{Census, Part, XmlElement, element_census, is_xml_part, losses, parse_part};
use ooxml_opc::unzip_parts;
use serde::{Deserialize, Serialize};

use crate::{
    DocumentToolError, DocxAgentDocument, PptxAgentPresentation, Result, XlsxAgentWorkbook,
};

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
    pub name: String,
    pub source: u64,
    pub saved: u64,
}

impl DocxAgentDocument {
    /// Saves, opens the result and compares each part with `source`, the original file: an
    /// attached document does not retain it. `lost` counts elements in the parts that stay, by
    /// name: it includes what the edits deleted, and what they added can hide a loss.
    pub fn verify(&self, source: &[u8], proposal: Option<&str>) -> Result<VerifyReport> {
        let bytes = self.export(proposal)?;
        betteroffice_docx::Document::open(&bytes)?;
        verify(source, &bytes)
    }
}

impl PptxAgentPresentation {
    /// Saves, opens the result and compares each part with `source`, the original file: an
    /// attached presentation does not retain it. `lost` counts elements in the parts that stay, by
    /// name: it includes what the edits deleted, and what they added can hide a loss.
    pub fn verify(&self, source: &[u8], proposal: Option<&str>) -> Result<VerifyReport> {
        let bytes = self.export(proposal)?;
        betteroffice_pptx::Presentation::open(&bytes)?;
        verify(source, &bytes)
    }
}

impl XlsxAgentWorkbook {
    /// Saves, opens the result and compares each part with `source`, the original file: an
    /// attached workbook does not retain it. `lost` counts elements in the parts that stay, by
    /// name: it includes what the edits deleted, and what they added can hide a loss.
    pub fn verify(&self, source: &[u8], proposal: Option<&str>) -> Result<VerifyReport> {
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
    let mut saved = saved.into_iter().peekable();
    let mut parts = PartChanges::default();
    let mut lost = Vec::new();
    let mut unchecked = vec![
        "visual fidelity".to_owned(),
        "semantic correctness".to_owned(),
        "text and attribute values".to_owned(),
    ];
    for before in source {
        while let Some((name, _)) = saved.next_if(|part| part.0 < before.0) {
            parts.added.push(name);
        }
        let Some(after) = saved.next_if(|part| part.0 == before.0) else {
            parts.removed.push(before.0);
            continue;
        };
        if before.1 == after.1 {
            parts.identical += 1;
            continue;
        }
        match part_losses(&before, &after) {
            Some(losses) => lost.extend(losses),
            None => unchecked.push(format!("the content of {}", before.0)),
        }
        parts.changed.push(before.0);
    }
    parts.added.extend(saved.map(|(name, _)| name));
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

fn part_losses(source: &Part, saved: &Part) -> Option<Vec<StructureLoss>> {
    if !is_xml_part(&source.0) {
        return None;
    }
    let dropped = losses(&census(source)?, &census(saved)?);
    if dropped.is_empty() {
        return Some(Vec::new());
    }
    let root = parse_part(&source.1, &source.0, &Default::default()).ok()?;
    let mut prefixes = BTreeMap::new();
    collect_prefixes(&root, &mut prefixes);
    let mut lost = Vec::with_capacity(dropped.len());
    for loss in dropped {
        let name = match prefixes.get(&loss.namespace) {
            Some(prefix) if !prefix.is_empty() => format!("{prefix}:{}", loss.local),
            _ => loss.local,
        };
        lost.push(StructureLoss {
            part: source.0.clone(),
            name,
            source: loss.before as u64,
            saved: loss.after as u64,
        });
    }
    Some(lost)
}

fn census(part: &Part) -> Option<Census> {
    let mut counts = Census::new();
    for ((uri, local), count) in element_census(slice::from_ref(part)).ok()? {
        *counts.entry((namespace(uri), local)).or_default() += count;
    }
    Some(counts)
}

fn namespace(uri: String) -> String {
    if let Some(path) = uri.strip_prefix("http://purl.oclc.org/ooxml/")
        && let Some((family, name)) = path.split_once('/')
    {
        return format!("http://schemas.openxmlformats.org/{family}/2006/{name}");
    }
    uri
}

fn collect_prefixes<'a>(element: &'a XmlElement, prefixes: &mut BTreeMap<String, &'a str>) {
    for (prefix, uri) in &element.bindings {
        prefixes.entry(namespace(uri.clone())).or_insert(prefix);
    }
    for child in element.element_children() {
        collect_prefixes(child, prefixes);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn part(name: &str, body: &str) -> Part {
        (name.to_owned(), body.as_bytes().to_vec())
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
        assert_eq!(report.lost.len(), 2);
    }
}
