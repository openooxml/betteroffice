use std::collections::{BTreeMap, BTreeSet};

use crate::wml::W;
use crate::{FidelityError, Part, XmlElement, XmlLimits, is_xml_part, parse_part};

const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

#[derive(PartialEq, Eq)]
struct Boundary {
    story: usize,
    paragraph: Option<usize>,
    start: bool,
    namespace: String,
    attributes: BTreeMap<(String, String), String>,
}

#[derive(Default)]
struct Ranges {
    stories: usize,
    paragraphs: usize,
    boundaries: Vec<Boundary>,
    opened: BTreeSet<(usize, String)>,
    closed: BTreeSet<(usize, String)>,
    invalid: bool,
}

impl Ranges {
    fn visit(&mut self, node: &XmlElement, mut story: usize, mut paragraph: Option<usize>) {
        if matches!(node.namespace.as_str(), W | STRICT) {
            match node.local.as_str() {
                "comment" | "footnote" | "endnote" | "txbxContent" => {
                    self.stories += 1;
                    story = self.stories;
                    paragraph = None;
                }
                "p" => {
                    self.paragraphs += 1;
                    paragraph = Some(self.paragraphs);
                }
                "permStart" | "permEnd" => {
                    let start = node.local == "permStart";
                    let id = node.attribute(&node.namespace, "id").unwrap_or_default();
                    let key = (story, id.to_owned());
                    self.invalid |= id.trim().is_empty()
                        || if start {
                            !self.opened.insert(key)
                        } else {
                            !self.opened.contains(&key) || !self.closed.insert(key)
                        };
                    self.boundaries.push(Boundary {
                        story,
                        paragraph,
                        start,
                        namespace: node.namespace.clone(),
                        attributes: node
                            .attributes
                            .iter()
                            .map(|a| ((a.namespace.clone(), a.local.clone()), a.value.clone()))
                            .collect(),
                    });
                }
                _ => {}
            }
        }
        for child in node.element_children() {
            self.visit(child, story, paragraph);
        }
    }
}

fn inventory(
    parts: &[Part],
    side: &str,
    findings: &mut Vec<String>,
) -> Result<BTreeMap<String, Vec<Boundary>>, FidelityError> {
    let mut result = BTreeMap::new();
    for (part, bytes) in parts {
        if !is_xml_part(part) || !bytes.windows(4).any(|s| s == b"perm") {
            continue;
        }
        let root = parse_part(bytes, part, &XmlLimits::default())?;
        let mut ranges = Ranges::default();
        ranges.visit(&root, 0, None);
        if ranges.invalid || ranges.opened != ranges.closed {
            findings.push(format!("invalid permission range in {side}: {part}"));
        }
        if !ranges.boundaries.is_empty() && result.insert(part.clone(), ranges.boundaries).is_some()
        {
            findings.push(format!("duplicate permission part in {side}: {part}"));
        }
    }
    Ok(result)
}

pub(crate) fn findings(before: &[Part], after: &[Part]) -> Result<Vec<String>, FidelityError> {
    let mut findings = Vec::new();
    let old = inventory(before, "source", &mut findings)?;
    let new = inventory(after, "output", &mut findings)?;
    for part in old.keys().chain(new.keys()).collect::<BTreeSet<_>>() {
        if old.get(part) != new.get(part) {
            findings.push(format!("permission boundaries changed: {part}"));
        }
    }
    Ok(findings)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{compare_packages, roundtrip_findings};

    const START: &str = r#"<w:permStart w:id="7" w:edGrp="everyone"/>"#;
    const END: &str = r#"<w:permEnd w:id="7"/>"#;

    fn package(body: &str) -> Vec<Part> {
        vec![(
            "word/document.xml".into(),
            format!(r#"<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>"#)
                .into_bytes(),
        )]
    }

    #[test]
    fn permission_boundaries_survive_a_text_edit_across_paragraphs() {
        let before = package(&format!("<w:p>{START}</w:p><w:p>{END}</w:p>"));
        let after = package(&format!(
            r#"<w:p><d:permStart xmlns:d="{W}" d:edGrp="everyone" d:id="7"/><w:r><w:t>More</w:t></w:r></w:p><w:p>{END}</w:p>"#
        ));
        assert!(
            compare_packages(&before, &after)
                .unwrap()
                .permission_findings
                .is_empty()
        );
    }

    #[test]
    fn permission_findings_include_lost_pairs_changed_ids_owners_and_order() {
        let pair = format!("{START}{END}");
        let other = pair.replace('7', "8");
        let before = package(&format!("<w:p>{pair}{other}</w:p>"));
        for changed in [
            pair.clone(),
            format!("{other}{pair}"),
            format!("{}{other}", pair.replace('7', "9")),
            format!("{}{other}", pair.replace("everyone", "editors")),
            format!("{pair}</w:p><w:p>{other}"),
        ] {
            let after = package(&format!("<w:p>{changed}</w:p>"));
            assert!(
                !compare_packages(&before, &after)
                    .unwrap()
                    .permission_findings
                    .is_empty()
            );
            assert!(
                roundtrip_findings(&before, &after)
                    .unwrap()
                    .iter()
                    .any(|v| v.contains("permission boundaries"))
            );
        }
    }

    #[test]
    fn permission_pairs_are_scoped_and_may_overlap() {
        let crossed = format!(
            "{START}{}{END}{}",
            START.replace('7', "8"),
            END.replace('7', "8")
        );
        let input = package(&crossed);
        assert!(findings(&input, &input).unwrap().is_empty());
        for malformed in [
            END.to_owned(),
            START.to_owned(),
            format!("{END}{START}"),
            format!("{START}{START}{END}{END}"),
            format!("{START}{}", END.replace('7', "8")),
            format!("{START}<w:txbxContent>{END}</w:txbxContent>"),
            "<w:permStart/><w:permEnd/>".to_owned(),
            r#"<w:permStart id="7"/><w:permEnd id="7"/>"#.to_owned(),
        ] {
            let input = package(&malformed);
            let comparison = compare_packages(&input, &input).unwrap();
            assert!(comparison.is_identical());
            assert!(!comparison.permission_findings.is_empty());
        }
    }
}
