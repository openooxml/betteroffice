use std::collections::{BTreeMap, BTreeSet};

use crate::wml::W;
use crate::{FidelityError, Part, XmlElement, XmlLimits, XmlNode, is_xml_part, parse_part};

const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

#[derive(Debug, PartialEq, Eq)]
struct Boundary {
    story: usize,
    same_paragraph_as_prev: bool,
    start: bool,
    anchor: String,
    namespace: String,
    attributes: BTreeMap<(String, String), String>,
}

struct ParagraphState {
    id: usize,
    content: String,
    ends: Vec<(usize, usize)>,
}

#[derive(Default)]
struct Ranges {
    stories: usize,
    paragraphs: usize,
    last_boundary_paragraph: Option<usize>,
    paragraph_stack: Vec<ParagraphState>,
    boundaries: Vec<Boundary>,
    opened: BTreeSet<(usize, String)>,
    closed: BTreeSet<(usize, String)>,
    invalid: bool,
}

impl Ranges {
    fn visit(&mut self, node: &XmlElement, mut story: usize) {
        let mut entered_paragraph = false;
        let in_wml = matches!(node.namespace.as_str(), W | STRICT);
        if in_wml {
            match node.local.as_str() {
                "comment" | "footnote" | "endnote" | "txbxContent" => {
                    self.stories += 1;
                    story = self.stories;
                }
                "p" => {
                    self.paragraphs += 1;
                    self.paragraph_stack.push(ParagraphState {
                        id: self.paragraphs,
                        content: String::new(),
                        ends: Vec::new(),
                    });
                    entered_paragraph = true;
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
                    let current_para = self.paragraph_stack.last();
                    let paragraph_id = current_para.map(|para| para.id);
                    let same_paragraph_as_prev =
                        paragraph_id.is_some() && paragraph_id == self.last_boundary_paragraph;
                    self.last_boundary_paragraph = paragraph_id;
                    let anchor = if start {
                        current_para
                            .map(|para| para.content.clone())
                            .unwrap_or_default()
                    } else {
                        String::new()
                    };
                    let index = self.boundaries.len();
                    self.boundaries.push(Boundary {
                        story,
                        same_paragraph_as_prev,
                        start,
                        anchor,
                        namespace: node.namespace.clone(),
                        attributes: node
                            .attributes
                            .iter()
                            .map(|a| ((a.namespace.clone(), a.local.clone()), a.value.clone()))
                            .collect(),
                    });
                    if !start && let Some(para) = self.paragraph_stack.last_mut() {
                        para.ends.push((index, para.content.len()));
                    }
                }
                "tab" | "br" | "cr" | "drawing" | "pict" | "object" | "sym" => {
                    if let Some(para) = self.paragraph_stack.last_mut() {
                        para.content.push('\u{fffc}');
                        para.content.push_str(&node.local);
                        para.content.push('\u{fffc}');
                    }
                }
                "t" | "delText" | "instrText" => {
                    if let Some(para) = self.paragraph_stack.last_mut() {
                        for child in &node.children {
                            if let XmlNode::Text(text) = child {
                                para.content.push_str(text);
                            }
                        }
                    }
                }
                _ => {}
            }
        }
        for child in node.element_children() {
            self.visit(child, story);
        }
        if entered_paragraph && let Some(para) = self.paragraph_stack.pop() {
            for (index, end_pos) in para.ends {
                self.boundaries[index].anchor = para.content[end_pos..].to_owned();
            }
        }
    }
}

fn has_permission_marker(bytes: &[u8]) -> bool {
    bytes.windows(9).any(|s| s == b"permStart") || bytes.windows(7).any(|s| s == b"permEnd")
}

fn inventory(
    parts: &[Part],
    side: &str,
    changed: &BTreeSet<&str>,
    findings: &mut Vec<String>,
) -> BTreeMap<String, Vec<Boundary>> {
    let mut result = BTreeMap::new();
    for (part, bytes) in parts {
        if !is_xml_part(part) || !has_permission_marker(bytes) {
            continue;
        }
        let Ok(root) = parse_part(bytes, part, &XmlLimits::default()) else {
            if changed.contains(part.as_str()) {
                findings.push(format!("unparseable permission part in {side}: {part}"));
            }
            continue;
        };
        let mut ranges = Ranges::default();
        ranges.visit(&root, 0);
        if ranges.invalid || ranges.opened != ranges.closed {
            findings.push(format!("invalid permission range in {side}: {part}"));
        }
        if !ranges.boundaries.is_empty() && result.insert(part.clone(), ranges.boundaries).is_some()
        {
            findings.push(format!("duplicate permission part in {side}: {part}"));
        }
    }
    result
}

pub(crate) fn findings(before: &[Part], after: &[Part]) -> Result<Vec<String>, FidelityError> {
    let before_map: BTreeMap<&str, &[u8]> = before
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let after_map: BTreeMap<&str, &[u8]> = after
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let changed: BTreeSet<&str> = before_map
        .keys()
        .chain(after_map.keys())
        .copied()
        .filter(|name| before_map.get(name) != after_map.get(name))
        .collect();
    let mut findings = Vec::new();
    let old = inventory(before, "source", &changed, &mut findings);
    let new = inventory(after, "output", &changed, &mut findings);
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
    use crate::{assert_only_parts_changed, compare_packages, roundtrip_findings};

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
    fn unrelated_paragraph_insertion_and_inner_edits_keep_ranges_intact() {
        let before = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let after = package(&format!(
            "<w:p><w:r><w:t>Intro</w:t></w:r></w:p><w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>XY</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        assert_only_parts_changed(&before, &after, &["word/document.xml"]);
    }

    #[test]
    fn moving_a_boundary_across_a_run_is_flagged() {
        let before = package(&format!(
            "<w:p>{START}<w:r><w:t>A</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let moved_end = package(&format!(
            "<w:p>{START}<w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r>{END}</w:p>"
        ));
        assert!(
            !compare_packages(&before, &moved_end)
                .unwrap()
                .permission_findings
                .is_empty()
        );
        let before_start = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>B</w:t></w:r>{END}</w:p>"
        ));
        let moved_start = package(&format!(
            "<w:p>{START}<w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r>{END}</w:p>"
        ));
        assert!(
            !compare_packages(&before_start, &moved_start)
                .unwrap()
                .permission_findings
                .is_empty()
        );
    }

    #[test]
    fn unsupported_xml_containing_perm_does_not_abort_reports() {
        let unchanged = vec![(
            "customXml/item1.xml".into(),
            b"<!DOCTYPE data><data>permissions</data>".to_vec(),
        )];
        assert!(
            roundtrip_findings(&unchanged, &unchanged)
                .unwrap()
                .is_empty()
        );

        let changed_before = vec![(
            "customXml/item1.xml".into(),
            b"<!DOCTYPE data><data><permStart/></data>".to_vec(),
        )];
        let changed_after = vec![(
            "customXml/item1.xml".into(),
            b"<!DOCTYPE data><data><permStart/><permEnd/></data>".to_vec(),
        )];
        let report = roundtrip_findings(&changed_before, &changed_after).unwrap();
        assert!(report.iter().any(|v| v.contains("unparseable")));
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
