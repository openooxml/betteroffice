use std::collections::{BTreeMap, BTreeSet};

use crate::wml::W;
use crate::{FidelityError, Part, XmlElement, XmlLimits, XmlNode, is_xml_part, parse_part};

const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";

#[derive(Debug)]
struct Boundary {
    story: usize,
    same_paragraph_as_prev: bool,
    start: bool,
    id: String,
    namespace: String,
    attributes: BTreeMap<(String, String), String>,
    para_index: Option<usize>,
    offset: usize,
}

impl Boundary {
    fn same_meta(&self, other: &Self) -> bool {
        self.story == other.story
            && self.same_paragraph_as_prev == other.same_paragraph_as_prev
            && self.start == other.start
            && self.namespace == other.namespace
            && self.attributes == other.attributes
    }
}

struct ParagraphData {
    para_id: Option<String>,
    content: String,
}

struct ParagraphState {
    id: usize,
    data_index: usize,
}

struct Inventory {
    boundaries: Vec<Boundary>,
    paragraphs: Vec<ParagraphData>,
}

#[derive(Default)]
struct Ranges {
    stories: usize,
    next_para_id: usize,
    last_boundary_paragraph: Option<usize>,
    paragraph_stack: Vec<ParagraphState>,
    paragraphs: Vec<ParagraphData>,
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
                    self.next_para_id += 1;
                    let para_id = node.attribute(W14, "paraId").map(str::to_owned);
                    let data_index = self.paragraphs.len();
                    self.paragraphs.push(ParagraphData {
                        para_id,
                        content: String::new(),
                    });
                    self.paragraph_stack.push(ParagraphState {
                        id: self.next_para_id,
                        data_index,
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
                    let current = self.paragraph_stack.last();
                    let para_id = current.map(|state| state.id);
                    let same_paragraph_as_prev =
                        para_id.is_some() && para_id == self.last_boundary_paragraph;
                    self.last_boundary_paragraph = para_id;
                    let (para_index, offset) = match current {
                        Some(state) => (
                            Some(state.data_index),
                            self.paragraphs[state.data_index].content.len(),
                        ),
                        None => (None, 0),
                    };
                    self.boundaries.push(Boundary {
                        story,
                        same_paragraph_as_prev,
                        start,
                        id: id.to_owned(),
                        namespace: node.namespace.clone(),
                        attributes: node
                            .attributes
                            .iter()
                            .map(|a| ((a.namespace.clone(), a.local.clone()), a.value.clone()))
                            .collect(),
                        para_index,
                        offset,
                    });
                }
                "tab" | "br" | "cr" | "drawing" | "pict" | "object" | "sym" => {
                    if let Some(state) = self.paragraph_stack.last() {
                        let content = &mut self.paragraphs[state.data_index].content;
                        content.push('\u{fffc}');
                        content.push_str(&node.local);
                        content.push('\u{fffc}');
                    }
                }
                "t" | "delText" | "instrText" => {
                    if let Some(state) = self.paragraph_stack.last() {
                        let content = &mut self.paragraphs[state.data_index].content;
                        for child in &node.children {
                            if let XmlNode::Text(text) = child {
                                content.push_str(text);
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
        if entered_paragraph {
            self.paragraph_stack.pop();
        }
    }
}

fn has_permission_marker(bytes: &[u8]) -> bool {
    bytes.windows(9).any(|s| s == b"permStart") || bytes.windows(7).any(|s| s == b"permEnd")
}

fn same_paragraph(old: &Inventory, new: &Inventory, i: usize, j: usize) -> bool {
    if let (Some(a), Some(b)) = (&old.paragraphs[i].para_id, &new.paragraphs[j].para_id) {
        return a == b;
    }
    i == j || old.paragraphs.len() - i == new.paragraphs.len() - j
}

struct CommonEdges {
    prefix: usize,
    suffix: usize,
}

impl CommonEdges {
    fn between(a: &str, b: &str) -> Self {
        let prefix = a.bytes().zip(b.bytes()).take_while(|(x, y)| x == y).count();
        let suffix = a
            .bytes()
            .rev()
            .zip(b.bytes().rev())
            .take_while(|(x, y)| x == y)
            .count();
        Self { prefix, suffix }
    }
}

fn same_placement(old: &Inventory, new: &Inventory) -> bool {
    if old.boundaries.len() != new.boundaries.len() {
        return false;
    }
    if old
        .boundaries
        .iter()
        .zip(&new.boundaries)
        .any(|(a, b)| !a.same_meta(b))
    {
        return false;
    }
    // Map each single-paragraph (story, id) start index to its matching end index.
    let pair_ends = |inv: &Inventory| {
        let mut starts = BTreeMap::<(usize, &str), usize>::new();
        let mut ends = BTreeMap::<usize, usize>::new();
        for (idx, b) in inv.boundaries.iter().enumerate() {
            let key = (b.story, b.id.as_str());
            if b.start {
                starts.insert(key, idx);
            } else if let Some(s_idx) = starts.remove(&key)
                && inv.boundaries[s_idx].para_index.is_some()
                && inv.boundaries[s_idx].para_index == b.para_index
            {
                ends.insert(s_idx, idx);
            }
        }
        ends
    };
    let old_pairs = pair_ends(old);
    let new_pairs = pair_ends(new);
    let mut paired_ends = BTreeSet::new();
    let mut edges = BTreeMap::new();

    for (idx, (a, b)) in old.boundaries.iter().zip(&new.boundaries).enumerate() {
        if paired_ends.contains(&idx) {
            continue;
        }
        if let (Some(&old_end_idx), Some(&new_end_idx)) = (old_pairs.get(&idx), new_pairs.get(&idx))
        {
            paired_ends.insert(old_end_idx);
            let old_end = &old.boundaries[old_end_idx];
            let new_end = &new.boundaries[new_end_idx];
            let (Some(old_p_idx), Some(new_p_idx)) = (a.para_index, b.para_index) else {
                return false;
            };
            let op = &old.paragraphs[old_p_idx];
            let np = &new.paragraphs[new_p_idx];
            if !same_paragraph(old, new, old_p_idx, new_p_idx) {
                return false;
            }
            let common = edges
                .entry((old_p_idx, new_p_idx))
                .or_insert_with(|| CommonEdges::between(&op.content, &np.content));
            let left = a.offset == b.offset && a.offset <= common.prefix;
            let right = op.content.len() - old_end.offset == np.content.len() - new_end.offset
                && op.content.len() - old_end.offset <= common.suffix;
            if left && right {
                continue;
            }
            if common.prefix == op.content.len() && op.content.len() == np.content.len() {
                return false;
            }
            let inside = &op.content[a.offset..old_end.offset];
            let new_inside = &np.content[b.offset..new_end.offset];
            if inside.len() == new_inside.len()
                && ((left && old_end.offset <= common.prefix)
                    || (right && op.content.len() - a.offset <= common.suffix))
            {
                continue;
            }
            if inside.is_empty()
                || inside != new_inside
                || (!left
                    && op.content[..a.offset].matches(inside).count()
                        != np.content[..b.offset].matches(inside).count())
                || (!right
                    && op.content[old_end.offset..].matches(inside).count()
                        != np.content[new_end.offset..].matches(inside).count())
            {
                return false;
            }
            continue;
        }
        let (Some(old_p_idx), Some(new_p_idx)) = (a.para_index, b.para_index) else {
            continue;
        };
        let op = &old.paragraphs[old_p_idx];
        let np = &new.paragraphs[new_p_idx];
        if !same_paragraph(old, new, old_p_idx, new_p_idx) {
            return false;
        }
        let common = edges
            .entry((old_p_idx, new_p_idx))
            .or_insert_with(|| CommonEdges::between(&op.content, &np.content));
        if a.start {
            if a.offset != b.offset || a.offset > common.prefix {
                return false;
            }
        } else if op.content.len() - a.offset != np.content.len() - b.offset
            || op.content.len() - a.offset > common.suffix
        {
            return false;
        }
    }
    true
}

fn inventory(
    parts: &[Part],
    side: &str,
    changed: &BTreeSet<&str>,
    findings: &mut Vec<String>,
) -> BTreeMap<String, Inventory> {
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
        if !ranges.boundaries.is_empty()
            && result
                .insert(
                    part.clone(),
                    Inventory {
                        boundaries: ranges.boundaries,
                        paragraphs: ranges.paragraphs,
                    },
                )
                .is_some()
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
        match (old.get(part), new.get(part)) {
            (Some(a), Some(b)) if same_placement(a, b) => {}
            _ => findings.push(format!("permission boundaries changed: {part}")),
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
            format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}"><w:body>{body}</w:body></w:document>"#)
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
    fn unrelated_paragraph_insertion_and_edits_around_or_inside_range_pass() {
        let before = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let inner_edit = package(&format!(
            "<w:p><w:r><w:t>Intro</w:t></w:r></w:p><w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>XY</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let before_edit = package(&format!(
            "<w:p><w:r><w:t>AA</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let after_edit = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>BB</w:t></w:r></w:p>"
        ));
        assert_only_parts_changed(&before, &inner_edit, &["word/document.xml"]);
        assert_only_parts_changed(&before, &before_edit, &["word/document.xml"]);
        assert_only_parts_changed(&before, &after_edit, &["word/document.xml"]);
    }

    #[test]
    fn whole_paragraph_edits_allow_missing_or_new_paragraph_ids() {
        let before = package(&format!(
            "<w:p>{START}<w:r><w:t>Alpha</w:t></w:r>{END}</w:p>"
        ));
        for attr in ["", r#" w14:paraId="00000001""#] {
            let after = package(&format!(
                "<w:p{attr}>{START}<w:r><w:t>Beta</w:t></w:r>{END}</w:p>"
            ));
            assert_only_parts_changed(&before, &after, &["word/document.xml"]);
        }
    }

    #[test]
    fn identical_paragraphs_without_ids_cannot_exchange_permissions() {
        let text = "<w:r><w:t>Alpha</w:t></w:r>";
        let plain = format!("<w:p>{text}</w:p>");
        let marked = format!("<w:p>{START}{text}{END}</w:p>");
        let before = package(&format!("{marked}{plain}"));
        let moved = package(&format!("{plain}{marked}"));
        assert!(!findings(&before, &moved).unwrap().is_empty());
        let inserted = package(&format!("{plain}{marked}{plain}"));
        assert_only_parts_changed(&before, &inserted, &["word/document.xml"]);
    }

    #[test]
    fn many_ranges_share_an_unchanged_suffix_after_an_edit() {
        let ranges = (0..1000)
            .map(|id| {
                format!(
                    r#"<w:permStart w:id="{id}"/><w:r><w:t>X</w:t></w:r><w:permEnd w:id="{id}"/>"#
                )
            })
            .collect::<String>();
        let tail = "z".repeat(1 << 20);
        let document = |prefix: &str| {
            package(&format!(
                "<w:p><w:r><w:t>{prefix}</w:t></w:r>{ranges}<w:r><w:t>{tail}</w:t></w:r></w:p>"
            ))
        };
        assert!(
            findings(&document("A"), &document("BB"))
                .unwrap()
                .is_empty()
        );
    }

    #[test]
    fn moving_to_another_occurrence_during_an_edit_is_flagged() {
        let marked = |left: &str, right: &str| {
            package(&format!(
                r#"<w:p w14:paraId="00000001"><w:r><w:t>{left}</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>{right}</w:t></w:r></w:p>"#
            ))
        };
        let before = marked("A", "BXC");
        let moved = marked("AAXB", "C");
        assert!(!findings(&before, &moved).unwrap().is_empty());
        assert!(!findings(&moved, &before).unwrap().is_empty());
        assert_only_parts_changed(&before, &marked("AA", "BXCC"), &["word/document.xml"]);
    }

    #[test]
    fn moving_a_boundary_across_a_run_or_to_another_paragraph_is_flagged() {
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
        let alpha = package(&format!(
            r#"<w:p w14:paraId="00000001">{START}<w:r><w:t>Alpha</w:t></w:r>{END}</w:p><w:p w14:paraId="00000002"><w:r><w:t>Beta</w:t></w:r></w:p>"#
        ));
        let moved_para = package(&format!(
            r#"<w:p w14:paraId="00000001"><w:r><w:t>Alpha</w:t></w:r></w:p><w:p w14:paraId="00000002">{START}<w:r><w:t>Beta</w:t></w:r>{END}</w:p>"#
        ));
        assert!(
            !compare_packages(&alpha, &moved_para)
                .unwrap()
                .permission_findings
                .is_empty()
        );
        let alpha_no_id = package(&format!(
            "<w:p>{START}<w:r><w:t>Alpha</w:t></w:r>{END}</w:p><w:p><w:r><w:t>Beta</w:t></w:r></w:p>"
        ));
        let moved_no_id = package(&format!(
            "<w:p><w:r><w:t>Alpha</w:t></w:r></w:p><w:p>{START}<w:r><w:t>Beta</w:t></w:r>{END}</w:p>"
        ));
        assert!(
            !compare_packages(&alpha_no_id, &moved_no_id)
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
