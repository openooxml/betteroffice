//! The entries that make a part belong to the package: its content type and its relationship
//! from the main document.

use std::collections::{BTreeMap, HashSet};

use super::section_patch::{Node, insert_child, nodes};
use super::xml_writer::escape_xml;
use crate::paragraph_identity::{attribute, unescaped};
use crate::relationships::resolve_relative_path;
use crate::xml::{ParseError, local_name};

fn values(xml: &str, nodes: &[Node<'_>], element: &str, name: &str) -> Vec<String> {
    nodes
        .iter()
        .filter(|node| node.parent == Some(0) && local_name(node.tag.name) == element)
        .filter_map(|node| unescaped(xml, attribute(&node.tag, name)?))
        .collect()
}

fn append(xml: &str, root: &Node<'_>, element: &str, attributes: &str) -> Option<String> {
    let prefix = root.tag.name.strip_suffix(local_name(root.tag.name))?;
    let entry = format!("<{prefix}{element} {attributes}/>");
    insert_child(xml, root, root.close, &entry)
}

/// `xml`, the content types, with that of the part at `path`; `None` when it states one.
pub(super) fn with_content_type(xml: &str, path: &str, content_type: &str) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let name = format!("/{path}");
    if values(xml, &parsed, "Override", "PartName")
        .iter()
        .any(|part| part.eq_ignore_ascii_case(&name))
    {
        return None;
    }
    let attributes = format!(
        "PartName=\"{}\" ContentType=\"{content_type}\"",
        escape_xml(&name)
    );
    append(xml, parsed.first()?, "Override", &attributes)
}

/// The part that `xml`, the relationships of `document`, names by a type ending in `kind`.
pub(super) fn related_part(
    xml: &str,
    document: &str,
    kind: &str,
) -> Result<Option<String>, ParseError> {
    let parsed = nodes(xml, &BTreeMap::new()).unwrap_or_default();
    parsed
        .iter()
        .filter(|node| node.parent == Some(0) && local_name(node.tag.name) == "Relationship")
        .find(|node| {
            let states = |name, matches: &dyn Fn(&str) -> bool| {
                attribute(&node.tag, name)
                    .and_then(|range| unescaped(xml, range))
                    .is_some_and(|value| matches(&value))
            };
            states("Type", &|value| value.ends_with(kind))
                && !states("TargetMode", &|value| value == "External")
        })
        .and_then(|node| unescaped(xml, attribute(&node.tag, "Target")?))
        .map(|target| resolve_relative_path(document, &target))
        .transpose()
}

/// `xml`, the relationships of `document`, with one to the part at `path`, named `id` when that
/// is free.
pub(super) fn with_relationship(
    xml: &str,
    document: &str,
    path: &str,
    relationship_type: &str,
    id: Option<&str>,
) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let taken: HashSet<String> = values(xml, &parsed, "Relationship", "Id")
        .into_iter()
        .collect();
    let id = id
        .filter(|id| !taken.contains(*id))
        .map_or_else(|| next_id(&taken), str::to_owned);
    let target = document
        .rsplit_once('/')
        .and_then(|(folder, _)| path.strip_prefix(folder)?.strip_prefix('/'))
        .map_or_else(|| format!("/{path}"), str::to_owned);
    let attributes = format!(
        "Id=\"{}\" Type=\"{relationship_type}\" Target=\"{}\"",
        escape_xml(&id),
        escape_xml(&target)
    );
    append(xml, parsed.first()?, "Relationship", &attributes)
}

fn next_id(taken: &HashSet<String>) -> String {
    let highest = taken
        .iter()
        .filter_map(|id| id.strip_prefix("rId")?.parse::<u64>().ok())
        .max()
        .unwrap_or(0);
    format!("rId{}", u128::from(highest) + 1)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_target_is_relative_only_inside_the_folder_of_the_main_document() {
        for (document, target) in [
            ("word/document.xml", "styles.xml"),
            ("word/sub/document.xml", "/word/styles.xml"),
            ("wordy/document.xml", "/word/styles.xml"),
            ("document.xml", "/word/styles.xml"),
        ] {
            let linked =
                with_relationship("<Relationships/>", document, "word/styles.xml", "t/s", None)
                    .unwrap();
            assert_eq!(
                linked,
                format!(
                    r#"<Relationships><Relationship Id="rId1" Type="t/s" Target="{target}"/></Relationships>"#
                )
            );
            assert_eq!(
                related_part(&linked, document, "/s").unwrap().as_deref(),
                Some("word/styles.xml")
            );
        }
    }

    #[test]
    fn an_external_target_is_no_part_and_large_ids_stay_apart() {
        let related = r#"<Relationships><Relationship Id="rId4294967296" Type="t/s" TargetMode="External" Target="../../s.xml"/></Relationships>"#;
        assert_eq!(
            related_part(related, "word/document.xml", "/s").unwrap(),
            None
        );
        assert!(
            with_relationship(related, "word/document.xml", "word/s.xml", "t/s", None)
                .unwrap()
                .contains(r#"Id="rId4294967297""#)
        );
    }

    #[test]
    fn entries_follow_the_prefix_and_quotes_of_the_part() {
        let types = "<c:Types xmlns:c='t'><c:Override PartName='/word/A.xml'/></c:Types>";
        assert_eq!(with_content_type(types, "word/a.xml", "x"), None);
        assert_eq!(
            with_content_type(types, "word/b.xml", "x").unwrap(),
            types.replace(
                "</c:Types>",
                r#"<c:Override PartName="/word/b.xml" ContentType="x"/></c:Types>"#
            )
        );
        let related = "<p:Relationships xmlns:p='r'><p:Relationship Id='rId4' Type='t' Target='a.xml'/></p:Relationships>";
        for (id, written) in [(None, "rId5"), (Some("rId4"), "rId5"), (Some("own"), "own")] {
            assert!(
                with_relationship(related, "word/document.xml", "word/b.xml", "t", id)
                    .unwrap()
                    .contains(&format!(r#"<p:Relationship Id="{written}" "#))
            );
        }
    }
}
