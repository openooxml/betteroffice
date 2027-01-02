//! The entries that make a part belong to the package: its content type and its relationship
//! from the main document.

use std::collections::{BTreeMap, HashMap, HashSet};

use super::section_patch::{Node, insert_child, nodes};
use super::xml_writer::escape_xml;
use crate::paragraph_identity::{attribute, unescaped};
use crate::relationships::resolve_relative_path;
use crate::xml::local_name;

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

/// `xml`, the content types, with that of the files ending in `extension`; `None` when it states
/// one.
pub(super) fn with_extension(xml: &str, extension: &str, content_type: &str) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    if values(xml, &parsed, "Default", "Extension")
        .iter()
        .any(|known| known.eq_ignore_ascii_case(extension))
    {
        return None;
    }
    let attributes = format!("Extension=\"{extension}\" ContentType=\"{content_type}\"");
    append(xml, parsed.first()?, "Default", &attributes)
}

/// The ids in `xml`, the relationships of a part, of those whose type does not end in `kind`.
pub(super) fn ids_of_others(xml: &str, kind: &str) -> HashSet<String> {
    let parsed = nodes(xml, &BTreeMap::new()).unwrap_or_default();
    parsed
        .iter()
        .filter(|node| node.parent == Some(0) && local_name(node.tag.name) == "Relationship")
        .filter_map(|node| {
            let value = |name| unescaped(xml, attribute(&node.tag, name)?);
            value("Id").filter(|_| value("Type").is_some_and(|stated| !stated.ends_with(kind)))
        })
        .collect()
}

/// The part that `xml`, the relationships of `document`, names by a type ending in `kind`, as
/// spelled in `parts` when it is there.
pub(super) fn related_part<'a>(
    xml: &str,
    document: &str,
    kind: &str,
    parts: impl Iterator<Item = &'a str>,
) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let path = parsed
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
        .filter(|target| !target.is_empty())
        .and_then(|target| resolve_relative_path(document, &target).ok())?;
    Some(spelled(&path, parts))
}

/// The parts that hold text, as `xml`, the relationships of `document`, name them, `document`
/// first. The comments are left out: other parts name the last paragraph of each.
pub(super) fn story_parts(xml: &str, document: &str) -> Vec<String> {
    const KINDS: [&str; 5] = [
        "/header",
        "/footer",
        "/footnotes",
        "/endnotes",
        "/glossaryDocument",
    ];
    let mut stories = vec![document.to_owned()];
    for node in nodes(xml, &BTreeMap::new()).iter().flatten() {
        let value = |name| unescaped(xml, attribute(&node.tag, name)?);
        let kind = value("Type").unwrap_or_default();
        let external = value("TargetMode").is_some_and(|mode| mode == "External");
        if external || !KINDS.iter().any(|name| kind.ends_with(name)) {
            continue;
        }
        let target = value("Target").filter(|target| !target.is_empty());
        let path = target.and_then(|target| resolve_relative_path(document, &target).ok());
        stories.extend(path.filter(|path| !stories.contains(path)));
    }
    stories
}

/// What each relationship in `xml` points at, by its ID.
pub(super) fn targets(xml: &str) -> HashMap<String, String> {
    let mut targets = HashMap::new();
    for node in nodes(xml, &BTreeMap::new()).iter().flatten() {
        let value = |name| unescaped(xml, attribute(&node.tag, name)?);
        if let (Some(id), Some(target)) = (value("Id"), value("Target")) {
            targets.insert(id, target);
        }
    }
    targets
}

/// `path` as spelled in `parts` when it is there.
pub(super) fn spelled<'a>(path: &str, mut parts: impl Iterator<Item = &'a str>) -> String {
    parts
        .find(|part| part.eq_ignore_ascii_case(path))
        .unwrap_or(path)
        .to_owned()
}

/// `xml`, the relationships of `document`, with one to the part at `path`, named `id` when that
/// is free, else by a number above all of theirs and above `named`.
pub(super) fn with_relationship(
    xml: &str,
    document: &str,
    path: &str,
    relationship_type: &str,
    id: Option<&str>,
    named: u64,
) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let taken: HashSet<String> = values(xml, &parsed, "Relationship", "Id")
        .into_iter()
        .collect();
    let id = id
        .filter(|id| !taken.contains(*id))
        .map_or_else(|| next_id(&taken, named), str::to_owned);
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

fn next_id(taken: &HashSet<String>, named: u64) -> String {
    let highest = taken
        .iter()
        .filter_map(|id| id.strip_prefix("rId")?.parse::<u64>().ok())
        .fold(named, u64::max);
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
            let linked = with_relationship(
                "<Relationships/>",
                document,
                "word/styles.xml",
                "t/s",
                None,
                0,
            )
            .unwrap();
            assert_eq!(
                linked,
                format!(
                    r#"<Relationships><Relationship Id="rId1" Type="t/s" Target="{target}"/></Relationships>"#
                )
            );
            assert_eq!(
                related_part(&linked, document, "/s", ["Word/Styles.xml"].into_iter()).as_deref(),
                Some("Word/Styles.xml")
            );
        }
    }

    #[test]
    fn a_target_outside_the_package_is_no_part_and_large_ids_stay_apart() {
        let related = r#"<Relationships><Relationship Id="rId4294967296" Type="t/s" TargetMode="External" Target="../../s.xml"/></Relationships>"#;
        for xml in [related, &related.replace("External", "Internal")] {
            assert_eq!(
                related_part(xml, "word/document.xml", "/s", std::iter::empty()),
                None
            );
        }
        assert!(
            with_relationship(related, "word/document.xml", "word/s.xml", "t/s", None, 0)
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
        let types = "<c:Types xmlns:c='t'><c:Default Extension='PNG' ContentType='x'/></c:Types>";
        assert_eq!(with_extension(types, "png", "image/png"), None);
        assert_eq!(
            with_extension(types, "jpeg", "image/jpeg").unwrap(),
            types.replace(
                "</c:Types>",
                r#"<c:Default Extension="jpeg" ContentType="image/jpeg"/></c:Types>"#
            )
        );
        let related = "<p:Relationships xmlns:p='r'><p:Relationship Id='rId4' Type='t' Target='a.xml'/></p:Relationships>";
        assert_eq!(
            ids_of_others(related, "/image"),
            HashSet::from(["rId4".to_owned()])
        );
        assert_eq!(
            ids_of_others(&related.replace("'t'", "'u/image'"), "/image"),
            HashSet::new()
        );
        for (id, named, written) in [
            (None, 0, "rId5"),
            (Some("rId4"), 0, "rId5"),
            (Some("own"), 9, "own"),
            (None, 9, "rId10"),
        ] {
            assert!(
                with_relationship(related, "word/document.xml", "word/b.xml", "t", id, named)
                    .unwrap()
                    .contains(&format!(r#"<p:Relationship Id="{written}" "#))
            );
        }
    }
}
