//! What Word expects beside the first footnote or endnote of a document: the notes part's
//! separators, their mention in the settings and the styles of the note text and number.

use std::collections::BTreeMap;

use super::section_patch::{Node, apply, expanded, insert_child, nodes};
use super::xml_writer::{escape_xml, js_number};
use crate::notes::Note;
use crate::paragraph_identity::unescaped;
use crate::relationships::relationship_types;

pub(super) struct NoteKind {
    pub(super) path: &'static str,
    pub(super) relationship: &'static str,
    pub(super) content_type: &'static str,
    element: &'static str,
    /// The element of the settings that lists the separators.
    settings: &'static str,
    /// The children `CT_Settings` places after `settings`.
    after_settings: &'static [&'static str],
    text_style: &'static str,
    reference_style: &'static str,
}

const AFTER_ENDNOTE_SETTINGS: [&str; 19] = [
    "endnotePr",
    "compat",
    "docVars",
    "rsids",
    "mathPr",
    "attachedSchema",
    "themeFontLang",
    "clrSchemeMapping",
    "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures",
    "forceUpgrade",
    "captions",
    "readModeInkLockDown",
    "smartTagType",
    "schemaLibrary",
    "shapeDefaults",
    "doNotEmbedSmartTags",
    "decimalSymbol",
    "listSeparator",
];

pub(super) const FOOTNOTES: NoteKind = NoteKind {
    path: "word/footnotes.xml",
    relationship: relationship_types::FOOTNOTES,
    content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
    element: "footnote",
    settings: "footnotePr",
    after_settings: &AFTER_ENDNOTE_SETTINGS,
    text_style: "FootnoteText",
    reference_style: "FootnoteReference",
};

pub(super) const ENDNOTES: NoteKind = NoteKind {
    path: "word/endnotes.xml",
    relationship: relationship_types::ENDNOTES,
    content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
    element: "endnote",
    settings: "endnotePr",
    after_settings: AFTER_ENDNOTE_SETTINGS.split_at(1).1,
    text_style: "EndnoteText",
    reference_style: "EndnoteReference",
};

/// Adds the separators a new notes part lacks and returns the ids of those it holds.
pub(super) fn with_separators(notes: &mut Vec<Note>, kind: &NoteKind) -> Vec<f64> {
    let mut added = Vec::new();
    for (note_type, mark, preferred) in [
        ("separator", "separator", -1.0),
        ("continuationSeparator", "continuationSeparator", 0.0),
    ] {
        if notes.iter().any(|note| note.note_type == note_type) {
            continue;
        }
        let taken = |id: f64| notes.iter().chain(&added).any(|note| note.id == id);
        let id = if taken(preferred) {
            notes
                .iter()
                .chain(&added)
                .map(|note| note.id)
                .fold(0.0, f64::max)
                + 1.0
        } else {
            preferred
        };
        let (element, value) = (kind.element, js_number(id));
        added.push(Note {
            story_type: element.to_owned(),
            id,
            note_type: note_type.to_owned(),
            content: Vec::new(),
            custom_root_bindings: Vec::new(),
            verbatim_xml: Some(format!(
                "<w:{element} w:type=\"{note_type}\" w:id=\"{value}\"><w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:{mark}/></w:r></w:p></w:{element}>"
            )),
            source_ordinal: None,
        });
    }
    notes.splice(0..0, added);
    notes
        .iter()
        .filter(|note| {
            matches!(
                note.note_type.as_str(),
                "separator" | "continuationSeparator"
            )
        })
        .map(|note| note.id)
        .collect()
}

fn child_name<'a>(node: &'a Node<'_>, word: &str) -> Option<&'a str> {
    let (uri, local) = expanded(node.tag.name, &node.bindings, false);
    (node.parent == Some(0) && uri == word).then_some(local)
}

/// `xml`, a settings part, listing `separators` unless it lists some already.
pub(super) fn settings_with_separators(
    xml: &str,
    separators: &[f64],
    kind: &NoteKind,
) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let root = parsed.first()?;
    let (word, local) = expanded(root.tag.name, &root.bindings, false);
    if local != "settings" {
        return None;
    }
    let prefix = root
        .tag
        .name
        .split_once(':')
        .map(|(prefix, _)| format!("{prefix}:"))
        .unwrap_or_default();
    let id = match prefix.as_str() {
        // An attribute without a prefix is in no namespace.
        "" => return None,
        prefix => format!("{prefix}id"),
    };
    let list: String = separators
        .iter()
        .map(|value| format!("<{prefix}{} {id}=\"{}\"/>", kind.element, js_number(*value)))
        .collect();
    let existing = parsed
        .iter()
        .position(|node| child_name(node, word) == Some(kind.settings));
    if let Some(index) = existing {
        let node = &parsed[index];
        let listed = parsed.iter().any(|child| {
            child.parent == Some(index)
                && expanded(child.tag.name, &child.bindings, false) == (word, kind.element)
        });
        return if listed {
            None
        } else {
            insert_child(xml, node, node.close, &list)
        };
    }
    let at = parsed
        .iter()
        .filter(|node| node.parent == Some(0))
        .find(|node| {
            child_name(node, word).is_none_or(|local| kind.after_settings.contains(&local))
        })
        .map_or(root.close, |node| node.span.start);
    let name = kind.settings;
    insert_child(
        xml,
        root,
        at,
        &format!("<{prefix}{name}>{list}</{prefix}{name}>"),
    )
}

/// `xml`, a styles part, with the definitions Word gives the note styles `used` names and it
/// lacks; `None` when it lacks none.
pub(super) fn styles_with_note_styles(
    xml: &str,
    kind: &NoteKind,
    used: impl Fn(&str) -> bool,
) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let root = parsed.first()?;
    let (word, local) = expanded(root.tag.name, &root.bindings, false);
    if local != "styles" {
        return None;
    }
    let attribute = |node: &Node<'_>, name: &str| {
        node.tag
            .attributes
            .iter()
            .find(|(key, _)| expanded(key, &node.bindings, true) == (word, name))
            .and_then(|(_, range)| unescaped(xml, range.clone()))
    };
    let styles = || {
        parsed
            .iter()
            .filter(|node| child_name(node, word) == Some("style"))
    };
    let is_family = |node: &Node<'_>, family: &str| {
        attribute(node, "type").as_deref().unwrap_or("paragraph") == family
    };
    let named = |name: &str| {
        parsed
            .iter()
            .find(|node| {
                node.parent
                    .is_some_and(|parent| child_name(&parsed[parent], word) == Some("style"))
                    && expanded(node.tag.name, &node.bindings, false) == (word, "name")
                    && attribute(node, "val").is_some_and(|value| value.eq_ignore_ascii_case(name))
            })
            .map(|node| &parsed[node.parent.unwrap_or_default()])
    };
    let default = |family: &str| {
        styles().find(|node| {
            is_family(node, family)
                && matches!(
                    attribute(node, "default").as_deref(),
                    Some("1" | "true" | "on")
                )
        })
    };
    let scope = if root.bindings.get("w").map(String::as_str) == Some(word) {
        String::new()
    } else {
        format!(" xmlns:w=\"{word}\"")
    };
    // A style that has the name under another id keeps it and becomes the base of the added one.
    let definition = |id: &str, family: &str, name: &str, formatting: &str| {
        if !used(id) || styles().any(|node| attribute(node, "styleId").as_deref() == Some(id)) {
            return String::new();
        }
        let namesake = named(name);
        let same = namesake.filter(|node| is_family(node, family));
        let (custom, name) = match namesake {
            Some(_) => (" w:customStyle=\"1\"", id),
            None => ("", name),
        };
        let formatting = if same.is_some() { "" } else { formatting };
        let base = same
            .or_else(|| default(family))
            .and_then(|node| attribute(node, "styleId"))
            .map(|base| format!("<w:basedOn w:val=\"{}\"/>", escape_xml(&base)))
            .unwrap_or_default();
        format!(
            "<w:style{scope} w:type=\"{family}\"{custom} w:styleId=\"{id}\"><w:name w:val=\"{name}\"/>{base}<w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/>{formatting}</w:style>"
        )
    };
    let added = definition(
        kind.text_style,
        "paragraph",
        &format!("{} text", kind.element),
        "<w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/></w:rPr>",
    ) + &definition(
        kind.reference_style,
        "character",
        &format!("{} reference", kind.element),
        "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>",
    );
    if added.is_empty() {
        return None;
    }
    if root.tag.empty {
        return insert_child(xml, root, root.close, &added);
    }
    apply(xml, vec![(root.close..root.close, added)])
}
