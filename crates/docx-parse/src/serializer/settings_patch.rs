//! Edits of `word/settings.xml` that leave every other byte as authored.

use std::collections::BTreeMap;

use super::section_patch::{Node, apply, expanded, insert_child, nodes};
use crate::block::BlockContent;
use crate::document::DocumentBody;
use crate::paragraph_identity::unescaped;
use crate::xml::{namespaces, parse_on_off};

const EVEN_AND_ODD: &str = "evenAndOddHeaders";

/// The children `CT_Settings` places before `w:evenAndOddHeaders`.
const BEFORE_EVEN_AND_ODD: [&str; 47] = [
    "writeProtection",
    "view",
    "zoom",
    "removePersonalInformation",
    "removeDateAndTime",
    "doNotDisplayPageBoundaries",
    "displayBackgroundShape",
    "printPostScriptOverText",
    "printFractionalCharacterWidth",
    "printFormsData",
    "embedTrueTypeFonts",
    "embedSystemFonts",
    "saveSubsetFonts",
    "saveFormsData",
    "mirrorMargins",
    "alignBordersAndEdges",
    "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter",
    "gutterAtTop",
    "hideSpellingErrors",
    "hideGrammaticalErrors",
    "activeWritingStyle",
    "proofState",
    "formsDesign",
    "attachedTemplate",
    "linkStyles",
    "stylePaneFormatFilter",
    "stylePaneSortMethod",
    "documentType",
    "mailMerge",
    "revisionView",
    "trackRevisions",
    "doNotTrackMoves",
    "doNotTrackFormatting",
    "documentProtection",
    "autoFormatOverride",
    "styleLockTheme",
    "styleLockQFSet",
    "defaultTabStop",
    "autoHyphenation",
    "consecutiveHyphenLimit",
    "hyphenationZone",
    "doNotHyphenateCaps",
    "showEnvelope",
    "summaryLength",
    "clickAndTypeStyle",
    "defaultTableStyle",
];

/// Whether even pages get their own headers, when a section of `document` states it and
/// `written`, its saved main part, does not. Word applies the setting to the whole document.
pub(super) fn unwritten_even_and_odd(document: &DocumentBody, written: &str) -> Option<bool> {
    let mut stated: Vec<bool> = document
        .final_section_properties
        .iter()
        .filter_map(|properties| properties.even_and_odd_headers)
        .collect();
    visit(&document.content, &mut stated);
    let kept = written
        .match_indices(EVEN_AND_ODD)
        .filter(|(at, _)| {
            let name = written[..*at].rsplit('<').next().unwrap_or_default();
            name.is_empty() || (name.ends_with(':') && !name.contains([' ', '/', '>']))
        })
        .count();
    (stated.len() > kept).then(|| stated.contains(&true))
}

fn visit(blocks: &[BlockContent], stated: &mut Vec<bool>) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => stated.extend(
                paragraph
                    .section_properties
                    .as_ref()
                    .and_then(|properties| properties.even_and_odd_headers),
            ),
            BlockContent::BlockSdt(control) => visit(&control.content, stated),
            _ => {}
        }
    }
}

pub(super) fn new_settings() -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:settings xmlns:w=\"{}\"/>",
        namespaces::W
    )
}

/// `xml` with `w:evenAndOddHeaders` switched to `on`; `None` when it is no settings part.
pub(super) fn set_even_and_odd(xml: &str, on: bool) -> Option<String> {
    let parsed = nodes(xml, &BTreeMap::new())?;
    let root = parsed.first()?;
    let (word, local) = expanded(root.tag.name, &root.bindings, false);
    if local != "settings" {
        return None;
    }
    let name = |node: &Node<'_>| -> Option<String> {
        let (uri, local) = expanded(node.tag.name, &node.bindings, false);
        (node.parent == Some(0) && uri == word).then(|| local.to_owned())
    };
    let existing: Vec<&Node<'_>> = parsed
        .iter()
        .filter(|node| name(node).as_deref() == Some(EVEN_AND_ODD))
        .collect();
    let enabled = existing.first().is_some_and(|node| {
        node.tag
            .attributes
            .iter()
            .find(|(name, _)| expanded(name, &node.bindings, true) == (word, "val"))
            .and_then(|(_, range)| parse_on_off(&unescaped(xml, range.clone())?))
            .unwrap_or(true)
    });
    if enabled == on {
        return Some(xml.to_owned());
    }
    let element = match root.tag.name.split_once(':') {
        Some((prefix, _)) => format!("<{prefix}:{EVEN_AND_ODD}/>"),
        None => format!("<{EVEN_AND_ODD}/>"),
    };
    if !existing.is_empty() {
        let edits = existing
            .iter()
            .enumerate()
            .map(|(index, node)| {
                let kept = if on && index == 0 {
                    element.as_str()
                } else {
                    ""
                };
                (node.span.clone(), kept.to_owned())
            })
            .collect();
        return apply(xml, edits);
    }
    let at = parsed
        .iter()
        .rfind(|node| name(node).is_some_and(|local| BEFORE_EVEN_AND_ODD.contains(&local.as_str())))
        .map_or(root.tag.range.end, |node| node.span.end);
    insert_child(xml, root, at, &element)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn settings(children: &str) -> String {
        format!(
            r#"<?xml version="1.0"?><w:settings xmlns:w="{}">{children}</w:settings>"#,
            namespaces::W
        )
    }

    #[test]
    fn the_setting_goes_where_the_schema_wants_it() {
        for (before, after) in [
            ("", "<w:compat/>"),
            ("<w:zoom w:percent=\"90\"/>", ""),
            (
                "<w:defaultTabStop w:val=\"708\"/><w:defaultTableStyle w:val=\"T\"/>",
                "<w:characterSpacingControl w:val=\"doNotCompress\"/><w:compat><w:view/></w:compat>",
            ),
        ] {
            let source = settings(&format!("{before}{after}"));
            let on = set_even_and_odd(&source, true).unwrap();
            assert_eq!(
                on,
                settings(&format!("{before}<w:evenAndOddHeaders/>{after}"))
            );
            assert_eq!(set_even_and_odd(&on, true).unwrap(), on);
            assert_eq!(set_even_and_odd(&on, false).unwrap(), source);
        }
    }

    #[test]
    fn an_authored_value_is_replaced_and_other_spellings_are_followed() {
        for off in ["0", "&#48;", "f&#x61;lse"] {
            let source = settings(&format!("<w:evenAndOddHeaders w:val=\"{off}\"/>"));
            assert_eq!(
                set_even_and_odd(&source, true).unwrap(),
                settings("<w:evenAndOddHeaders/>")
            );
            assert_eq!(set_even_and_odd(&source, false).unwrap(), source);
        }
        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        assert_eq!(
            set_even_and_odd(&format!("<settings xmlns=\"{strict}\"/>"), true).unwrap(),
            format!("<settings xmlns=\"{strict}\"><evenAndOddHeaders/></settings>")
        );
        assert_eq!(set_even_and_odd("<w:styles/>", true), None);
        assert_eq!(set_even_and_odd("", true), None);
    }
}
