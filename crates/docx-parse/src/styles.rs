//! Style definitions and insertion-ordered `basedOn` resolution.

use indexmap::{IndexMap, IndexSet};
use serde::{Deserialize, Serialize};

use crate::formatting::{
    ParagraphFormatting, TableCellFormatting, TableFormatting, TableRowFormatting, TextFormatting,
    merge_cell_formatting, merge_paragraph_formatting, merge_row_formatting,
    merge_table_formatting, merge_text_formatting, parse_paragraph_properties,
    parse_run_properties, parse_table_cell_properties, parse_table_properties,
    parse_table_row_properties,
};
use crate::settings::is_valid_utf8_xml_text;
use crate::theme::Theme;
use crate::xml::{ParseBudget, ParseError, XmlElement, parse_on_off, parse_xml};

pub type StyleMap = IndexMap<String, Style>;

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Style {
    pub style_id: String,
    #[serde(rename = "type")]
    pub style_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub based_on: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub next: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub link: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ui_priority: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub semi_hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub unhide_when_used: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub q_format: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub personal: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub p_pr: Option<ParagraphFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub r_pr: Option<TextFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tbl_pr: Option<TableFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tr_pr: Option<TableRowFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tc_pr: Option<TableCellFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tbl_style_pr: Option<Vec<TableStyleConditional>>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TableStyleConditional {
    #[serde(rename = "type")]
    pub conditional_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub p_pr: Option<ParagraphFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub r_pr: Option<TextFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tbl_pr: Option<TableFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tr_pr: Option<TableRowFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tc_pr: Option<TableCellFormatting>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct DocDefaults {
    #[serde(rename = "rPr", skip_serializing_if = "Option::is_none")]
    pub r_pr: Option<TextFormatting>,
    #[serde(rename = "pPr", skip_serializing_if = "Option::is_none")]
    pub p_pr: Option<ParagraphFormatting>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct LatentStyles {
    pub def_locked_state: bool,
    #[serde(rename = "defUIPriority", skip_serializing_if = "Option::is_none")]
    pub def_ui_priority: Option<f64>,
    pub def_semi_hidden: bool,
    pub def_unhide_when_used: bool,
    pub def_q_format: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub count: Option<f64>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct StyleDefinitions {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_defaults: Option<DocDefaults>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub latent_styles: Option<LatentStyles>,
    pub styles: Vec<Style>,
}

thread_local! {
    static LOCALIZED_NORMAL: std::cell::RefCell<Option<String>> =
        const { std::cell::RefCell::new(None) };
}

/// Use the Word UI's exact built-in Normal name for synchronous imports on this thread.
/// Only the font size of the style with that name is taken over. An empty name disables localized matching. Outside this scope the optional build
/// setting `BETTEROFFICE_DOCX_NORMAL_STYLE_NAME` supplies the host default.
pub fn with_localized_normal_name<T>(name: &str, parse: impl FnOnce() -> T) -> T {
    struct Restore(Option<String>);
    impl Drop for Restore {
        fn drop(&mut self) {
            LOCALIZED_NORMAL.set(self.0.take());
        }
    }

    let _restore = Restore(LOCALIZED_NORMAL.replace(Some(name.to_owned())));
    parse()
}

/// The name localized matching uses on this thread now, empty when it is off.
pub fn localized_normal_name() -> String {
    LOCALIZED_NORMAL.with_borrow(|local| {
        local
            .as_deref()
            .or(option_env!("BETTEROFFICE_DOCX_NORMAL_STYLE_NAME"))
            .unwrap_or_default()
            .to_owned()
    })
}

fn matches_localized_normal(name: Option<&str>) -> bool {
    let Some(name) = name.filter(|name| !name.is_empty() && *name != "Normal") else {
        return false;
    };
    LOCALIZED_NORMAL.with_borrow(|local| {
        local
            .as_deref()
            .or(option_env!("BETTEROFFICE_DOCX_NORMAL_STYLE_NAME"))
            == Some(name)
    })
}

pub fn parse_styles(
    xml: &[u8],
    theme: Option<&Theme>,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<StyleMap, ParseError> {
    if !is_valid_utf8_xml_text(xml) {
        return Ok(StyleMap::new());
    }
    let document = parse_xml(xml, part, budget)?;
    parse_style_map(document.root(), theme, part, budget)
}

pub(crate) fn word_paragraph_defaults() -> ParagraphFormatting {
    ParagraphFormatting {
        space_after: Some(160.0),
        line_spacing: Some(278.0),
        line_spacing_rule: Some("auto".to_owned()),
        ..ParagraphFormatting::default()
    }
}

pub fn parse_style_definitions(
    xml: &[u8],
    theme: Option<&Theme>,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<StyleDefinitions, ParseError> {
    if !is_valid_utf8_xml_text(xml) {
        return Ok(StyleDefinitions::default());
    }
    let document = parse_xml(xml, part, budget)?;
    let Some(root) = document.root() else {
        return Ok(StyleDefinitions::default());
    };
    let defaults = root.child("w", "docDefaults");
    let mut doc_defaults = parse_doc_defaults(defaults, theme);
    if omits_paragraph_defaults(root, defaults) {
        doc_defaults.get_or_insert_default().p_pr = Some(word_paragraph_defaults());
    }
    let latent_styles = root.child("w", "latentStyles").map(|element| LatentStyles {
        def_locked_state: element.parse_boolean_attribute(Some("w"), "defLockedState")
            == Some(true),
        def_ui_priority: element.parse_numeric_attribute(Some("w"), "defUIPriority", 1.0),
        def_semi_hidden: element.parse_boolean_attribute(Some("w"), "defSemiHidden") == Some(true),
        def_unhide_when_used: element.parse_boolean_attribute(Some("w"), "defUnhideWhenUsed")
            == Some(true),
        def_q_format: element.parse_boolean_attribute(Some("w"), "defQFormat") == Some(true),
        count: element.parse_numeric_attribute(Some("w"), "count", 1.0),
    });
    let styles: Vec<_> = parse_style_map(Some(root), theme, part, budget)?
        .into_values()
        .collect();
    if styles.is_empty()
        && let Some(defaults) = &mut doc_defaults
        && defaults.r_pr == Some(TextFormatting::default())
    {
        defaults.r_pr = None;
    }
    Ok(StyleDefinitions {
        doc_defaults,
        latent_styles,
        styles,
    })
}

fn parse_style_map(
    root: Option<&XmlElement>,
    theme: Option<&Theme>,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<StyleMap, ParseError> {
    let mut styles = StyleMap::new();
    let Some(root) = root else { return Ok(styles) };
    let mut normal_id = None;
    for element in root.children_named("w", "style") {
        budget.charge_leaf_value(part)?;
        let style = parse_style(element, theme, part, budget)?;
        if !style.style_id.is_empty() {
            if style.style_type == "paragraph"
                && element.parse_boolean_attribute(Some("w"), "customStyle") != Some(true)
            {
                if style.default == Some(true) && style.name.as_deref() == Some("Normal") {
                    normal_id = Some(style.style_id.clone());
                } else if matches_localized_normal(style.name.as_deref())
                    && let Some(size) = style.r_pr.as_ref().and_then(|props| props.font_size)
                    && let Some(normal) = normal_id.as_ref().and_then(|id| styles.get_mut(id))
                {
                    normal.r_pr.get_or_insert_with(Default::default).font_size = Some(size);
                }
            }
            styles.insert(style.style_id.clone(), style);
        }
    }

    // Resolution uses the live map in insertion order, including cycles.
    let ids: Vec<_> = styles.keys().cloned().collect();
    for style_id in ids {
        let Some(style) = styles.get(&style_id).cloned() else {
            continue;
        };
        let resolved = resolve_style_inheritance(&style, &styles, part, budget)?;
        styles.insert(style_id, resolved);
    }
    Ok(styles)
}

fn parse_style(
    element: &XmlElement,
    theme: Option<&Theme>,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Style, ParseError> {
    let default = element
        .attribute(Some("w"), "default")
        .filter(|value| !value.is_empty())
        .map(|value| parse_on_off(value) == Some(true));
    let mut style = Style {
        style_id: element
            .attribute(Some("w"), "styleId")
            .unwrap_or_default()
            .to_owned(),
        style_type: element
            .attribute(Some("w"), "type")
            .unwrap_or("paragraph")
            .to_owned(),
        name: child_attribute(element, "name", "val"),
        based_on: child_attribute(element, "basedOn", "val"),
        next: child_attribute(element, "next", "val"),
        link: child_attribute(element, "link", "val"),
        ui_priority: numeric_child(element, "uiPriority", "val"),
        hidden: boolean_child(element, "hidden"),
        semi_hidden: boolean_child(element, "semiHidden"),
        unhide_when_used: boolean_child(element, "unhideWhenUsed"),
        q_format: boolean_child(element, "qFormat"),
        default,
        personal: boolean_child(element, "personal"),
        p_pr: parse_paragraph_properties(element.child("w", "pPr"), theme),
        r_pr: parse_run_properties(element.child("w", "rPr"), theme),
        tbl_pr: parse_table_properties(element.child("w", "tblPr")),
        tr_pr: parse_table_row_properties(element.child("w", "trPr")),
        tc_pr: parse_table_cell_properties(element.child("w", "tcPr")),
        tbl_style_pr: None,
    };
    let conditional_elements: Vec<_> = element.children_named("w", "tblStylePr").collect();
    if !conditional_elements.is_empty() {
        let mut conditionals = Vec::new();
        for conditional in conditional_elements {
            budget.charge_leaf_value(part)?;
            let Some(conditional_type) = conditional
                .attribute(Some("w"), "type")
                .filter(|raw| !raw.is_empty())
            else {
                continue;
            };
            conditionals.push(TableStyleConditional {
                conditional_type: conditional_type.to_owned(),
                p_pr: parse_paragraph_properties(conditional.child("w", "pPr"), theme),
                r_pr: parse_run_properties(conditional.child("w", "rPr"), theme),
                tbl_pr: parse_table_properties(conditional.child("w", "tblPr")),
                tr_pr: parse_table_row_properties(conditional.child("w", "trPr")),
                tc_pr: parse_table_cell_properties(conditional.child("w", "tcPr")),
            });
        }
        style.tbl_style_pr = Some(conditionals);
    }
    Ok(style)
}

fn omits_paragraph_defaults(root: &XmlElement, defaults: Option<&XmlElement>) -> bool {
    fn has_alternate_content(element: &XmlElement) -> bool {
        element.local_name() == "AlternateContent"
            || element.child_elements().any(has_alternate_content)
    }

    fn has_other_defaults(element: &XmlElement, known: Option<&XmlElement>) -> bool {
        element.child_elements().any(|child| {
            child.local_name() == "pPrDefault"
                || (child.local_name() == "docDefaults"
                    && known.is_none_or(|d| !std::ptr::eq(d, child)))
                || has_other_defaults(child, known)
        })
    }

    root.name == "w:styles"
        && root.attribute(None, "xmlns:w") == Some(crate::xml::namespaces::W)
        && defaults.is_none_or(|d| {
            d.name == "w:docDefaults"
                && !d
                    .attributes
                    .keys()
                    .any(|key| key == "xmlns" || key.starts_with("xmlns:"))
                && !has_alternate_content(d)
        })
        && !has_other_defaults(root, defaults)
}

fn parse_doc_defaults(element: Option<&XmlElement>, theme: Option<&Theme>) -> Option<DocDefaults> {
    let element = element?;
    let value = DocDefaults {
        r_pr: parse_run_properties(
            element
                .child("w", "rPrDefault")
                .and_then(|element| element.child("w", "rPr")),
            theme,
        ),
        p_pr: parse_paragraph_properties(
            element
                .child("w", "pPrDefault")
                .and_then(|element| element.child("w", "pPr")),
            theme,
        ),
    };
    Some(value)
}

fn resolve_style_inheritance(
    style: &Style,
    styles: &StyleMap,
    part: &str,
    budget: &ParseBudget<'_>,
) -> Result<Style, ParseError> {
    let mut visited = IndexSet::new();
    let mut callers = Vec::new();
    let mut current = style;
    let mut depth = 0usize;
    let mut resolved_parent = loop {
        budget.check_nesting_depth(depth, part)?;
        if visited.contains(&current.style_id) {
            break current.clone();
        }
        visited.insert(current.style_id.clone());
        let Some(parent_id) = current.based_on.as_deref() else {
            break current.clone();
        };
        let Some(parent) = styles.get(parent_id) else {
            break current.clone();
        };
        callers.push(current.clone());
        current = parent;
        depth += 1;
    };

    while let Some(child) = callers.pop() {
        resolved_parent = merge_resolved_parent(&resolved_parent, &child);
    }
    Ok(resolved_parent)
}

fn merge_resolved_parent(parent: &Style, style: &Style) -> Style {
    let mut resolved = style.clone();
    resolved.p_pr = merge_paragraph_formatting(parent.p_pr.as_ref(), style.p_pr.as_ref());
    resolved.r_pr = merge_text_formatting(parent.r_pr.as_ref(), style.r_pr.as_ref());
    if style.style_type == "table" {
        resolved.tbl_pr = merge_table_formatting(parent.tbl_pr.as_ref(), style.tbl_pr.as_ref());
        resolved.tr_pr = merge_row_formatting(parent.tr_pr.as_ref(), style.tr_pr.as_ref());
        resolved.tc_pr = merge_cell_formatting(parent.tc_pr.as_ref(), style.tc_pr.as_ref());
        resolved.tbl_style_pr = merge_table_style_conditionals(
            parent.tbl_style_pr.as_deref(),
            style.tbl_style_pr.as_deref(),
        );
    }
    resolved
}

fn merge_table_style_conditionals(
    parent: Option<&[TableStyleConditional]>,
    child: Option<&[TableStyleConditional]>,
) -> Option<Vec<TableStyleConditional>> {
    match (parent, child) {
        (None, None) => None,
        (Some(parent), None) => Some(parent.to_vec()),
        (None, Some(child)) => Some(child.to_vec()),
        (Some(parent), Some(child)) => {
            let mut merged = parent.to_vec();
            for part in child {
                if let Some(index) = merged
                    .iter()
                    .position(|candidate| candidate.conditional_type == part.conditional_type)
                {
                    let base = merged[index].clone();
                    merged[index] = TableStyleConditional {
                        conditional_type: part.conditional_type.clone(),
                        p_pr: merge_paragraph_formatting(base.p_pr.as_ref(), part.p_pr.as_ref()),
                        r_pr: merge_text_formatting(base.r_pr.as_ref(), part.r_pr.as_ref()),
                        tbl_pr: merge_table_formatting(base.tbl_pr.as_ref(), part.tbl_pr.as_ref()),
                        tr_pr: merge_row_formatting(base.tr_pr.as_ref(), part.tr_pr.as_ref()),
                        tc_pr: merge_cell_formatting(base.tc_pr.as_ref(), part.tc_pr.as_ref()),
                    };
                } else {
                    merged.push(part.clone());
                }
            }
            Some(merged)
        }
    }
}

pub fn get_default_paragraph_style(styles: &StyleMap) -> Option<&Style> {
    styles
        .values()
        .find(|style| style.style_type == "paragraph" && style.default == Some(true))
        .or_else(|| styles.get("Normal"))
}

pub fn get_default_character_style(styles: &StyleMap) -> Option<&Style> {
    styles
        .values()
        .find(|style| style.style_type == "character" && style.default == Some(true))
}

pub fn get_default_table_style(styles: &StyleMap) -> Option<&Style> {
    styles
        .values()
        .find(|style| style.style_type == "table" && style.default == Some(true))
}

pub fn get_styles_by_type<'a>(styles: &'a StyleMap, style_type: &str) -> Vec<&'a Style> {
    styles
        .values()
        .filter(|style| style.style_type == style_type)
        .collect()
}

fn child_attribute(parent: &XmlElement, child: &str, attribute: &str) -> Option<String> {
    parent
        .child("w", child)?
        .attribute(Some("w"), attribute)
        .map(str::to_owned)
}

fn numeric_child(parent: &XmlElement, child: &str, attribute: &str) -> Option<f64> {
    parent
        .child("w", child)?
        .parse_numeric_attribute(Some("w"), attribute, 1.0)
}

fn boolean_child(parent: &XmlElement, child: &str) -> Option<bool> {
    parent
        .child("w", child)
        .map(|element| element.parse_boolean("w"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml::{ParseLimits, namespaces::W};

    fn parse(xml: &str) -> StyleDefinitions {
        let limits = ParseLimits::default();
        parse_style_definitions(
            xml.as_bytes(),
            None,
            "word/styles.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap()
    }

    fn word_spacing() -> Option<ParagraphFormatting> {
        Some(ParagraphFormatting {
            space_after: Some(160.0),
            line_spacing: Some(278.0),
            line_spacing_rule: Some("auto".to_owned()),
            ..Default::default()
        })
    }

    #[test]
    fn only_omitted_paragraph_defaults_inherit_word_spacing() {
        let spacing = word_spacing();
        let run = Some(TextFormatting {
            font_size: Some(22.0),
            ..Default::default()
        });
        let word = Some(DocDefaults {
            p_pr: spacing.clone(),
            r_pr: None,
        });
        let empty = Some(DocDefaults::default());
        let bare = format!("<w:styles xmlns:w='{W}'/>");
        assert_eq!(parse(&bare).doc_defaults, word);
        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        let style = format!("<w:style xmlns:w='{strict}' w:type='paragraph' w:styleId='T'/>");
        for xml in [
            format!("<w:styles xmlns:w='{W}'>{style}</w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:style xmlns:w='{W}' w:styleId='T'/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:style xmlns:w='urn:other'/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:style xmlns:r='urn:other'/></w:styles>"),
            format!(
                "<w:styles xmlns:w='{W}'><w:docDefaults><w:rPrDefault xmlns:w='{strict}'/></w:docDefaults></w:styles>"
            ),
            format!("<w:styles xmlns:w='{W}'><w:docDefaults/>{style}</w:styles>"),
        ] {
            assert_eq!(parse(&xml).doc_defaults, word, "{xml}");
        }
        for (contents, expected) in [
            ("<w:docDefaults/>", &word),
            (
                "<w:style w:type='paragraph' w:styleId='Title'><mc:AlternateContent/></w:style>",
                &word,
            ),
            ("<a:docDefaults/>", &None),
            ("<w:wrap><w:docDefaults/></w:wrap>", &None),
            ("<w:x><w:y><a:pPrDefault/></w:y></w:x>", &None),
            (
                "<mc:AlternateContent><mc:Fallback><w:docDefaults/></mc:Fallback></mc:AlternateContent>",
                &None,
            ),
            ("<w:docDefaults/><w:docDefaults/>", &empty),
            (
                "<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>",
                &empty,
            ),
        ] {
            let xml = format!("<w:styles xmlns:w='{W}'>{contents}</w:styles>");
            assert_eq!(&parse(&xml).doc_defaults, expected, "{xml}");
        }

        let explicit = Some(ParagraphFormatting {
            space_after: Some(0.0),
            ..Default::default()
        });
        for (contents, p_pr) in [
            ("", spacing),
            ("<w:pPrDefault/>", None),
            ("<w:pPrDefault><w:pPr/></w:pPrDefault>", None),
            (
                "<w:pPrDefault><w:pPr><w:spacing w:after='0'/></w:pPr></w:pPrDefault>",
                explicit,
            ),
            ("<a:pPrDefault/>", None),
            ("<w:wrap><w:pPrDefault/></w:wrap>", None),
            ("<mc:AlternateContent/>", None),
            ("<w:AlternateContent/>", None),
            ("<a:AlternateContent/>", None),
        ] {
            let xml = format!(
                "<w:styles xmlns:w='{W}'><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val='22'/></w:rPr></w:rPrDefault>{contents}</w:docDefaults></w:styles>"
            );
            let expected = DocDefaults {
                r_pr: run.clone(),
                p_pr,
            };
            assert_eq!(parse(&xml).doc_defaults, Some(expected), "{xml}");
        }
        for content in [
            "<mc:AlternateContent/><w:rPr><w:sz w:val='22'/></w:rPr>",
            "<w:rPr><w:sz w:val='22'/><mc:AlternateContent/></w:rPr>",
        ] {
            let xml = format!(
                "<w:styles xmlns:w='{W}'><w:docDefaults><w:rPrDefault>{content}</w:rPrDefault></w:docDefaults></w:styles>"
            );
            let expected = DocDefaults {
                r_pr: run.clone(),
                p_pr: None,
            };
            assert_eq!(parse(&xml).doc_defaults, Some(expected), "{xml}");
        }
    }

    #[test]
    fn other_style_namespaces_preserve_parsed_defaults() {
        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        for xml in [
            "<w:styles/>".to_owned(),
            "<a:styles/>".to_owned(),
            "<styles xmlns='urn:other'/>".to_owned(),
            "<w:styles xmlns:w='urn:other'/>".to_owned(),
            format!("<w:settings xmlns:w='{W}'/>"),
            format!("<w:styles xmlns:w='{strict}'/>"),
            format!("<styles xmlns='{W}'/>"),
            format!("<s:styles xmlns:s='{W}'/>"),
        ] {
            assert_eq!(parse(&xml).doc_defaults, None, "{xml}");
        }
        let empty = Some(DocDefaults::default());
        for xml in [
            "<w:styles><w:docDefaults/></w:styles>".to_owned(),
            format!("<w:settings xmlns:w='{W}'><w:docDefaults/></w:settings>"),
            format!("<w:styles xmlns:w='{strict}'><w:docDefaults/></w:styles>"),
            format!("<styles xmlns='{W}'><docDefaults/></styles>"),
            format!("<s:styles xmlns:s='{W}'><s:docDefaults/></s:styles>"),
            format!("<w:styles xmlns:w='{W}' xmlns:s='{strict}'><s:docDefaults/></w:styles>"),
            format!("<w:styles xmlns:w='{W}' xmlns:s='{W}'><s:docDefaults/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><docDefaults/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns:w='{W}'/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns:w='{strict}'/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns='urn:other'/></w:styles>"),
            format!("<w:styles xmlns:w='{W}'><w:docDefaults xmlns:s='urn:other'/></w:styles>"),
        ] {
            assert_eq!(parse(&xml).doc_defaults, empty, "{xml}");
        }
    }

    #[test]
    fn prefixed_paragraph_defaults_are_never_overridden() {
        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        let empty = Some(DocDefaults::default());
        let stated = Some(DocDefaults {
            p_pr: Some(ParagraphFormatting {
                space_after: Some(0.0),
                ..Default::default()
            }),
            r_pr: None,
        });
        let props = "<w:pPr><w:spacing w:after='0'/></w:pPr>";
        for (prefix, binding) in [
            ("w:", format!("xmlns:w='{strict}'")),
            ("x:", format!("xmlns:x='{W}'")),
            ("", format!("xmlns='{W}'")),
        ] {
            let name = format!("{prefix}pPrDefault");
            let p = format!("<{name} {binding}>{props}</{name}>");
            let inherited = format!("<{name}>{props}</{name}>");
            let parent = format!("<w:docDefaults {binding}>{inherited}</w:docDefaults>");
            let sibling = format!("<w:rPrDefault {binding}/><w:pPrDefault>{props}</w:pPrDefault>");
            let wrapped = format!("<w:wrap {binding}><{name}/></w:wrap>");
            let second = format!("<{prefix}docDefaults {binding}/>");
            let defaults = |inner: &str| format!("<w:docDefaults>{inner}</w:docDefaults>");
            let nested = format!("<w:style>{second}</w:style>");
            for (inner, expected) in [
                (defaults(&p), &stated),
                (defaults(&format!("<w:rPrDefault/>{p}")), &stated),
                (defaults(&sibling), &stated),
                (parent, &stated),
                (defaults(&wrapped), &empty),
                (format!("<w:style>{p}</w:style>"), &None),
                (wrapped, &None),
                (format!("<w:docDefaults/>{second}"), &empty),
                (format!("<w:docDefaults/>{nested}"), &empty),
            ] {
                let xml = format!("<w:styles xmlns:w='{W}'>{inner}</w:styles>");
                assert_eq!(&parse(&xml).doc_defaults, expected, "{xml}");
            }
        }
    }

    #[test]
    fn language_edits_never_change_the_paragraph_default_answer() {
        use crate::serializer::patch_style_languages;

        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        let w = " w:val='en-US'";
        let x = " x:val='en-US'";
        let stated = "<w:pPrDefault><w:pPr><w:spacing w:after='0'/></w:pPr></w:pPrDefault>";
        let plain = "<w:rPr><w:lang w:val='en-US'/></w:rPr>";
        let mut docs = std::collections::BTreeSet::new();
        let strict_x = format!(" xmlns:x='{W}' xmlns:w='{strict}'");
        let other_x = format!(" xmlns:x='{W}' xmlns:w='urn:other'");
        for (binding, name, value) in [
            (String::new(), "w:lang", w),
            (format!(" xmlns:w='{W}'"), "w:lang", w),
            (format!(" xmlns:w='{strict}'"), "w:lang", w),
            (format!(" xmlns:w='{strict}'"), "w:lang", ""),
            (" xmlns:w='urn:other'".to_owned(), "w:lang", w),
            (format!(" xmlns='{W}'"), "w:lang", w),
            (format!(" xmlns='{W}'"), "lang", w),
            (" xmlns='urn:other'".to_owned(), "w:lang", w),
            (" xmlns:r='urn:other'".to_owned(), "w:lang", w),
            (format!(" xmlns='{W}'{strict_x}"), "lang", x),
            (strict_x.clone(), "w:lang", w),
            (other_x.clone(), "w:lang", w),
            (strict_x, "x:lang", x),
            (other_x, "x:lang", x),
        ] {
            let rebinds_w = binding.contains(strict) || binding.contains("xmlns:w='urn:other'");
            for site in ["lang", "rPr", "rPrDefault", "docDefaults", "style"] {
                if site == "style" && rebinds_w {
                    continue;
                }
                let at = |tag: &str| if tag == site { binding.as_str() } else { "" };
                let lang = format!("<{name}{}{value}/>", at("lang"));
                let run = format!("<w:rPr{}>{lang}</w:rPr>", at("rPr"));
                let base = if site == "style" { plain } else { &run };
                let rpr = format!("<w:rPrDefault{}>{base}</w:rPrDefault>", at("rPrDefault"));
                let attrs = format!("{} w:type='paragraph' w:styleId='T'", at("style"));
                let run = if matches!(site, "rPrDefault" | "docDefaults") {
                    plain
                } else {
                    &run
                };
                let style = format!("<w:style{attrs}>{run}</w:style>");
                let dd = at("docDefaults");
                docs.insert(style.clone());
                docs.insert(format!("<w:docDefaults{dd}/>{style}"));
                docs.insert(format!("<a:docDefaults/>{style}"));
                for p in [
                    "",
                    "<w:pPrDefault/>",
                    stated,
                    "<mc:AlternateContent/>",
                    "<w:AlternateContent/>",
                    "<a:AlternateContent/>",
                    "<a:docDefaults/>",
                    "<a:pPrDefault/>",
                ] {
                    let defaults = |r: &str| format!("<w:docDefaults{dd}>{r}{p}</w:docDefaults>");
                    docs.insert(defaults(&rpr));
                    docs.insert(defaults("<w:rPrDefault/>") + &style);
                    docs.insert(defaults(&rpr) + &style);
                }
            }
        }
        let paragraph = |xml: &str| parse(xml).doc_defaults.and_then(|d| d.p_pr);
        let langs = |xml: &str| xml.matches("lang").count();
        let clear = r#""lang":null"#;
        let mut eligible = [0; 3];
        let mut ineligible = [0; 3];
        let mut refused = 0;
        for inner in &docs {
            let xml = format!("<w:styles xmlns:w='{W}'>{inner}</w:styles>");
            let before = paragraph(&xml);
            let mut cleared = false;
            let mut updated = false;
            let style = inner.contains("w:styleId").then_some("T");
            for id in std::iter::once("").chain(style) {
                for edit in [clear, r#""lang":"de-DE""#, r#""bidi":"he-IL""#] {
                    let patch = format!(r#"{{"{id}":{{{edit}}}}}"#);
                    let Ok(after) = patch_style_languages(&xml, &patch) else {
                        refused += 1;
                        continue;
                    };
                    if edit == clear {
                        cleared |= langs(&after) < langs(&xml);
                    } else {
                        updated |= after != xml;
                    }
                    assert_eq!(paragraph(&after), before, "{xml} {patch}");
                }
            }
            let [total, removed, changed] = if before == word_spacing() {
                &mut eligible
            } else {
                &mut ineligible
            };
            *total += 1;
            *removed += usize::from(cleared);
            *changed += usize::from(updated);
        }
        let [total, removed, changed] = eligible;
        assert!(
            total >= 180 && removed >= 105 && changed >= 180,
            "eligible: {total} documents, {removed} clears, {changed} changes"
        );
        let [total, removed, changed] = ineligible;
        assert!(
            total >= 1100 && removed >= 730 && changed >= 1100,
            "ineligible: {total} documents, {removed} clears, {changed} changes"
        );
        assert_eq!(refused, 0, "{refused} refused edits");
    }

    #[test]
    fn unreadable_or_rootless_styles_have_no_defaults() {
        let xml = "\u{feff}<w:styles><w:docDefaults><w:pPrDefault/></w:docDefaults></w:styles>";
        let utf16: Vec<u8> = xml.encode_utf16().flat_map(u16::to_le_bytes).collect();
        assert_eq!(StyleDefinitions::default().doc_defaults, None);
        for xml in [utf16.as_slice(), b"", b"<!-- empty -->", b"\xff"] {
            let limits = ParseLimits::default();
            let parsed = parse_style_definitions(
                xml,
                None,
                "word/styles.xml",
                &mut ParseBudget::new(&limits),
            )
            .unwrap();
            assert_eq!(parsed, StyleDefinitions::default());
        }
    }

    #[test]
    fn localized_normal_uses_the_hosts_exact_display_name() {
        let size = |name: &str| {
            let xml = format!(
                r#"<w:styles>
                <w:style w:type="paragraph" w:styleId="Base" w:default="1">
                    <w:name w:val="Normal"/><w:rPr><w:sz w:val="26"/></w:rPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="Other">
                    <w:name w:val="{name}"/><w:aliases w:val="Normal"/>
                    <w:rPr><w:lang w:val="de-DE"/><w:sz w:val="20"/></w:rPr>
                </w:style>
            </w:styles>"#
            );
            parse(&xml).styles[0].r_pr.as_ref().unwrap().font_size
        };
        let original = size("Standard");
        with_localized_normal_name("Normal", || {
            assert_eq!(size("Normal"), Some(26.0));
            assert_eq!(size("Normalny"), Some(26.0));
        });
        let polish = size("Normalny");
        with_localized_normal_name("Standard", || {
            assert_eq!(size("Standard"), Some(20.0));
            assert_eq!(size("STANDARD"), Some(26.0));
            #[cfg(not(target_arch = "wasm32"))]
            std::thread::scope(|scope| {
                assert_eq!(scope.spawn(|| size("Standard")).join().unwrap(), original);
            });
            assert_eq!(size("Normalny"), Some(26.0));
            for name in ["Normální", "標準", "Обычный"] {
                with_localized_normal_name(name, || {
                    assert_eq!(size(name), Some(20.0));
                    assert_eq!(size("Standard"), Some(26.0));
                });
                assert_eq!(size("Standard"), Some(20.0));
            }
            with_localized_normal_name("", || {
                assert_eq!(size("Standard"), Some(26.0));
                assert_eq!(size(""), Some(26.0));
            });
            assert_eq!(size("Standard"), Some(20.0));
        });
        #[cfg(panic = "unwind")]
        {
            let failed = std::panic::catch_unwind(|| {
                with_localized_normal_name("Standard", || panic!("interrupted parse"))
            });
            assert!(failed.is_err());
        }
        assert_eq!(size("Standard"), original);
        assert_eq!(size("Normalny"), polish);
    }

    #[test]
    fn localized_normal_size_applies_to_the_earlier_builtin_and_its_children() {
        let normal = r#"<w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:name w:val="Normal"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style>"#;
        let alternate = r#"<w:style w:type="paragraph" w:styleId="Alternate"><w:name w:val="Normalny"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>"#;
        let child =
            r#"<w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style>"#;
        for (pair, size) in [
            (format!("{normal}{alternate}"), 20.0),
            (format!("{alternate}{normal}"), 24.0),
            (
                format!("{normal}{}", alternate.replace("Normalny", "Willow")),
                24.0,
            ),
            (
                format!(
                    "{normal}{}",
                    alternate.replace("w:type", r#"w:customStyle="1" w:type"#)
                ),
                24.0,
            ),
            (
                format!("{normal}{}", alternate.replace("paragraph", "character")),
                24.0,
            ),
        ] {
            let definitions = with_localized_normal_name("Normalny", || {
                parse(&format!("<w:styles>{child}{pair}</w:styles>"))
            });
            for style in definitions
                .styles
                .iter()
                .filter(|s| s.style_id != "Alternate")
            {
                assert_eq!(style.r_pr.as_ref().unwrap().font_size, Some(size));
            }
        }
    }

    #[test]
    fn parses_on_default_style() {
        let definitions = parse(
            r#"<w:styles><w:style w:type="paragraph" w:styleId="Normal" w:default="on"/></w:styles>"#,
        );
        assert_eq!(definitions.styles[0].default, Some(true));
        let styles = definitions
            .styles
            .into_iter()
            .map(|style| (style.style_id.clone(), style))
            .collect();
        assert_eq!(
            get_default_paragraph_style(&styles).unwrap().style_id,
            "Normal"
        );
    }

    #[test]
    fn preserves_invalid_and_unspecified_default_style_values() {
        for (attribute, expected) in [
            (r#" w:default="garbage""#, Some(false)),
            (r#" w:default="""#, None),
            ("", None),
        ] {
            let definitions = parse(&format!(
                "<w:styles><w:style w:type=\"paragraph\" w:styleId=\"Normal\"{attribute}/></w:styles>"
            ));
            assert_eq!(definitions.styles[0].default, expected);
        }
    }

    #[test]
    fn parses_defaults_latent_flags_and_resolves_all_style_property_bags() {
        let definitions = parse(
            r#"<w:styles><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:latentStyles w:defLockedState="true" w:defUIPriority="99" w:defQFormat="1" w:count="3garbage"/><w:style w:type="table" w:styleId="Base"><w:pPr><w:spacing w:before="100"/></w:pPr><w:rPr><w:b/></w:rPr><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style><w:style w:type="table" w:styleId="Child" w:default="true"><w:basedOn w:val="Base"/><w:pPr><w:spacing w:after="200"/></w:pPr><w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="FF0000"/></w:rPr></w:tblStylePr></w:style></w:styles>"#,
        );
        assert_eq!(
            definitions.doc_defaults.unwrap().r_pr.unwrap().font_size,
            Some(22.0)
        );
        let latent = definitions.latent_styles.unwrap();
        assert!(latent.def_locked_state);
        assert!(latent.def_q_format);
        assert_eq!(latent.count, Some(3.0));
        let latent_json = serde_json::to_value(&latent).unwrap();
        assert_eq!(latent_json["defUIPriority"], 99.0);
        assert!(latent_json.get("defUiPriority").is_none());
        let child = definitions
            .styles
            .iter()
            .find(|style| style.style_id == "Child")
            .unwrap();
        let paragraph = child.p_pr.as_ref().unwrap();
        assert_eq!(paragraph.space_before, Some(100.0));
        assert_eq!(paragraph.space_after, Some(200.0));
        assert_eq!(child.r_pr.as_ref().unwrap().bold, Some(true));
        assert_eq!(
            child.tbl_pr.as_ref().unwrap().width.as_ref().unwrap().value,
            5000.0
        );
        let conditional = &child.tbl_style_pr.as_ref().unwrap()[0];
        assert_eq!(conditional.r_pr.as_ref().unwrap().italic, Some(true));
        assert_eq!(
            conditional
                .r_pr
                .as_ref()
                .unwrap()
                .color
                .as_ref()
                .unwrap()
                .rgb
                .as_deref(),
            Some("FF0000")
        );
    }

    #[test]
    fn typography_inherits_through_character_and_paragraph_styles() {
        let definitions = parse(
            r#"<w:styles><w:docDefaults><w:rPrDefault><w:rPr><w14:ligatures w14:val="standard"/><w14:cntxtAlts/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w14:ligatures w14:val="contextual"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Normal"/></w:style><w:style w:type="character" w:styleId="Base"><w:rPr><w14:ligatures w14:val="all"/><w14:cntxtAlts w14:val="off"/></w:rPr></w:style><w:style w:type="character" w:styleId="Emphasis"><w:basedOn w:val="Base"/><w:rPr><w14:ligatures w14:val="invalid"/></w:rPr></w:style></w:styles>"#,
        );
        let defaults = definitions
            .doc_defaults
            .as_ref()
            .unwrap()
            .r_pr
            .as_ref()
            .unwrap();
        assert_eq!(defaults.ligatures.as_deref(), Some("standard"));
        assert_eq!(defaults.contextual_alternates, Some(true));
        let child = definitions
            .styles
            .iter()
            .find(|style| style.style_id == "Child")
            .unwrap();
        assert_eq!(
            child.r_pr.as_ref().unwrap().ligatures.as_deref(),
            Some("contextual")
        );
        let character = definitions
            .styles
            .iter()
            .find(|style| style.style_id == "Emphasis")
            .unwrap();
        assert_eq!(
            character.r_pr.as_ref().unwrap().ligatures.as_deref(),
            Some("all")
        );
        assert_eq!(
            character.r_pr.as_ref().unwrap().contextual_alternates,
            Some(false)
        );
    }

    #[test]
    fn cyclic_based_on_chains_terminate_and_merge_both_styles() {
        let definitions = parse(
            r#"<w:styles><w:style w:styleId="A"><w:basedOn w:val="B"/><w:pPr><w:jc w:val="left"/></w:pPr></w:style><w:style w:styleId="B"><w:basedOn w:val="A"/><w:pPr><w:spacing w:before="120"/></w:pPr></w:style></w:styles>"#,
        );
        for style in definitions.styles {
            let paragraph = style.p_pr.unwrap();
            assert_eq!(paragraph.alignment.as_deref(), Some("left"));
            assert_eq!(paragraph.space_before, Some(120.0));
        }
    }

    #[test]
    fn widow_control_off_descends_the_based_on_chain_until_a_style_turns_it_back_on() {
        let definitions = parse(
            r#"<w:styles><w:style w:type="paragraph" w:styleId="Normal"><w:pPr><w:widowControl w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Body"><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="200"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Quote"><w:basedOn w:val="Body"/><w:pPr><w:widowControl/></w:pPr></w:style></w:styles>"#,
        );
        let widow_control = |style_id: &str| {
            definitions
                .styles
                .iter()
                .find(|style| style.style_id == style_id)
                .and_then(|style| style.p_pr.as_ref())
                .and_then(|p_pr| p_pr.widow_control)
        };
        assert_eq!(widow_control("Normal"), Some(false));
        assert_eq!(widow_control("Body"), Some(false));
        assert_eq!(widow_control("Quote"), Some(true));
    }

    #[test]
    fn overlong_based_on_chain_returns_a_budget_error_without_recursing_unboundedly() {
        let mut xml = String::from("<w:styles>");
        for index in 0..70 {
            xml.push_str(&format!(
                "<w:style w:styleId=\"S{index}\"><w:basedOn w:val=\"S{}\"/></w:style>",
                index + 1
            ));
        }
        xml.push_str("<w:style w:styleId=\"S70\"/></w:styles>");
        let limits = ParseLimits::default();
        let error = parse_style_definitions(
            xml.as_bytes(),
            None,
            "word/styles.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap_err();
        assert!(matches!(
            error,
            ParseError::ResourceLimit {
                kind: "nestingDepth",
                ..
            }
        ));
    }
}
