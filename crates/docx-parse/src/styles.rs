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

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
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

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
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

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
pub struct DocDefaults {
    #[serde(rename = "rPr", skip_serializing_if = "Option::is_none")]
    pub r_pr: Option<TextFormatting>,
    #[serde(rename = "pPr", skip_serializing_if = "Option::is_none")]
    pub p_pr: Option<ParagraphFormatting>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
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

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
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
/// An empty name disables localized matching. Outside this scope the optional build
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
    let doc_defaults = parse_doc_defaults(root.child("w", "docDefaults"), theme);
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
    let styles = parse_style_map(Some(root), theme, part, budget)?
        .into_values()
        .collect();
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
    use crate::xml::ParseLimits;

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

    #[test]
    fn an_empty_doc_defaults_element_is_present_but_a_missing_one_is_not() {
        let empty = parse(
            r#"<w:styles><w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults></w:styles>"#,
        );
        assert_eq!(empty.doc_defaults, Some(DocDefaults::default()));
        let missing =
            parse(r#"<w:styles><w:style w:type="paragraph" w:styleId="Title"/></w:styles>"#);
        assert_eq!(missing.doc_defaults, None);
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
