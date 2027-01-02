//! Effective run formatting read from source XML, independent of the editing session.

use std::collections::HashMap;

use docx_parse::{TextFormatting, Theme, XmlElement, merge_text_formatting, parse_run_properties};

use super::package::parse;
use super::xml::{Namespaces, is_bookkeeping_element, run_text};

/// Run formatting as runs of equal formatting: `(units, readings)`, where the readings are
/// [`RunStyles::effective`]'s.
pub(crate) type Formats = Vec<(u32, [TextFormatting; 2])>;

/// Resolved complex-script values as `(units, [bold, italic])` runs.
pub(crate) type ComplexScript = Vec<(u32, [bool; 2])>;

/// Which revisions a paragraph read keeps.
#[derive(Clone, Copy, Eq, PartialEq)]
pub(crate) enum View {
    /// Tracked changes are not expected.
    Plain,
    /// Deleted runs kept, inserted runs skipped.
    Original,
    /// Inserted runs kept, deleted runs skipped.
    Accepted,
}

type Toggle = (
    fn(&TextFormatting) -> Option<bool>,
    fn(&mut TextFormatting, Option<bool>),
);

/// The properties whose style values toggle rather than override.
const TOGGLES: [Toggle; 13] = [
    (|f| f.bold, |f, v| f.bold = v),
    (|f| f.bold_cs, |f, v| f.bold_cs = v),
    (|f| f.italic, |f, v| f.italic = v),
    (|f| f.italic_cs, |f, v| f.italic_cs = v),
    (|f| f.all_caps, |f, v| f.all_caps = v),
    (|f| f.small_caps, |f, v| f.small_caps = v),
    (|f| f.strike, |f, v| f.strike = v),
    (|f| f.double_strike, |f, v| f.double_strike = v),
    (|f| f.emboss, |f, v| f.emboss = v),
    (|f| f.imprint, |f, v| f.imprint = v),
    (|f| f.outline, |f, v| f.outline = v),
    (|f| f.shadow, |f, v| f.shadow = v),
    (|f| f.hidden, |f, v| f.hidden = v),
];

/// The styles and theme a package's runs resolve against.
pub(crate) struct RunStyles {
    defaults: Option<TextFormatting>,
    chains: HashMap<String, Chain>,
    default_paragraph: Option<String>,
    theme: Theme,
    resolver: crate::seed::StyleResolver,
}

/// A style's merged run properties.
struct Chain {
    merged: Option<TextFormatting>,
}

/// A style as its own definition states it, before inheritance.
struct Level {
    based_on: Option<String>,
    r_pr: Option<TextFormatting>,
}

const MAX_CHAIN: usize = 64;

impl RunStyles {
    pub(crate) fn read(parts: &[(String, Vec<u8>)]) -> Result<Self, String> {
        let part = |name: &str| {
            parts
                .iter()
                .find(|(path, _)| path == name)
                .map(|(_, bytes)| bytes.as_slice())
        };
        let (theme, definitions) = crate::seed::package_styles(parts)?;
        let resolver = crate::seed::StyleResolver::new(definitions.as_ref());
        let mut levels = HashMap::new();
        let mut defaults = None;
        let mut default_paragraph = None;
        if let Some(xml) = part("word/styles.xml").filter(|xml| !xml.is_empty()) {
            let document =
                parse(xml, "word/styles.xml").ok_or("word/styles.xml is not readable")?;
            let children = document
                .root()
                .into_iter()
                .flat_map(XmlElement::child_elements);
            for element in children {
                match element.local_name() {
                    "docDefaults" => {
                        defaults = parse_run_properties(
                            element
                                .child("w", "rPrDefault")
                                .and_then(|default| default.child("w", "rPr")),
                            Some(&theme),
                        );
                    }
                    "style" => {
                        let Some(id) = element.attribute(Some("w"), "styleId") else {
                            continue;
                        };
                        let value = |name| {
                            element
                                .child("w", name)
                                .and_then(|child| child.attribute(Some("w"), "val"))
                        };
                        if default_paragraph.is_none()
                            && element.attribute(Some("w"), "type") == Some("paragraph")
                            && element.parse_boolean_attribute(Some("w"), "default") == Some(true)
                        {
                            default_paragraph = Some(id.to_owned());
                        }
                        levels.insert(
                            id.to_owned(),
                            Level {
                                based_on: value("basedOn").map(str::to_owned),
                                r_pr: parse_run_properties(element.child("w", "rPr"), Some(&theme)),
                            },
                        );
                    }
                    _ => {}
                }
            }
        }
        let mut chains = HashMap::with_capacity(levels.len());
        for id in levels.keys() {
            let mut chain: Vec<(&str, &Level)> = Vec::new();
            let mut cursor = Some(id.as_str());
            while let Some((id, level)) = cursor.and_then(|id| levels.get_key_value(id)) {
                if chain.len() == MAX_CHAIN || chain.iter().any(|(seen, _)| *seen == id) {
                    return Err(format!("style {id:?} has an unbounded basedOn chain"));
                }
                chain.push((id, level));
                cursor = level.based_on.as_deref();
            }
            let merged = chain.iter().rev().fold(None, |merged, (_, level)| {
                merge_text_formatting(merged.as_ref(), level.r_pr.as_ref())
            });
            chains.insert(id.clone(), Chain { merged });
        }
        Ok(Self {
            defaults,
            chains,
            default_paragraph,
            theme,
            resolver,
        })
    }

    /// Effective run formatting with shared style-toggle resolution.
    pub(crate) fn effective(
        &self,
        style: Option<&str>,
        direct: Option<&TextFormatting>,
    ) -> [TextFormatting; 2] {
        let chain = |id: Option<&str>| id.and_then(|id| self.chains.get(id));
        let paragraph = chain(style).or_else(|| chain(self.default_paragraph.as_deref()));
        let character = chain(direct.and_then(|direct| direct.style_id.as_deref()));
        let styled = merge_text_formatting(
            self.defaults.as_ref(),
            paragraph.and_then(|chain| chain.merged.as_ref()),
        );
        let styled = merge_text_formatting(
            styled.as_ref(),
            character.and_then(|chain| chain.merged.as_ref()),
        );
        let mut effective = merge_text_formatting(styled.as_ref(), direct).unwrap_or_default();
        let direct = direct.and_then(|direct| serde_json::to_value(direct).ok());
        let resolved = self
            .resolver
            .effective_run_formatting(style, direct.as_ref())
            .and_then(|value| docx_parse::json::read_model_tree(&value).ok())
            .unwrap_or_default();
        for (get, set) in TOGGLES {
            set(&mut effective, get(&resolved));
        }
        [effective.clone(), effective]
    }

    /// The effective formatting of `paragraph`'s text units in `view` and their own complex-script
    /// bold and italic, or `None` when it holds content other than runs of text, tabs, special
    /// hyphens and line breaks.
    pub(crate) fn paragraph(
        &self,
        paragraph: &XmlElement,
        ns: &mut Namespaces,
        view: View,
    ) -> Option<(Formats, ComplexScript)> {
        let mark = ns.enter(paragraph);
        let mut read = Read {
            styles: self,
            style: None,
            formats: Vec::new(),
            complex_script: Vec::new(),
        };
        let complete = paragraph
            .child_elements()
            .all(|child| read.child(child, ns, view));
        ns.leave(mark);
        complete.then_some((read.formats, read.complex_script))
    }
}

struct Read<'a> {
    styles: &'a RunStyles,
    style: Option<String>,
    formats: Formats,
    complex_script: ComplexScript,
}

fn push<T: PartialEq>(runs: &mut Vec<(u32, T)>, units: u32, value: T) {
    match runs.last_mut() {
        Some((count, last)) if *last == value => *count += units,
        _ => runs.push((units, value)),
    }
}

impl Read<'_> {
    fn child(&mut self, child: &XmlElement, ns: &mut Namespaces, view: View) -> bool {
        let mark = ns.enter(child);
        let complete = match ns.w_local(child) {
            Some("pPr") => {
                self.style = child
                    .child_elements()
                    .find(|property| ns.w_local(property) == Some("pStyle"))
                    .and_then(|property| property.attribute(Some("w"), "val"))
                    .map(str::to_owned);
                true
            }
            Some("r") => self.run(child, ns, view),
            Some("ins") if view == View::Accepted => {
                child.child_elements().all(|run| self.wrapped(run, ns))
            }
            Some("del") if view == View::Original => {
                child.child_elements().all(|run| self.wrapped(run, ns))
            }
            Some("ins") if view == View::Original => true,
            Some("del") if view == View::Accepted => true,
            name if is_bookkeeping_element(name) => true,
            _ => false,
        };
        ns.leave(mark);
        complete
    }

    fn wrapped(&mut self, run: &XmlElement, ns: &mut Namespaces) -> bool {
        let mark = ns.enter(run);
        let complete = match ns.w_local(run) {
            Some("r") => self.run(run, ns, View::Plain),
            name => is_bookkeeping_element(name),
        };
        ns.leave(mark);
        complete
    }

    fn run(&mut self, run: &XmlElement, ns: &mut Namespaces, view: View) -> bool {
        let mut direct = None;
        let mut units = 0u32;
        for child in run.child_elements() {
            let mark = ns.enter(child);
            let local = ns.w_local(child);
            ns.leave(mark);
            match local {
                Some("rPr") => {
                    let properties = match (view, child.child("w", "rPrChange")) {
                        (View::Plain, Some(_)) => return false,
                        (View::Original, Some(change)) => change.child("w", "rPr"),
                        _ => Some(child),
                    };
                    direct = parse_run_properties(properties, Some(&self.styles.theme));
                }
                Some("t" | "delText") => {
                    units += run_text(child).encode_utf16().count() as u32;
                }
                Some("tab" | "softHyphen" | "noBreakHyphen" | "br") => units += 1,
                name if is_bookkeeping_element(name) => {}
                _ => return false,
            }
        }
        if units == 0 {
            return true;
        }
        let effective = self
            .styles
            .effective(self.style.as_deref(), direct.as_ref());
        let script = [
            effective[0].bold_cs == Some(true),
            effective[0].italic_cs == Some(true),
        ];
        push(&mut self.formats, units, effective);
        push(&mut self.complex_script, units, script);
        true
    }
}

#[cfg(test)]
mod tests {
    use super::RunStyles;
    use crate::layout_request::{measurement, region_layout_request};
    use crate::seed::fixture;
    use crate::session::{EditSessionCore, Host};
    use serde_json::{Value, json};

    const FONT: &[u8] = include_bytes!("../../../docx-raster/tests/assets/Carlito-Regular.ttf");

    #[test]
    fn absent_styles_agree_across_compare_editing_and_preview() {
        let source = fixture::Package::new(&"<w:p/>".repeat(80));
        let compare = RunStyles::read(&source.parts()).unwrap();
        let bytes = source.bytes();
        let session = EditSessionCore::new(7, Host::deterministic());
        let full = session.seed_from_docx(&bytes, None).unwrap();
        let full: Value = serde_json::from_str(&full).unwrap();
        let styles = session.paragraph_style_resolver().unwrap();
        for resolver in [&compare.resolver, styles.as_ref().unwrap()] {
            let props = resolver.paragraph_defaults(None, None);
            assert_eq!(props["spaceAfter"].as_f64(), Some(160.0));
            assert_eq!(props["lineSpacing"].as_f64(), Some(278.0));
            assert_eq!(props["lineSpacingRule"], "auto");
        }
        for budget in [None, Some(2)] {
            let preview = EditSessionCore::new(8, Host::deterministic());
            let host = preview
                .open_docx_preview_with_budget(&bytes, 4, budget)
                .unwrap()
                .unwrap();
            let host: Value = serde_json::from_str(&host).unwrap();
            assert_eq!(
                host["envelope"]["document"]["package"]["styles"],
                full["envelope"]["document"]["package"]["styles"]
            );
        }
    }

    #[test]
    fn compare_and_next_style_require_the_exact_styles_path() {
        let xml = format!(
            "<w:styles {}><w:style w:styleId='A'><w:next w:val='B'/></w:style><w:style w:styleId='B'/></w:styles>",
            fixture::NS
        );
        for (name, expected) in [("styles.xml", Some("B")), ("Styles.xml", None)] {
            let source = fixture::Package::new("<w:p/>").part(name, "", "", "other", &xml);
            let compare = RunStyles::read(&source.parts()).unwrap();
            let session = EditSessionCore::new(7, Host::deterministic());
            session.seed_from_docx(&source.bytes(), None).unwrap();
            let styles = session.paragraph_style_resolver().unwrap();
            for resolver in [&compare.resolver, styles.as_ref().unwrap()] {
                let next = resolver.next_paragraph_style(Some("A"));
                assert_eq!(next.as_deref(), expected, "{name}");
                let defaults = resolver.paragraph_defaults(None, None);
                assert_eq!(defaults.contains_key("spaceAfter"), expected.is_some());
            }
        }
    }

    #[test]
    fn paragraph_defaults_agree_across_parse_seed_and_style_resolution() {
        let cases: Vec<Value> = serde_json::from_str(include_str!(
            "../../tests/fixtures/paragraph-defaults/cases.json"
        ))
        .unwrap();
        let body: String = (1..=64)
            .map(|id| fixture::para(&format!("{id:08X}"), &fixture::run("Body")))
            .collect();
        for case in cases {
            let source = fixture::Package::new(&body).styles(&format!(
                r#"<w:styles {} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{}</w:styles>"#,
                fixture::NS,
                case["xml"].as_str().unwrap()
            ));
            let bytes = source.bytes();
            let s3 = docx_parse::parse_docx_s3_projection(&bytes).unwrap();
            let s9 = docx_parse::parse_docx_s9_wire(&bytes, Default::default()).unwrap();
            assert_eq!(s3.styles, s9.document.package.styles);
            let package = json!(s9.document.package);
            assert!(package["styles"]["docDefaults"].is_object(), "{case}");
            let session = EditSessionCore::new(7, Host::deterministic());
            session.seed_from_docx(&bytes, None).unwrap();
            let paragraphs: Value =
                serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
            let compare = RunStyles::read(&source.parts()).unwrap();
            let styles = session.paragraph_style_resolver().unwrap();
            let resolved = styles.as_ref().unwrap().paragraph_defaults(None, None);
            drop(styles);
            let after = case["after"].as_f64();
            let line = case["line"].as_f64();
            for props in [
                &package["styles"]["docDefaults"]["pPr"],
                &paragraphs[0]["properties"],
                &json!(resolved),
                &json!(compare.resolver.paragraph_defaults(None, None)),
            ] {
                assert_eq!(props["spaceAfter"].as_f64(), after, "{case}");
                assert_eq!(props["lineSpacing"].as_f64(), line, "{case}");
                assert_eq!(props["lineSpacingRule"].as_str(), line.map(|_| "auto"));
            }

            let fresh = EditSessionCore::new(8, Host::deterministic());
            let font = session.register_measure_font(FONT).unwrap();
            assert_eq!(fresh.register_measure_font(FONT).unwrap(), font);
            let mut request = region_layout_request(&package, 0.0);
            request["measurement"] = measurement(&package);
            request["measurement"]["fontChains"] = json!({"calibri|0|0": [font]});
            let request = request.to_string();
            let layout = |core: &EditSessionCore| {
                core.layout_document_with_regions_retained_json(&request)
                    .unwrap()
            };
            layout(&session);
            session
                .insert_text("body", "00000001", 2, "edited ", None, None)
                .unwrap();
            let calls = || session.engine.stats().incremental_pagination_calls;
            let before = calls();
            let incremental = layout(&session);
            assert_eq!(calls(), before + 1);
            fresh.apply_update(&session.encode_state()).unwrap();
            assert_eq!(incremental, layout(&fresh), "{case}");
        }
    }
}
