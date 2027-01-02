//! Checked Office Math (OMML) for insertion.

use std::fmt;

use crate::xml::{
    ParseBudget, ParseLimits, XmlElement, XmlNode, is_legal_xml_character, namespaces,
    parse_xml_strict,
};

const MAX_BYTES: usize = 256 * 1024;
const MAX_TEXT_BYTES: usize = 32 * 1024;
const MAX_ELEMENTS: usize = 4096;
const MAX_DEPTH: usize = 64;

/// One `m:oMath` or `m:oMathPara`, written anew from the elements and attributes OMML allows.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Equation {
    omml: String,
    display: bool,
    text: String,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct EquationError(String);

impl fmt::Display for EquationError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "invalid equation: {}", self.0)
    }
}

impl std::error::Error for EquationError {}

type Checked<T> = Result<T, EquationError>;

fn refuse<T>(message: impl Into<String>) -> Checked<T> {
    Err(EquationError(message.into()))
}

impl Equation {
    /// Reads one equation, refusing anything outside the OMML schema and its run properties.
    /// Undeclared `m` and `w` prefixes have their usual meaning.
    pub fn parse(omml: &str) -> Checked<Self> {
        if omml.len() > MAX_BYTES {
            return refuse("it is too long");
        }
        let limits = ParseLimits {
            max_xml_events: 8 * MAX_ELEMENTS,
            max_xml_text_bytes: MAX_TEXT_BYTES,
            max_xml_depth: MAX_DEPTH,
            ..ParseLimits::default()
        };
        let document = parse_xml_strict(
            undeclared(omml).as_bytes(),
            "equation",
            &mut ParseBudget::new(&limits),
        )
        .map_err(|error| EquationError(error.to_string()))?;
        let [root] = document.roots.as_slice() else {
            return refuse("it must be one m:oMath or m:oMathPara");
        };
        let mut writer = Writer::default();
        let name = writer.name(root)?;
        let display = match name.as_str() {
            "m:oMath" => false,
            "m:oMathPara" => true,
            _ => return refuse(format!("{name} is not m:oMath or m:oMathPara")),
        };
        writer.element(root, &name)?;
        let mut declarations = format!(" xmlns:m=\"{}\"", namespaces::M);
        if writer.word {
            declarations.push_str(&format!(" xmlns:w=\"{}\"", namespaces::W));
        }
        writer.out.insert_str(1 + name.len(), &declarations);
        if writer.out.len() > MAX_BYTES {
            return refuse("it is too long");
        }
        Ok(Self {
            omml: writer.out,
            display,
            text: writer.text,
        })
    }

    pub fn omml(&self) -> &str {
        &self.omml
    }

    /// Whether it is a display equation (`m:oMathPara`).
    pub fn is_display(&self) -> bool {
        self.display
    }

    /// The text of its runs.
    pub fn plain_text(&self) -> &str {
        &self.text
    }
}

enum Rule {
    /// Children in order, each `name`, `name?`, `name*` or `name+`; `math` is any math object.
    Sequence(&'static str),
    Leaf(Value),
    Break,
    Text,
}

enum Value {
    OnOff,
    Character,
    Integer(i32, i32),
    OneOf(&'static [&'static str]),
}

const OBJECTS: [&str; 19] = [
    "acc",
    "bar",
    "box",
    "borderBox",
    "d",
    "eqArr",
    "f",
    "func",
    "groupChr",
    "limLow",
    "limUpp",
    "m",
    "nary",
    "phant",
    "rad",
    "sPre",
    "sSub",
    "sSubSup",
    "sSup",
];

fn math_rule(name: &str) -> Option<Rule> {
    use Rule::*;
    use Value::*;
    Some(match name {
        "oMathPara" => Sequence("oMathParaPr? oMath+"),
        "oMathParaPr" => Sequence("jc?"),
        "oMath" => Sequence("math+"),
        "e" | "num" | "den" | "sub" | "sup" | "deg" | "fName" | "lim" => {
            Sequence("argPr? math* ctrlPr?")
        }
        "argPr" => Sequence("argSz?"),
        "r" => Sequence("rPr? w:rPr? t*"),
        "rPr" => Sequence("lit? nor? scr? sty? brk? aln?"),
        "ctrlPr" => Sequence("w:rPr?"),
        "acc" => Sequence("accPr? e"),
        "accPr" => Sequence("chr? ctrlPr?"),
        "bar" => Sequence("barPr? e"),
        "barPr" => Sequence("pos? ctrlPr?"),
        "box" => Sequence("boxPr? e"),
        "boxPr" => Sequence("opEmu? noBreak? diff? brk? aln? ctrlPr?"),
        "borderBox" => Sequence("borderBoxPr? e"),
        "borderBoxPr" => Sequence(
            "hideTop? hideBot? hideLeft? hideRight? strikeH? strikeV? strikeBLTR? strikeTLBR? ctrlPr?",
        ),
        "d" => Sequence("dPr? e+"),
        "dPr" => Sequence("begChr? sepChr? endChr? grow? shp? ctrlPr?"),
        "eqArr" => Sequence("eqArrPr? e+"),
        "eqArrPr" => Sequence("baseJc? maxDist? objDist? rSpRule? rSp? ctrlPr?"),
        "f" => Sequence("fPr? num den"),
        "fPr" => Sequence("type? ctrlPr?"),
        "func" => Sequence("funcPr? fName e"),
        "groupChr" => Sequence("groupChrPr? e"),
        "groupChrPr" => Sequence("chr? pos? vertJc? ctrlPr?"),
        "limLow" => Sequence("limLowPr? e lim"),
        "limUpp" => Sequence("limUppPr? e lim"),
        "m" => Sequence("mPr? mr+"),
        "mPr" => Sequence("baseJc? plcHide? rSpRule? cGpRule? rSp? cSp? cGp? mcs? ctrlPr?"),
        "mcs" => Sequence("mc+"),
        "mc" => Sequence("mcPr?"),
        "mcPr" => Sequence("count? mcJc?"),
        "mr" => Sequence("e+"),
        "nary" => Sequence("naryPr? sub sup e"),
        "naryPr" => Sequence("chr? limLoc? grow? subHide? supHide? ctrlPr?"),
        "phant" => Sequence("phantPr? e"),
        "phantPr" => Sequence("show? zeroWid? zeroAsc? zeroDesc? transp? ctrlPr?"),
        "rad" => Sequence("radPr? deg e"),
        "radPr" => Sequence("degHide? ctrlPr?"),
        "sPre" => Sequence("sPrePr? sub sup e"),
        "sSub" => Sequence("sSubPr? e sub"),
        "sSubSup" => Sequence("sSubSupPr? e sub sup"),
        "sSubSupPr" => Sequence("alnScr? ctrlPr?"),
        "sSup" => Sequence("sSupPr? e sup"),
        "funcPr" | "limLowPr" | "limUppPr" | "sPrePr" | "sSubPr" | "sSupPr" => Sequence("ctrlPr?"),
        "t" => Text,
        "brk" => Break,
        "chr" | "begChr" | "sepChr" | "endChr" => Leaf(Character),
        "lit" | "nor" | "aln" | "opEmu" | "noBreak" | "diff" | "hideTop" | "hideBot"
        | "hideLeft" | "hideRight" | "strikeH" | "strikeV" | "strikeBLTR" | "strikeTLBR"
        | "grow" | "maxDist" | "objDist" | "plcHide" | "subHide" | "supHide" | "show"
        | "zeroWid" | "zeroAsc" | "zeroDesc" | "transp" | "degHide" | "alnScr" => Leaf(OnOff),
        "argSz" => Leaf(Integer(-2, 2)),
        "count" => Leaf(Integer(1, 255)),
        "rSpRule" | "cGpRule" => Leaf(Integer(0, 4)),
        "rSp" | "cSp" | "cGp" => Leaf(Integer(0, 31_680)),
        "pos" | "vertJc" => Leaf(OneOf(&["top", "bot"])),
        "type" => Leaf(OneOf(&["bar", "skw", "lin", "noBar"])),
        "limLoc" => Leaf(OneOf(&["undOvr", "subSup"])),
        "shp" => Leaf(OneOf(&["centered", "match"])),
        "jc" => Leaf(OneOf(&["left", "right", "center", "centerGroup"])),
        "mcJc" => Leaf(OneOf(&["left", "right", "center", "inside", "outside"])),
        "baseJc" => Leaf(OneOf(&[
            "inline", "top", "center", "bottom", "inside", "outside",
        ])),
        "sty" => Leaf(OneOf(&["p", "b", "i", "bi"])),
        "scr" => Leaf(OneOf(&[
            "roman",
            "script",
            "fraktur",
            "double-struck",
            "sans-serif",
            "monospace",
        ])),
        _ => return None,
    })
}

impl Value {
    fn accepts(&self, value: &str) -> bool {
        match self {
            Self::OnOff => ["1", "0", "on", "off", "true", "false"].contains(&value),
            Self::Character => value.chars().count() <= 1,
            Self::Integer(low, high) => value
                .parse::<i32>()
                .is_ok_and(|number| (*low..=*high).contains(&number)),
            Self::OneOf(values) => values.contains(&value),
        }
    }
}

const THEME_FONTS: &[&str] = &[
    "majorEastAsia",
    "majorBidi",
    "majorAscii",
    "majorHAnsi",
    "minorEastAsia",
    "minorBidi",
    "minorAscii",
    "minorHAnsi",
];
const THEME_COLORS: &[&str] = &[
    "dark1",
    "light1",
    "dark2",
    "light2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hyperlink",
    "followedHyperlink",
    "none",
    "background1",
    "text1",
    "background2",
    "text2",
];
const HIGHLIGHTS: &[&str] = &[
    "black",
    "blue",
    "cyan",
    "green",
    "magenta",
    "red",
    "yellow",
    "white",
    "darkBlue",
    "darkCyan",
    "darkGreen",
    "darkMagenta",
    "darkRed",
    "darkYellow",
    "darkGray",
    "lightGray",
    "none",
];
const UNDERLINES: &[&str] = &[
    "single",
    "words",
    "double",
    "thick",
    "dotted",
    "dottedHeavy",
    "dash",
    "dashedHeavy",
    "dashLong",
    "dashLongHeavy",
    "dotDash",
    "dashDotHeavy",
    "dotDotDash",
    "dashDotDotHeavy",
    "wave",
    "wavyHeavy",
    "wavyDouble",
    "none",
];

fn hex(value: &str, digits: usize) -> bool {
    value.len() == digits && value.bytes().all(|byte| byte.is_ascii_hexdigit())
}

fn color(value: &str) -> bool {
    value == "auto" || hex(value, 6)
}

/// Whether a run property takes the attribute `w:{attribute}`; `None` for an unknown property.
fn word_attribute(property: &str, attribute: &str, value: &str) -> Option<bool> {
    let language = || {
        !value.is_empty()
            && value.len() <= 35
            && value
                .bytes()
                .all(|byte| byte.is_ascii_alphanumeric() || byte == b'-')
    };
    Some(match (property, attribute) {
        ("rFonts", "ascii" | "hAnsi" | "eastAsia" | "cs") => {
            !value.is_empty() && value.chars().count() <= 64
        }
        ("rFonts", "asciiTheme" | "hAnsiTheme" | "eastAsiaTheme" | "cstheme") => {
            THEME_FONTS.contains(&value)
        }
        ("rFonts", "hint") => ["default", "eastAsia", "cs"].contains(&value),
        ("b" | "bCs" | "i" | "iCs" | "strike" | "dstrike" | "noProof", "val") => {
            Value::OnOff.accepts(value)
        }
        ("color", "val") => color(value),
        ("color", "themeColor") => THEME_COLORS.contains(&value),
        ("color", "themeTint" | "themeShade") => hex(value, 2),
        ("sz" | "szCs", "val") => Value::Integer(1, 3276).accepts(value),
        ("highlight", "val") => HIGHLIGHTS.contains(&value),
        ("u", "val") => UNDERLINES.contains(&value),
        ("u", "color") => color(value),
        ("lang", "val" | "eastAsia" | "bidi") => language(),
        (
            "rFonts" | "b" | "bCs" | "i" | "iCs" | "strike" | "dstrike" | "noProof" | "color"
            | "sz" | "szCs" | "highlight" | "u" | "lang",
            _,
        ) => false,
        _ => return None,
    })
}

/// Whether Word needs `w:val` on the run property.
fn needs_value(property: &str) -> bool {
    matches!(property, "color" | "sz" | "szCs" | "highlight")
}

#[derive(Default)]
struct Writer {
    out: String,
    text: String,
    scopes: Vec<Vec<(String, String)>>,
    elements: usize,
    word: bool,
}

impl Writer {
    /// The `m:` or `w:` name of an element.
    fn name(&mut self, element: &XmlElement) -> Checked<String> {
        self.scopes.push(declarations(element));
        let name = self.resolve(&element.name, false);
        self.scopes.pop();
        name.map_or_else(
            || refuse(format!("{} is not an equation element", element.name)),
            Ok,
        )
    }

    fn resolve(&self, name: &str, attribute: bool) -> Option<String> {
        let (prefix, local) = name.split_once(':').unwrap_or(("", name));
        if prefix.is_empty() && attribute {
            return None;
        }
        let bound = self
            .scopes
            .iter()
            .rev()
            .flatten()
            .find(|(declared, _)| declared == prefix)
            .map(|(_, uri)| uri.as_str());
        let prefix = match (bound, prefix) {
            (Some(namespaces::M | "http://purl.oclc.org/ooxml/officeDocument/math"), _)
            | (None, "m") => "m",
            (Some(namespaces::W | "http://purl.oclc.org/ooxml/wordprocessingml/main"), _)
            | (None, "w") => "w",
            (None, "xml") => "xml",
            _ => return None,
        };
        Some(format!("{prefix}:{local}"))
    }

    fn element(&mut self, element: &XmlElement, name: &str) -> Checked<()> {
        self.elements += 1;
        if self.elements > MAX_ELEMENTS {
            return refuse("it has too many elements");
        }
        self.scopes.push(declarations(element));
        let result = match name.strip_prefix("m:") {
            Some(local) => self.math(element, name, local),
            None => self.word_properties(element, name),
        };
        self.scopes.pop();
        result
    }

    fn math(&mut self, element: &XmlElement, name: &str, local: &str) -> Checked<()> {
        let Some(rule) = math_rule(local) else {
            return refuse(format!("{name} is not an equation element"));
        };
        let attributes = self.attributes(element, name)?;
        self.out.push('<');
        self.out.push_str(name);
        match rule {
            Rule::Sequence(sequence) => {
                if let Some((attribute, _)) = attributes.first() {
                    return refuse(format!("{name} takes no {attribute}"));
                }
                let children = self.children(element, name)?;
                check_sequence(name, sequence, &children)?;
                if children.is_empty() {
                    self.out.push_str("/>");
                    return Ok(());
                }
                self.out.push('>');
                let letters = self.text.len();
                let only_runs = children.iter().all(|(_, child)| child == "m:r");
                for (child, child_name) in children {
                    self.element(child, &child_name)?;
                }
                if local == "oMath" && only_runs && self.text.len() == letters {
                    return refuse(format!("{name} is empty"));
                }
                self.close(name);
            }
            Rule::Leaf(value) => {
                self.leaf(element, name)?;
                match attributes.as_slice() {
                    [] if matches!(value, Value::OnOff) => {}
                    [(attribute, text)] if attribute == "m:val" && value.accepts(text) => {
                        self.attribute(attribute, text);
                    }
                    _ => return refuse(format!("{name} needs a valid m:val")),
                }
                self.out.push_str("/>");
            }
            Rule::Break => {
                self.leaf(element, name)?;
                match attributes.as_slice() {
                    [] => {}
                    [(attribute, text)]
                        if attribute == "m:alnAt" && Value::Integer(1, 255).accepts(text) =>
                    {
                        self.attribute(attribute, text);
                    }
                    _ => return refuse(format!("{name} takes only a valid m:alnAt")),
                }
                self.out.push_str("/>");
            }
            Rule::Text => {
                if attributes.iter().any(|(attribute, value)| {
                    attribute != "xml:space" || !["preserve", "default"].contains(&value.as_str())
                }) {
                    return refuse(format!("{name} takes only xml:space"));
                }
                let text = text_of(element, name)?;
                if text.trim() != text {
                    self.attribute("xml:space", "preserve");
                }
                self.out.push('>');
                escape(&text, &mut self.out);
                self.text.push_str(&text);
                self.close(name);
            }
        }
        Ok(())
    }

    fn word_properties(&mut self, element: &XmlElement, name: &str) -> Checked<()> {
        self.word = true;
        if name != "w:rPr" {
            return refuse(format!("{name} is not an equation element"));
        }
        if let Some((attribute, _)) = self.attributes(element, name)?.first() {
            return refuse(format!("{name} takes no {attribute}"));
        }
        let children = self.children(element, name)?;
        self.out.push_str("<w:rPr>");
        for (index, (child, child_name)) in children.iter().enumerate() {
            let Some(property) = child_name.strip_prefix("w:") else {
                return refuse(format!("{child_name} is not allowed in {name}"));
            };
            if children[..index]
                .iter()
                .any(|(_, other)| other == child_name)
            {
                return refuse(format!("{child_name} is repeated in {name}"));
            }
            if word_attribute(property, "", "").is_none() {
                return refuse(format!("{child_name} is not a run property of an equation"));
            }
            self.leaf(child, child_name)?;
            self.elements += 1;
            self.scopes.push(declarations(child));
            let attributes = self.attributes(child, child_name)?;
            self.scopes.pop();
            self.out.push('<');
            self.out.push_str(child_name);
            for (attribute, value) in &attributes {
                let valid = attribute
                    .strip_prefix("w:")
                    .and_then(|attribute| word_attribute(property, attribute, value));
                if valid != Some(true) {
                    return refuse(format!("{child_name} has an invalid {attribute}"));
                }
                self.attribute(attribute, value);
            }
            if needs_value(property) && !attributes.iter().any(|(key, _)| key == "w:val") {
                return refuse(format!("{child_name} needs a valid w:val"));
            }
            self.out.push_str("/>");
        }
        self.close(name);
        Ok(())
    }

    /// Attributes by `m:`, `w:` or `xml:` name, without namespace declarations and save ids.
    fn attributes(&self, element: &XmlElement, name: &str) -> Checked<Vec<(String, String)>> {
        let mut attributes = Vec::new();
        for (key, value) in &element.attributes {
            if key == "xmlns" || key.starts_with("xmlns:") {
                continue;
            }
            let Some(resolved) = self.resolve(key, true) else {
                return refuse(format!("{name} takes no {key}"));
            };
            if resolved.starts_with("w:rsid") {
                continue;
            }
            if !value.chars().all(is_legal_xml_character) {
                return refuse(format!("{resolved} holds a character XML does not allow"));
            }
            if attributes.iter().any(|(other, _)| *other == resolved) {
                return refuse(format!("{resolved} is repeated on {name}"));
            }
            attributes.push((resolved, value.clone()));
        }
        Ok(attributes)
    }

    fn children<'e>(
        &mut self,
        element: &'e XmlElement,
        name: &str,
    ) -> Checked<Vec<(&'e XmlElement, String)>> {
        let mut children = Vec::new();
        for child in &element.children {
            match child {
                XmlNode::Element(child) => children.push((child, self.name(child)?)),
                XmlNode::Text(text) if text.trim().is_empty() => {}
                _ => return refuse(format!("{name} holds text outside m:t")),
            }
        }
        Ok(children)
    }

    fn leaf(&mut self, element: &XmlElement, name: &str) -> Checked<()> {
        if self.children(element, name)?.is_empty() {
            Ok(())
        } else {
            refuse(format!("{name} takes no elements"))
        }
    }

    fn attribute(&mut self, name: &str, value: &str) {
        self.out.push(' ');
        self.out.push_str(name);
        self.out.push_str("=\"");
        escape(value, &mut self.out);
        self.out.push('"');
    }

    fn close(&mut self, name: &str) {
        self.out.push_str("</");
        self.out.push_str(name);
        self.out.push('>');
    }
}

/// `xml` without its declaration: a string has no encoding of its own, whatever that one names.
fn undeclared(xml: &str) -> &str {
    let xml = xml.trim();
    xml.strip_prefix("<?xml")
        .filter(|rest| rest.starts_with(char::is_whitespace))
        .and_then(|rest| rest.split_once("?>"))
        .map_or(xml, |(_, rest)| rest.trim_start())
}

fn declarations(element: &XmlElement) -> Vec<(String, String)> {
    element
        .attributes
        .iter()
        .filter_map(|(key, uri)| {
            let prefix = if key == "xmlns" {
                ""
            } else {
                key.strip_prefix("xmlns:")?
            };
            Some((prefix.to_owned(), uri.clone()))
        })
        .collect()
}

fn text_of(element: &XmlElement, name: &str) -> Checked<String> {
    let mut text = String::new();
    for child in &element.children {
        match child {
            XmlNode::Text(part) | XmlNode::CData(part) => text.push_str(part),
            XmlNode::Element(_) => return refuse(format!("{name} takes no elements")),
        }
    }
    if text.chars().all(is_legal_xml_character) {
        Ok(text)
    } else {
        refuse(format!("{name} holds a character XML does not allow"))
    }
}

fn check_sequence(name: &str, sequence: &str, children: &[(&XmlElement, String)]) -> Checked<()> {
    let mut rest = children;
    for item in sequence.split(' ') {
        let wanted = item.trim_end_matches(['?', '*', '+']);
        let matches = |child: &str| match child.strip_prefix("m:") {
            Some(local) if wanted == "math" => local == "r" || OBJECTS.contains(&local),
            Some(local) => local == wanted,
            None => child == wanted,
        };
        let found = rest.iter().take_while(|(_, child)| matches(child)).count();
        let many = item.ends_with(['*', '+']);
        if found == 0 && !item.ends_with(['?', '*']) {
            return refuse(match (wanted, rest.first()) {
                (_, Some((_, child))) => format!("{child} is not allowed there in {name}"),
                ("math", None) => format!("{name} is empty"),
                (_, None) => format!("{name} needs m:{wanted}"),
            });
        }
        rest = &rest[if many { found } else { found.min(1) }..];
    }
    if let Some((_, child)) = rest.first() {
        return refuse(format!("{child} is not allowed there in {name}"));
    }
    if name == "m:rPr" {
        let has = |wanted: &str| children.iter().any(|(_, child)| child == wanted);
        if has("m:nor") && (has("m:scr") || has("m:sty")) {
            return refuse("m:nor does not go with m:scr or m:sty");
        }
    }
    Ok(())
}

fn escape(value: &str, out: &mut String) {
    for character in value.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            _ => out.push(character),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const M: &str = r#" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;
    const W: &str = r#" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

    fn math(content: &str) -> String {
        format!("<m:oMath>{content}</m:oMath>")
    }

    fn run(text: &str) -> String {
        format!("<m:r><m:t>{text}</m:t></m:r>")
    }

    fn arg(name: &str, text: &str) -> String {
        format!("<m:{name}>{}</m:{name}>", run(text))
    }

    #[test]
    fn keeps_every_math_object_as_written() {
        let e = arg("e", "x");
        let sub = arg("sub", "a");
        let sup = arg("sup", "b");
        let control = r#"<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr></m:ctrlPr>"#;
        for object in [
            format!(r#"<m:acc><m:accPr><m:chr m:val="̂"/>{control}</m:accPr>{e}</m:acc>"#),
            format!(r#"<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>{e}</m:bar>"#),
            format!(
                r#"<m:box><m:boxPr><m:opEmu m:val="1"/><m:brk m:alnAt="1"/></m:boxPr>{e}</m:box>"#
            ),
            format!("<m:borderBox><m:borderBoxPr><m:hideTop/></m:borderBoxPr>{e}</m:borderBox>"),
            format!(
                r#"<m:d><m:dPr><m:begChr m:val=""/><m:sepChr m:val="|"/><m:endChr m:val="}}"/></m:dPr>{e}{e}</m:d>"#
            ),
            format!(
                r#"<m:eqArr><m:eqArrPr><m:rSpRule m:val="4"/><m:rSp m:val="20"/></m:eqArrPr>{e}{e}</m:eqArr>"#
            ),
            format!(
                r#"<m:f><m:fPr><m:type m:val="lin"/>{control}</m:fPr>{}{}</m:f>"#,
                arg("num", "1"),
                arg("den", "2")
            ),
            format!("<m:func>{}{e}</m:func>", arg("fName", "sin")),
            format!(
                r#"<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr>{e}</m:groupChr>"#
            ),
            format!("<m:limLow>{e}{}</m:limLow>", arg("lim", "n")),
            format!("<m:limUpp>{e}{}</m:limUpp>", arg("lim", "n")),
            format!(
                r#"<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="2"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs></m:mPr><m:mr>{e}{e}</m:mr></m:m>"#
            ),
            format!(
                r#"<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/><m:grow m:val="1"/></m:naryPr>{sub}{sup}{e}</m:nary>"#
            ),
            format!(r#"<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr>{e}</m:phant>"#),
            format!(r#"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>{e}</m:rad>"#),
            format!("<m:sPre>{sub}{sup}{e}</m:sPre>"),
            format!("<m:sSub>{e}{sub}</m:sSub>"),
            format!("<m:sSubSup><m:sSubSupPr><m:alnScr/></m:sSubSupPr>{e}{sub}{sup}</m:sSubSup>"),
            format!("<m:sSup>{e}{sup}</m:sSup>"),
        ] {
            let name = object[3..].split(['>', ' ']).next().unwrap();
            assert!(OBJECTS.contains(&name), "{name}");
            let omml = math(&object);
            let equation = Equation::parse(&omml).unwrap_or_else(|error| panic!("{omml}: {error}"));
            let word = if object.contains("<w:") { W } else { "" };
            assert_eq!(
                equation.omml(),
                omml.replacen("<m:oMath>", &format!("<m:oMath{M}{word}>"), 1)
            );
            assert!(!equation.is_display());
            assert_eq!(Equation::parse(equation.omml()).unwrap(), equation);
        }
    }

    #[test]
    fn a_display_equation_and_run_properties_keep_their_form() {
        let equation = Equation::parse(&format!(
            r#"<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>{}</m:oMathPara>"#,
            math(r#"<m:r w:rsidR="00AA00AA"><m:rPr><m:sty m:val="b"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:lang w:val="nl-NL"/></w:rPr><m:t xml:space="preserve"> a &lt; b</m:t></m:r>"#)
        ))
        .unwrap();
        assert!(equation.is_display());
        assert_eq!(equation.plain_text(), " a < b");
        assert_eq!(
            equation.omml(),
            format!(
                r#"<m:oMathPara{M}{W}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath><m:r><m:rPr><m:sty m:val="b"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:lang w:val="nl-NL"/></w:rPr><m:t xml:space="preserve"> a &lt; b</m:t></m:r></m:oMath></m:oMathPara>"#
            )
        );
    }

    #[test]
    fn other_prefixes_strict_namespaces_comments_and_cdata_come_out_plain() {
        let plain = Equation::parse(&math(&run("x&amp;y"))).unwrap();
        for omml in [
            r#"<oMath xmlns="http://schemas.openxmlformats.org/officeDocument/2006/math"><r><t>x&#38;y</t></r></oMath>"#,
            r#"<q:oMath xmlns:q="http://purl.oclc.org/ooxml/officeDocument/math"><q:r><q:t>x&amp;y</q:t></q:r></q:oMath>"#,
            "<?xml version=\"1.0\"?>\n<m:oMath>\n  <!-- <w:p/> --><m:r><m:t><![CDATA[x&y]]></m:t></m:r>\n</m:oMath>\n",
        ] {
            assert_eq!(Equation::parse(omml).unwrap(), plain, "{omml}");
        }
    }

    #[test]
    fn reads_a_string_whatever_encoding_it_declares() {
        for encoding in ["utf-16", "ISO-8859-1", "UTF-8"] {
            let declared = format!(
                "<?xml version=\"1.0\" encoding=\"{encoding}\"?>\n{}",
                math(&run("α"))
            );
            let equation = Equation::parse(&declared).unwrap();
            assert_eq!(equation.plain_text(), "α");
        }
    }

    #[test]
    fn refuses_what_is_not_an_equation() {
        let x = run("x");
        for (omml, reason) in [
            (String::new(), "one m:oMath"),
            ("x^2".to_owned(), ""),
            (math(""), "m:oMath is empty"),
            (math("<m:r/>"), "m:oMath is empty"),
            (
                math("<m:r><m:rPr><m:nor/></m:rPr></m:r><m:r><m:t/></m:r>"),
                "m:oMath is empty",
            ),
            (
                format!("<m:oMathPara>{}{}</m:oMathPara>", math(&x), math("<m:r/>")),
                "m:oMath is empty",
            ),
            (format!("{}{}", math(&x), math(&x)), ""),
            (math("<m:r><m:t>x</m:r></m:oMath>"), ""),
            (x.clone(), "m:r is not m:oMath"),
            (math(&format!("{x}y")), "text outside m:t"),
            (math("<m:r><m:t>&nbsp;</m:t></m:r>"), ""),
            (
                math("<m:r><m:t>\u{1}</m:t></m:r>"),
                "character XML does not allow",
            ),
            (
                math("<m:acc><m:accPr><m:chr m:val=\"&#1;\"/></m:accPr><m:e/></m:acc>"),
                "m:val holds a character XML does not allow",
            ),
            (
                math("<m:r><w:rPr><w:rFonts w:ascii=\"A&#xFFFE;\"/></w:rPr><m:t>x</m:t></m:r>"),
                "w:ascii holds a character XML does not allow",
            ),
            (math("<m:f><m:num/></m:f>"), "m:f needs m:den"),
            (
                math("<m:f><m:den/><m:num/></m:f>"),
                "m:den is not allowed there in m:f",
            ),
            (math("<m:nope/>"), "m:nope is not allowed there in m:oMath"),
            (math(&math(&x)), "m:oMath is not allowed there"),
            (
                math(&format!(
                    r#"<m:r><m:rPr><m:nor/><m:sty m:val="p"/></m:rPr></m:r>{x}"#
                )),
                "m:nor",
            ),
            (
                math(
                    r#"<m:rad><m:radPr><m:degHide m:val="maybe"/></m:radPr><m:deg/><m:e/></m:rad>"#,
                ),
                "m:degHide needs a valid m:val",
            ),
            (
                math(r#"<m:rad><m:radPr><m:degHide val="1"/></m:radPr><m:deg/><m:e/></m:rad>"#),
                "m:degHide takes no val",
            ),
            (
                math(r#"<m:r m:val="1"><m:t>x</m:t></m:r>"#),
                "m:r takes no m:val",
            ),
            (
                math(r#"<m:r onclick="x"><m:t>x</m:t></m:r>"#),
                "m:r takes no onclick",
            ),
            (
                format!(r#"<m:oMath xmlns:m="urn:other">{x}</m:oMath>"#),
                "m:oMath is not an equation element",
            ),
        ] {
            let error = Equation::parse(&omml).expect_err(&omml).to_string();
            assert!(
                error.starts_with("invalid equation: ") && error.contains(reason),
                "{omml}: {error}"
            );
        }
    }

    #[test]
    fn refuses_other_document_content() {
        let x = run("x");
        for omml in [
            math(&format!("<w:p>{x}</w:p>")),
            math(&format!(r#"{x}<w:bookmarkStart w:id="1" w:name="a"/>"#)),
            math(&format!(r#"<w:ins w:id="1" w:author="a">{x}</w:ins>"#)),
            math(r#"<m:r><w:instrText>INCLUDETEXT "file"</w:instrText></m:r>"#),
            math("<m:r><w:drawing/><m:t>x</m:t></m:r>"),
            math(r#"<m:r><w:rPr><w:rStyle w:val="A"/></w:rPr><m:t>x</m:t></m:r>"#),
            math(r#"<m:r><w:rPr><w:sz w:val="0"/></w:rPr><m:t>x</m:t></m:r>"#),
            math("<m:r><w:rPr><w:sz/></w:rPr><m:t>x</m:t></m:r>"),
            math("<m:r><w:rPr><w:b/><w:b/></w:rPr><m:t>x</m:t></m:r>"),
            math(r#"<m:r><w:rPr><w:b><w:p/></w:b></w:rPr><m:t>x</m:t></m:r>"#),
            math(&format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{x}</mc:AlternateContent>"#
            )),
            format!("<!DOCTYPE m [<!ENTITY a 'b'>]>{}", math(&x)),
            math(&format!(
                "{}{x}{}",
                "<m:box><m:e>".repeat(40),
                "</m:e></m:box>".repeat(40)
            )),
            math(&x.repeat(3000)),
            math(&run(&"x".repeat(MAX_BYTES))),
        ] {
            assert!(Equation::parse(&omml).is_err(), "{:.200}", omml);
        }
    }
}
