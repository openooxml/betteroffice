//! OMML box layout: an equation becomes positioned glyphs and rules.
//!
//! Metrics are approximations of Cambria Math (advances, axis, script
//! shifts) calibrated against Word output; where the MATH table constants
//! are unavailable the TeX ratios are used. Sizes follow TeX's
//! display/text/script/scriptscript styles with Word's scale factors.

use std::cell::Cell;

use serde::{Deserialize, Serialize};

mod latex;
#[doc(hidden)]
pub use latex::{Equation, math_delimiter, math_neighbours, omml_to_latex};

const PX_PER_PT: f32 = 96.0 / 72.0;
const SCRIPT_SCALE: f32 = 0.7;
const SCRIPT_SCRIPT_SCALE: f32 = 0.58;
const AXIS: f32 = 0.25;
const RULE: f32 = 0.05;
const TEXT_ASCENT: f32 = 0.8;
const TEXT_DESCENT: f32 = 0.2;
/// Height of a bracket glyph's centre above its baseline; centred on the axis,
/// an unstretched bracket sits 0.06em above the content baseline (Word).
const DELIMITER_CENTER: f32 = 0.19;

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum MathItem {
    /// `x` is the pen origin and `y` the baseline, relative to the equation's
    /// left edge and baseline (y grows downward); all in px.
    Glyph {
        text: String,
        x: f32,
        y: f32,
        size: f32,
        width: f32,
        italic: bool,
        bold: bool,
    },
    Rule {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
    },
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct MathLayout {
    pub width: f32,
    pub ascent: f32,
    pub depth: f32,
    pub items: Vec<MathItem>,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Style {
    Display,
    Text,
    Script,
    ScriptScript,
}

impl Style {
    fn scripted(self) -> Style {
        match self {
            Style::Display | Style::Text => Style::Script,
            _ => Style::ScriptScript,
        }
    }
    fn fraction(self) -> Style {
        match self {
            Style::Display => Style::Text,
            Style::Text => Style::Script,
            _ => Style::ScriptScript,
        }
    }
    fn factor(self) -> f32 {
        match self {
            Style::Display | Style::Text => 1.0,
            Style::Script => SCRIPT_SCALE,
            Style::ScriptScript => SCRIPT_SCRIPT_SCALE,
        }
    }
}

#[derive(Debug, Default)]
struct Bx {
    w: f32,
    a: f32,
    d: f32,
    simple: bool,
    items: Vec<Raw>,
}

#[derive(Debug)]
enum Raw {
    Glyph {
        text: String,
        x: f32,
        y: f32,
        size: f32,
        italic: bool,
        bold: bool,
    },
    Rule {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
    },
}

impl Bx {
    fn put(&mut self, other: Bx, dx: f32, dy: f32) {
        for item in other.items {
            self.items.push(match item {
                Raw::Glyph {
                    text,
                    x,
                    y,
                    size,
                    italic,
                    bold,
                } => Raw::Glyph {
                    text,
                    x: x + dx,
                    y: y + dy,
                    size,
                    italic,
                    bold,
                },
                Raw::Rule { x, y, w, h } => Raw::Rule {
                    x: x + dx,
                    y: y + dy,
                    w,
                    h,
                },
            });
        }
    }
    fn hcat(parts: Vec<Bx>) -> Bx {
        let mut out = Bx::default();
        let single = parts.len() == 1;
        let mut x = 0.0;
        for part in parts {
            out.a = out.a.max(part.a);
            out.d = out.d.max(part.d);
            let w = part.w;
            out.simple = single && part.simple;
            out.put(part, x, 0.0);
            x += w;
        }
        out.w = x;
        out
    }
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
enum Namespace {
    Math,
    Word,
    Compatibility,
    #[default]
    Other,
}

#[derive(Debug, Default)]
struct Xml<'a> {
    name: &'a str,
    namespace: Namespace,
    attrs: Vec<(&'a str, String)>,
    val: Option<usize>,
    children: Vec<Xml<'a>>,
    text: String,
}

impl Xml<'_> {
    fn math_name(&self) -> &str {
        if self.namespace == Namespace::Math {
            qualified_name(self.name).1
        } else {
            ""
        }
    }
    fn child(&self, name: &str) -> Option<&Self> {
        self.children.iter().find(|c| c.math_name() == name)
    }
    fn val(&self) -> Option<&str> {
        self.val.map(|i| self.attrs[i].1.as_str())
    }
    fn props_attr(&self, props: &str, attr: &str) -> Option<&str> {
        self.child(props)?.child(attr)?.val()
    }
    fn on_off(&self, props: &str, flag: &str) -> bool {
        self.child(props)
            .and_then(|p| p.child(flag))
            .is_some_and(|n| !matches!(n.val(), Some("false" | "0" | "off")))
    }
    fn word_text(&self) -> bool {
        self.namespace == Namespace::Word
            && matches!(
                qualified_name(self.name).1,
                "t" | "delText" | "instrText" | "delInstrText"
            )
    }
    fn skip_layout(&self) -> bool {
        let local = qualified_name(self.name).1;
        local.ends_with("Pr")
            || self.word_text()
            || matches!(
                (self.namespace, local),
                (Namespace::Word, "del" | "moveFrom")
                    | (Namespace::Compatibility, "AlternateContent")
            )
    }
}

fn qualified_name(name: &str) -> (&str, &str) {
    name.split_once(':').unwrap_or(("", name))
}

fn namespace(
    prefix: &str,
    attrs: &[(&str, String)],
    stack: &[Xml<'_>],
    math_prefix: Option<&str>,
) -> Namespace {
    let uri = std::iter::once(attrs)
        .chain(stack.iter().rev().map(|node| node.attrs.as_slice()))
        .flatten()
        .find(|(key, _)| {
            if prefix.is_empty() {
                *key == "xmlns"
            } else {
                key.strip_prefix("xmlns:") == Some(prefix)
            }
        })
        .map(|(_, uri)| uri.as_str());
    match uri {
        Some(
            "http://schemas.openxmlformats.org/officeDocument/2006/math"
            | "http://purl.oclc.org/ooxml/officeDocument/math",
        ) => Namespace::Math,
        Some(
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            | "http://purl.oclc.org/ooxml/wordprocessingml/main",
        ) => Namespace::Word,
        Some("http://schemas.openxmlformats.org/markup-compatibility/2006") => {
            Namespace::Compatibility
        }
        Some(_) => Namespace::Other,
        None if Some(prefix) == math_prefix => Namespace::Math,
        None => match prefix {
            "m" => Namespace::Math,
            "w" => Namespace::Word,
            "mc" => Namespace::Compatibility,
            _ => Namespace::Other,
        },
    }
}

fn xml_space(c: char) -> bool {
    matches!(c, ' ' | '\t' | '\n' | '\r')
}

fn xml_char(c: char) -> bool {
    matches!(
        c,
        '\t' | '\n' | '\r' | ' '..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}'
    )
}

fn xml_name_start(c: char) -> bool {
    matches!(c,
        'A'..='Z' | '_' | 'a'..='z' | '\u{c0}'..='\u{d6}' | '\u{d8}'..='\u{f6}'
        | '\u{f8}'..='\u{2ff}' | '\u{370}'..='\u{37d}' | '\u{37f}'..='\u{1fff}'
        | '\u{200c}'..='\u{200d}' | '\u{2070}'..='\u{218f}' | '\u{2c00}'..='\u{2fef}'
        | '\u{3001}'..='\u{d7ff}' | '\u{f900}'..='\u{fdcf}' | '\u{fdf0}'..='\u{fffd}'
        | '\u{10000}'..='\u{effff}'
    )
}

fn valid_name(name: &str) -> bool {
    let valid_part = |part: &str| {
        let mut chars = part.chars();
        chars.next().is_some_and(xml_name_start)
            && chars.all(|c| {
                xml_name_start(c)
                    || matches!(
                        c,
                        '-' | '.' | '0'..='9' | '\u{b7}' | '\u{300}'..='\u{36f}' | '\u{203f}'..='\u{2040}'
                    )
            })
    };
    name.split_once(':').map_or_else(
        || valid_part(name),
        |(prefix, local)| valid_part(prefix) && valid_part(local),
    )
}

fn unescape(raw: &str) -> Option<String> {
    let mut out = String::with_capacity(raw.len());
    let mut rest = raw;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        rest = &rest[i..];
        let end = rest.find(';')?;
        let entity = &rest[1..end];
        match entity {
            "amp" => out.push('&'),
            "lt" => out.push('<'),
            "gt" => out.push('>'),
            "quot" => out.push('"'),
            "apos" => out.push('\''),
            _ => {
                let n = entity.strip_prefix('#')?;
                let (digits, radix) = n.strip_prefix('x').map_or((n, 10), |h| (h, 16));
                if digits.starts_with('+') {
                    return None;
                }
                let code = u32::from_str_radix(digits, radix).ok()?;
                out.push(char::from_u32(code).filter(|&c| xml_char(c))?);
            }
        }
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    Some(out)
}

const MAX_MATH_BYTES: usize = 256 * 1024;
const MAX_MATH_DEPTH: usize = 64;
const MAX_MATH_NODES: usize = 4096;
const MAX_MATH_ATTRS: usize = 32;
const MAX_MATH_ATTR_BYTES: usize = 16 * 1024;
const MAX_MATH_TEXT_BYTES: usize = 32 * 1024;
const MAX_MATH_ITEMS: usize = 8 * MAX_MATH_NODES;

fn parse_tag<'a>(
    body: &'a str,
    stack: &[Xml<'a>],
    math_prefix: Option<&str>,
) -> Option<(Xml<'a>, bool, &'a str)> {
    let name_end = body.find(|c| xml_space(c) || matches!(c, '/' | '>'))?;
    let name = &body[..name_end];
    if !valid_name(name) {
        return None;
    }
    let mut attrs = Vec::new();
    let mut tail = &body[name_end..];
    let (self_closing, rest) = loop {
        let next = tail.trim_start_matches(xml_space);
        if let Some(rest) = next.strip_prefix("/>") {
            break (true, rest);
        }
        if let Some(rest) = next.strip_prefix('>') {
            break (false, rest);
        }
        if next.len() == tail.len() || attrs.len() == MAX_MATH_ATTRS {
            return None;
        }
        let key_end = next.find(|c| xml_space(c) || c == '=')?;
        let key = &next[..key_end];
        if !valid_name(key) || attrs.iter().any(|(k, _)| *k == key) {
            return None;
        }
        let value = next[key_end..]
            .trim_start_matches(xml_space)
            .strip_prefix('=')?
            .trim_start_matches(xml_space);
        let quote = value.chars().next()?;
        if !matches!(quote, '"' | '\'') {
            return None;
        }
        let close = value[1..].find(quote)? + 1;
        let raw = &value[1..close];
        if raw.len() > MAX_MATH_ATTR_BYTES || raw.contains('<') {
            return None;
        }
        attrs.push((key, unescape(raw)?));
        tail = &value[close + 1..];
    };
    let ns = namespace(qualified_name(name).0, &attrs, stack, math_prefix);
    let val = attrs
        .iter()
        .position(|(key, _)| {
            key.split_once(':').is_some_and(|(prefix, local)| {
                local == "val" && namespace(prefix, &attrs, stack, math_prefix) == Namespace::Math
            })
        })
        .or_else(|| attrs.iter().position(|(key, _)| *key == "val"));
    let node = Xml {
        name,
        namespace: ns,
        attrs,
        val,
        ..Xml::default()
    };
    Some((node, self_closing, rest))
}

fn parse_xml(src: &str, infer_math_prefix: bool) -> Option<Xml<'_>> {
    if src.len() > MAX_MATH_BYTES || !src.chars().all(xml_char) {
        return None;
    }
    let mut stack = vec![Xml::default()];
    let mut math_prefix = None;
    let mut nodes: usize = 0;
    let mut rest = src;
    while !rest.is_empty() {
        if let Some(body) = rest.strip_prefix("</") {
            let end = body.find('>')?;
            let node = stack.pop()?;
            if body[..end].trim_end_matches(xml_space) != node.name {
                return None;
            }
            stack.last_mut()?.children.push(node);
            rest = &body[end + 1..];
        } else if let Some(body) = rest.strip_prefix('<') {
            let parent = stack.last()?;
            if nodes == MAX_MATH_NODES
                || stack.len() > MAX_MATH_DEPTH
                || (stack.len() == 1 && !parent.children.is_empty())
                || parent.math_name() == "t"
                || parent.word_text()
            {
                return None;
            }
            nodes += 1;
            if infer_math_prefix && stack.len() == 1 {
                let end = body.find(|c| xml_space(c) || matches!(c, '/' | '>'))?;
                let (prefix, local) = qualified_name(&body[..end]);
                if !prefix.is_empty() && matches!(local, "oMath" | "oMathPara") {
                    math_prefix = Some(prefix);
                }
            }
            let (node, self_closing, remainder) = parse_tag(body, &stack, math_prefix)?;
            if self_closing {
                stack.last_mut()?.children.push(node);
            } else {
                stack.push(node);
            }
            rest = remainder;
        } else {
            let end = rest.find('<').unwrap_or(rest.len());
            let raw = &rest[..end];
            if raw.len() > MAX_MATH_TEXT_BYTES || raw.contains("]]>") {
                return None;
            }
            let node = stack.last_mut()?;
            if node.math_name() == "t" || node.word_text() {
                node.text = unescape(raw)?;
            } else if !raw.chars().all(xml_space) {
                return None;
            }
            rest = &rest[end..];
        }
    }
    let mut root = stack.pop()?;
    if !stack.is_empty() {
        return None;
    }
    root.children
        .pop()
        .filter(|node| node.namespace == Namespace::Math)
}

fn advance(c: char, italic: bool) -> f32 {
    match c {
        '(' | ')' => 0.415,
        '[' | ']' => 0.35,
        '{' | '}' => 0.45,
        '|' => 0.26,
        ',' | ';' | ':' => 0.26,
        '.' => 0.25,
        '⋅' | '·' => 0.245,
        '…' => 0.9,
        '=' | '+' | '−' | '-' | '×' | '÷' | '±' | '<' | '>' | '≤' | '≥' | '≠' | '≈' => {
            0.7475
        }
        '∑' | '∏' => 1.1,
        '∫' => 0.55,
        '√' => 0.6,
        '∞' => 0.9,
        '→' | '←' => 1.0,
        'm' | 'M' if italic => 0.85,
        'w' => 0.72,
        'i' | 'j' | 'l' => 0.33,
        'n' | 'h' | 'u' => 0.6,
        'x' => 0.56,
        'y' => 0.53,
        c if c.is_ascii_lowercase() => 0.52,
        c if c.is_ascii_uppercase() => 0.65,
        c if c.is_ascii_digit() => 0.55,
        c if (c as u32) >= 0x2E80 => 1.0,
        _ => 0.55,
    }
}

fn is_relation(c: char) -> bool {
    matches!(c, '=' | '<' | '>' | '≤' | '≥' | '≠' | '≈' | '→' | '←')
}

fn is_binary(c: char) -> bool {
    matches!(c, '+' | '−' | '-' | '×' | '÷' | '±')
}

fn has_descender(text: &str) -> bool {
    text.chars().any(|c| "()[]{}|,;gjpqy∑∫∏".contains(c))
}

fn first_char(text: &str) -> &str {
    &text[..text.chars().next().map_or(0, char::len_utf8)]
}

struct Layouter {
    base: f32,
    remaining: Cell<usize>,
}

#[derive(Clone, Copy)]
struct Ctx {
    style: Style,
    plain: bool,
    bold: bool,
}

impl Layouter {
    fn size(&self, style: Style) -> f32 {
        self.base * style.factor()
    }

    fn reserve_item(&self) -> Option<()> {
        self.remaining.set(self.remaining.get().checked_sub(1)?);
        Some(())
    }

    fn rule(&self, x: f32, y: f32, w: f32, h: f32) -> Option<Raw> {
        self.reserve_item()?;
        Some(Raw::Rule { x, y, w, h })
    }

    fn glyph(&self, text: &str, size: f32, italic: bool, bold: bool) -> Option<Bx> {
        self.reserve_item()?;
        let w: f32 = text.chars().map(|c| advance(c, italic) * size).sum();
        Some(Bx {
            w,
            a: TEXT_ASCENT * size,
            d: if has_descender(text) {
                TEXT_DESCENT * size
            } else {
                0.05 * size
            },
            simple: true,
            items: vec![Raw::Glyph {
                text: text.to_owned(),
                x: 0.0,
                y: 0.0,
                size,
                italic,
                bold,
            }],
        })
    }

    fn run(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let sty = node.props_attr("rPr", "sty");
        let normal = node.on_off("rPr", "nor");
        let plain = ctx.plain || normal || matches!(sty, Some("p" | "b"));
        let bold = ctx.bold || matches!(sty, Some("b" | "bi"));
        let size = self.size(ctx.style);
        let spaced = matches!(ctx.style, Style::Display | Style::Text);
        let chars = node
            .children
            .iter()
            .filter(|c| c.math_name() == "t")
            .flat_map(|c| c.text.chars());
        let mut parts: Vec<Bx> = Vec::new();
        let mut pending = String::new();
        let mut pending_italic = false;
        let flush = |parts: &mut Vec<Bx>, pending: &mut String, italic: bool| {
            if !pending.is_empty() {
                parts.push(self.glyph(pending, size, italic, bold)?);
                pending.clear();
            }
            Some(())
        };
        for c in chars {
            // The bundled fonts have no glyph for the italic mathematical alphabets.
            let (letter, style) = latex::plain_letter(c);
            let mapped = style.is_none() && letter != c;
            let c = if mapped { letter } else { c };
            let italic = mapped || !plain && (c.is_ascii_alphabetic() || ('α'..='ω').contains(&c));
            let gap = if !spaced {
                0.0
            } else if is_relation(c) {
                0.278
            } else if is_binary(c) {
                0.222
            } else {
                0.0
            };
            if gap > 0.0 {
                flush(&mut parts, &mut pending, pending_italic)?;
                let glyph = self.glyph(c.encode_utf8(&mut [0; 4]), size, false, bold)?;
                parts.push(Bx {
                    w: gap * size,
                    ..Bx::default()
                });
                parts.push(glyph);
                parts.push(Bx {
                    w: gap * size,
                    ..Bx::default()
                });
                continue;
            }
            if italic != pending_italic {
                flush(&mut parts, &mut pending, pending_italic)?;
                pending_italic = italic;
            }
            pending.push(c);
        }
        flush(&mut parts, &mut pending, pending_italic)?;
        let single = parts.len() == 1;
        let mut bx = Bx::hcat(parts);
        bx.simple = single || bx.items.len() <= 1;
        Some(bx)
    }

    fn kids(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let parts = node
            .children
            .iter()
            .filter(|c| !c.skip_layout())
            .map(|c| self.node(c, ctx))
            .collect::<Option<_>>()?;
        Some(Bx::hcat(parts))
    }

    fn arg(&self, node: &Xml<'_>, name: &str, ctx: Ctx) -> Option<Bx> {
        node.child(name)
            .map_or_else(|| Some(Bx::default()), |child| self.kids(child, ctx))
    }

    fn node(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        match node.math_name() {
            "r" => self.run(node, ctx),
            "f" => self.fraction(node, ctx),
            "sSub" | "sSup" | "sSubSup" | "sPre" => self.scripts(node, ctx),
            "d" => self.delimited(node, ctx),
            "rad" => self.radical(node, ctx),
            "nary" => self.nary(node, ctx),
            "func" => self.func(node, ctx),
            "acc" => self.accent(node, ctx),
            "bar" => self.bar(node, ctx),
            "limLow" | "limUpp" => self.limit(node, ctx),
            "m" => self.matrix(node, ctx),
            "eqArr" => self.rows(node, ctx),
            name if name.ends_with("Pr") => Some(Bx::default()),
            _ => self.kids(node, ctx),
        }
    }

    fn fraction(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let inner = Ctx {
            style: ctx.style.fraction(),
            ..ctx
        };
        let frac_type = node.props_attr("fPr", "type");
        if frac_type == Some("lin") {
            let n = self.arg(node, "num", ctx)?;
            let d = self.arg(node, "den", ctx)?;
            let slash = self.glyph("/", size, false, ctx.bold)?;
            return Some(Bx::hcat(vec![n, slash, d]));
        }
        let has_bar = frac_type != Some("noBar");
        let n = self.arg(node, "num", inner)?;
        let d = self.arg(node, "den", inner)?;
        let display = ctx.style == Style::Display;
        let t = if has_bar { RULE * size } else { 0.0 };
        let axis = AXIS * size;
        let gap = if display {
            3.0 * RULE * size
        } else {
            RULE * size
        };
        let mut up = size * if display { 0.70 } else { 0.58 };
        let mut down = size * if display { 0.70 } else { 0.50 };
        up = up.max(axis + t / 2.0 + gap + n.d);
        down = down.max(d.a + gap + t / 2.0 - axis);
        let w = n.w.max(d.w);
        let (nw, dw) = (n.w, d.w);
        let mut out = Bx {
            w,
            a: (up + n.a).max(axis + t / 2.0),
            d: (down + d.d).max(t / 2.0 - axis),
            ..Bx::default()
        };
        if has_bar {
            out.items.push(self.rule(0.0, -axis - t / 2.0, w, t)?);
        }
        out.put(n, (w - nw) / 2.0, -up);
        out.put(d, (w - dw) / 2.0, down);
        Some(out)
    }

    fn scripts(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let script = Ctx {
            style: ctx.style.scripted(),
            ..ctx
        };
        let base = self.arg(node, "e", ctx)?;
        let sub = match node.child("sub") {
            Some(child) => Some(self.kids(child, script)?),
            None => None,
        };
        let sup = match node.child("sup") {
            Some(child) => Some(self.kids(child, script)?),
            None => None,
        };
        let both = sub.is_some() && sup.is_some();
        let mut drop = if base.simple {
            0.2 * size
        } else {
            (0.2 * size).max(base.d + 0.1 * size)
        };
        if both {
            drop = drop.max(0.25 * size);
        }
        let mut raise = if base.simple {
            0.363 * size
        } else {
            (0.363 * size).max(base.a - 0.3 * size)
        };
        if let Some(sup) = &sup {
            raise = raise.max(sup.d + 0.25 * size);
        }
        if let (Some(sub), Some(sup)) = (&sub, &sup) {
            let gap = (raise - sup.d) - (sub.a - drop);
            if gap < 0.15 * size {
                drop += 0.15 * size - gap;
            }
        }
        let space = 0.1 * size;
        let pre = node.math_name() == "sPre";
        let script_w = sub
            .as_ref()
            .map_or(0.0, |b| b.w)
            .max(sup.as_ref().map_or(0.0, |b| b.w))
            + space;
        let mut out = Bx {
            w: base.w + script_w,
            a: base.a,
            d: base.d,
            ..Bx::default()
        };
        let (base_x, script_x) = if pre { (script_w, 0.0) } else { (0.0, base.w) };
        out.put(base, base_x, 0.0);
        if let Some(sub) = sub {
            out.d = out.d.max(drop + sub.d);
            out.a = out.a.max(sub.a - drop);
            out.put(sub, script_x, drop);
        }
        if let Some(sup) = sup {
            out.a = out.a.max(raise + sup.a);
            out.put(sup, script_x, -raise);
        }
        Some(out)
    }

    fn delim_glyph(&self, ch: &str, size: f32, content_half: f32, bold: bool) -> Option<Bx> {
        if ch.is_empty() {
            return Some(Bx::default());
        }
        let scale = (content_half * 2.0 * 0.901 / size).max(1.0);
        let gsize = size * scale;
        let base_up = AXIS * size - DELIMITER_CENTER * gsize;
        let mut bx = self.glyph(ch, gsize, false, bold)?;
        bx.simple = false;
        bx.a = (DELIMITER_CENTER + 0.5) * gsize + base_up;
        bx.d = (0.5 - DELIMITER_CENTER) * gsize - base_up;
        for item in &mut bx.items {
            if let Raw::Glyph { y, .. } = item {
                *y = -base_up;
            }
        }
        Some(bx)
    }

    fn delimited(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let chr = |name, default: &'static str| {
            first_char(node.props_attr("dPr", name).unwrap_or(default))
        };
        let (open, close, sep) = (chr("begChr", "("), chr("endChr", ")"), chr("sepChr", "|"));
        let mut parts = Vec::new();
        let mut first = true;
        let mut content_probe = Vec::new();
        for e in node.children.iter().filter(|c| c.math_name() == "e") {
            if !first {
                content_probe.push(None);
            }
            first = false;
            content_probe.push(Some(self.kids(e, ctx)?));
        }
        let half = content_probe
            .iter()
            .flatten()
            .map(|b| (b.a - AXIS * size).max(b.d + AXIS * size))
            .fold(0.0, f32::max);
        parts.push(self.delim_glyph(open, size, half, ctx.bold)?);
        for item in content_probe {
            parts.push(match item {
                Some(b) => b,
                None => self.delim_glyph(sep, size, half, ctx.bold)?,
            });
        }
        parts.push(self.delim_glyph(close, size, half, ctx.bold)?);
        let mut out = Bx::hcat(parts);
        out.simple = false;
        Some(out)
    }

    fn radical(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let body = self.arg(node, "e", ctx)?;
        let deg = if node.on_off("radPr", "degHide") {
            None
        } else {
            Some(self.arg(
                node,
                "deg",
                Ctx {
                    style: Style::ScriptScript,
                    ..ctx
                },
            )?)
        };
        let t = RULE * size;
        let gap = 0.1 * size;
        let total = body.a + body.d + gap + t;
        let scale = (total / size).max(1.0);
        let sign_w = advance('√', false) * size * scale;
        let deg_w = deg.as_ref().map_or(0.0, |d| d.w);
        let lead = (deg_w - 0.2 * size).max(0.0);
        let mut out = Bx {
            w: lead + sign_w + body.w,
            a: body.a + gap + t,
            d: body.d,
            ..Bx::default()
        };
        let sign_size = size * scale;
        let sign_up = body.a + gap + t - TEXT_ASCENT * sign_size;
        let mut sign = self.glyph("√", sign_size, false, false)?;
        sign.w = sign_w;
        for item in &mut sign.items {
            if let Raw::Glyph { y, .. } = item {
                *y = -sign_up;
            }
        }
        out.put(sign, lead, 0.0);
        out.items
            .push(self.rule(lead + sign_w, -(body.a + gap + t), body.w, t)?);
        out.put(body, lead + sign_w, 0.0);
        if let Some(deg) = deg {
            let raise = 0.55 * total;
            out.a = out.a.max(raise + deg.a);
            out.put(deg, 0.0, -raise);
        }
        Some(out)
    }

    fn nary(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let chr = first_char(node.props_attr("naryPr", "chr").unwrap_or("∫"));
        let display = ctx.style == Style::Display;
        let integral = matches!(chr, "∫" | "∮");
        let under_over = match node.props_attr("naryPr", "limLoc") {
            Some("undOvr") => true,
            Some(_) => false,
            None => !integral,
        } && display;
        let script = Ctx {
            style: ctx.style.scripted(),
            ..ctx
        };
        let sub = if node.on_off("naryPr", "subHide") {
            None
        } else {
            Some(self.arg(node, "sub", script)?)
        };
        let sup = if node.on_off("naryPr", "supHide") {
            None
        } else {
            Some(self.arg(node, "sup", script)?)
        };
        let op_size = size * if display { 1.4 } else { 1.0 };
        let mut op = self.glyph(chr, op_size, false, false)?;
        let op_up = AXIS * size - 0.3 * op_size;
        for item in &mut op.items {
            if let Raw::Glyph { y, .. } = item {
                *y = -op_up;
            }
        }
        op.a = TEXT_ASCENT * op_size + op_up;
        op.d = TEXT_DESCENT * op_size - op_up;
        let gap = 0.1 * size;
        let mut head = Bx::default();
        if under_over {
            let w =
                op.w.max(sub.as_ref().map_or(0.0, |b| b.w))
                    .max(sup.as_ref().map_or(0.0, |b| b.w));
            head.w = w;
            head.a = op.a;
            head.d = op.d;
            let op_w = op.w;
            if let Some(sup) = sup {
                let up = op.a + gap + sup.d;
                head.a = up + sup.a;
                let sw = sup.w;
                head.put(sup, (w - sw) / 2.0, -up);
            }
            if let Some(sub) = sub {
                let down = op.d + gap + sub.a;
                head.d = down + sub.d;
                let sw = sub.w;
                head.put(sub, (w - sw) / 2.0, down);
            }
            head.put(op, (w - op_w) / 2.0, 0.0);
        } else {
            let sw = sub
                .as_ref()
                .map_or(0.0, |b| b.w)
                .max(sup.as_ref().map_or(0.0, |b| b.w));
            head.w = op.w + sw;
            head.a = op.a;
            head.d = op.d;
            let op_w = op.w;
            if let Some(sup) = sup {
                let up = (op.a - 0.3 * size).max(0.363 * size + sup.d);
                head.a = head.a.max(up + sup.a);
                head.put(sup, op_w, -up);
            }
            if let Some(sub) = sub {
                let down = (op.d + 0.1 * size).max(0.25 * size);
                head.d = head.d.max(down + sub.d);
                head.put(sub, op_w, down);
            }
            head.put(op, 0.0, 0.0);
        }
        let body = self.arg(node, "e", ctx)?;
        let gap_w = Bx {
            w: 0.17 * size,
            ..Bx::default()
        };
        Some(Bx::hcat(vec![head, gap_w, body]))
    }

    fn func(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let name = self.arg(node, "fName", Ctx { plain: true, ..ctx })?;
        let space = Bx {
            w: 0.167 * size,
            ..Bx::default()
        };
        let body = self.arg(node, "e", ctx)?;
        Some(Bx::hcat(vec![name, space, body]))
    }

    fn accent(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let body = self.arg(node, "e", ctx)?;
        let mark = match first_char(node.props_attr("accPr", "chr").unwrap_or("\u{302}")) {
            "\u{302}" | "^" => "^",
            "\u{303}" | "~" => "~",
            "\u{307}" => "˙",
            "\u{304}" | "¯" => "¯",
            other => other,
        };
        let mut glyph = self.glyph(mark, size * 0.9, false, false)?;
        let up = body.a - 0.5 * size;
        for item in &mut glyph.items {
            if let Raw::Glyph { y, .. } = item {
                *y = -up;
            }
        }
        let dx = (body.w - glyph.w) / 2.0;
        let mut out = Bx {
            w: body.w,
            a: body.a + 0.3 * size,
            d: body.d,
            ..Bx::default()
        };
        out.put(body, 0.0, 0.0);
        out.put(glyph, dx.max(0.0), 0.0);
        Some(out)
    }

    fn bar(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let body = self.arg(node, "e", ctx)?;
        let top = node.props_attr("barPr", "pos") == Some("top");
        let t = RULE * size;
        let (w, a, d) = (body.w, body.a, body.d);
        let mut out = Bx {
            w,
            a,
            d,
            ..Bx::default()
        };
        if top {
            out.items.push(self.rule(0.0, -(a + 0.1 * size + t), w, t)?);
            out.a = a + 0.1 * size + t;
        } else {
            out.items.push(self.rule(0.0, d + 0.1 * size, w, t)?);
            out.d = d + 0.1 * size + t;
        }
        out.put(body, 0.0, 0.0);
        Some(out)
    }

    fn limit(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let body = self.arg(node, "e", ctx)?;
        let lim = self.arg(
            node,
            "lim",
            Ctx {
                style: ctx.style.scripted(),
                ..ctx
            },
        )?;
        let w = body.w.max(lim.w);
        let (bw, lw) = (body.w, lim.w);
        let gap = 0.1 * size;
        let mut out = Bx {
            w,
            a: body.a,
            d: body.d,
            ..Bx::default()
        };
        if node.math_name() == "limUpp" {
            let up = body.a + gap + lim.d;
            out.a = up + lim.a;
            out.put(lim, (w - lw) / 2.0, -up);
        } else {
            let down = body.d + gap + lim.a;
            out.d = down + lim.d;
            out.put(lim, (w - lw) / 2.0, down);
        }
        out.put(body, (w - bw) / 2.0, 0.0);
        Some(out)
    }

    fn stack(&self, cells: Vec<Vec<Bx>>, size: f32, center: bool) -> Bx {
        let cols = cells.iter().map(Vec::len).max().unwrap_or(0);
        let mut widths = vec![0.0f32; cols];
        let mut heights = Vec::new();
        for row in &cells {
            let mut a = TEXT_ASCENT * size;
            let mut d = TEXT_DESCENT * size;
            for (i, cell) in row.iter().enumerate() {
                widths[i] = widths[i].max(cell.w);
                a = a.max(cell.a);
                d = d.max(cell.d);
            }
            heights.push((a, d));
        }
        let row_gap = 0.25 * size;
        let col_gap = 0.8 * size;
        let total_h: f32 = heights.iter().map(|(a, d)| a + d).sum::<f32>()
            + row_gap * heights.len().saturating_sub(1) as f32;
        let total_w: f32 = widths.iter().sum::<f32>() + col_gap * cols.saturating_sub(1) as f32;
        let top = -(total_h / 2.0 + AXIS * size);
        let mut out = Bx {
            w: total_w,
            a: total_h / 2.0 + AXIS * size,
            d: (total_h / 2.0 - AXIS * size).max(0.0),
            ..Bx::default()
        };
        let mut y = top;
        for (row, (a, d)) in cells.into_iter().zip(heights) {
            let baseline = y + a;
            let mut x = 0.0;
            for (i, cell) in row.into_iter().enumerate() {
                let off = if center {
                    (widths[i] - cell.w) / 2.0
                } else {
                    0.0
                };
                out.put(cell, x + off, baseline);
                x += widths[i] + col_gap;
            }
            y += a + d + row_gap;
        }
        out
    }

    fn matrix(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let cells = node
            .children
            .iter()
            .filter(|r| r.math_name() == "mr")
            .map(|row| {
                row.children
                    .iter()
                    .filter(|e| e.math_name() == "e")
                    .map(|e| self.kids(e, ctx))
                    .collect::<Option<_>>()
            })
            .collect::<Option<_>>()?;
        Some(self.stack(cells, size, true))
    }

    fn rows(&self, node: &Xml<'_>, ctx: Ctx) -> Option<Bx> {
        let size = self.size(ctx.style);
        let cells = node
            .children
            .iter()
            .filter(|e| e.math_name() == "e")
            .map(|e| Some(vec![self.kids(e, ctx)?]))
            .collect::<Option<_>>()?;
        Some(self.stack(cells, size, false))
    }
}

const MAX_MATH_FONT_PT: f32 = 1638.0;

/// Lays out an `m:oMath`/`m:oMathPara` fragment at `font_pt`; `display`
/// selects TeX display style, otherwise text style.
pub fn layout_omml(omml: &str, font_pt: f32, display: bool) -> Option<MathLayout> {
    if !font_pt.is_finite() || font_pt <= 0.0 || font_pt > MAX_MATH_FONT_PT {
        return None;
    }
    let root = parse_xml(omml, false)?;
    let layouter = Layouter {
        base: font_pt,
        remaining: Cell::new(MAX_MATH_ITEMS),
    };
    let ctx = Ctx {
        style: if display { Style::Display } else { Style::Text },
        plain: false,
        bold: false,
    };
    let mut bx = layouter.node(&root, ctx)?;
    let floor_a = TEXT_ASCENT * font_pt;
    bx.a = bx.a.max(floor_a);
    let k = PX_PER_PT;
    let width = bx.w * k;
    let ascent = bx.a * k;
    let depth = bx.d * k;
    if !width.is_finite() || !ascent.is_finite() || !depth.is_finite() {
        return None;
    }
    let mut items = Vec::with_capacity(bx.items.len());
    for item in bx.items {
        let converted = match item {
            Raw::Glyph {
                text,
                x,
                y,
                size,
                italic,
                bold,
            } => {
                let w = text.chars().map(|c| advance(c, italic) * size).sum::<f32>() * k;
                let (x, y, size) = (x * k, y * k, size * k);
                if !x.is_finite() || !y.is_finite() || !size.is_finite() || !w.is_finite() {
                    return None;
                }
                MathItem::Glyph {
                    width: w,
                    text,
                    x,
                    y,
                    size,
                    italic,
                    bold,
                }
            }
            Raw::Rule { x, y, w, h } => {
                let (x, y, w, h) = (x * k, y * k, w * k, h * k);
                if !x.is_finite() || !y.is_finite() || !w.is_finite() || !h.is_finite() {
                    return None;
                }
                MathItem::Rule { x, y, w, h }
            }
        };
        items.push(converted);
    }
    Some(MathLayout {
        width,
        ascent,
        depth,
        items,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    const NS: &str = r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;

    fn glyphs(layout: &MathLayout) -> Vec<(&str, f32, f32, f32)> {
        layout
            .items
            .iter()
            .filter_map(|i| match i {
                MathItem::Glyph {
                    text, x, y, size, ..
                } => Some((text.as_str(), *x, *y / PX_PER_PT, *size / PX_PER_PT)),
                _ => None,
            })
            .collect()
    }

    fn run(text: &str) -> String {
        format!("<m:r><m:t>{text}</m:t></m:r>")
    }

    #[test]
    fn rejects_over_budget_omml() {
        let attrs = (0..=MAX_MATH_ATTRS)
            .map(|i| format!(r#" a{i}="x""#))
            .collect::<String>();
        for xml in [
            format!("{}<m:oMath/>", " ".repeat(MAX_MATH_BYTES)),
            format!("<m:oMath{attrs}/>"),
            format!(
                "<m:oMath>{}</m:oMath>",
                run(&"x".repeat(MAX_MATH_TEXT_BYTES + 1))
            ),
            format!("<m:oMath>{}</m:oMath>", run(&"x".repeat(1_000_000))),
            format!(
                r#"<m:oMath><m:sepChr m:val="{}"/></m:oMath>"#,
                "x".repeat(100_000)
            ),
            format!("<m:oMath>{}</m:oMath>", "<m:e/>".repeat(MAX_MATH_NODES)),
        ] {
            assert!(layout_omml(&xml, 12.0, false).is_none());
        }

        let operators = run(&"+".repeat(MAX_MATH_ITEMS - 1));
        let exact = format!("<m:oMath>{operators}<m:f/></m:oMath>");
        assert_eq!(
            layout_omml(&exact, 12.0, false).unwrap().items.len(),
            MAX_MATH_ITEMS
        );
        let over = format!("<m:oMath>{operators}<m:f/><m:f/></m:oMath>");
        assert!(layout_omml(&over, 12.0, false).is_none());
    }

    #[test]
    fn character_properties_use_first_unicode_scalar() {
        let entries = format!("<m:e>{}</m:e>", run("a")).repeat(3);
        let xml = format!(
            r#"<m:oMath><m:d><m:dPr><m:begChr m:val="⟨extra"/><m:endChr m:val="⟩extra"/><m:sepChr m:val="·{}"/></m:dPr>{entries}</m:d><m:acc><m:accPr><m:chr m:val="&#x302;extra"/></m:accPr><m:e>{}</m:e></m:acc><m:nary><m:naryPr><m:chr m:val="∑extra"/></m:naryPr></m:nary></m:oMath>"#,
            "x".repeat(MAX_MATH_ATTR_BYTES - '·'.len_utf8()),
            run("b")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        let text: Vec<_> = glyphs(&layout).into_iter().map(|g| g.0).collect();
        assert_eq!(text, ["⟨", "a", "·", "a", "·", "a", "⟩", "b", "^", "∑"]);
    }

    #[test]
    fn checks_tag_structure_and_quoted_attributes() {
        for xml in [
            " ",
            "<m:oMath><m:r></w:r></m:oMath>",
            "<m:oMath><m:r></m:e></m:oMath>",
            "<m:oMath><m:r><m:t><![CDATA[x]]></m:t></m:r></m:oMath>",
            "<m:oMath><!DOCTYPE m:oMath></m:oMath>",
            "<m:oMath><?math x?></m:oMath>",
            "<m:oMath><!--x--></m:oMath>",
            "<m:oMath>stray</m:oMath>",
            "stray<m:oMath/>",
            "<m:oMath/>stray",
            "<m:oMath/><m:oMath/>",
            "<m:oMath broken/>",
            r#"<m:oMath a="1"a="2"/>"#,
        ] {
            assert!(layout_omml(xml, 12.0, false).is_none(), "{xml}");
        }
        for depth in [MAX_MATH_DEPTH - 1, MAX_MATH_DEPTH] {
            let xml = format!("{}<m:e/>{}", "<m:e>".repeat(depth), "</m:e>".repeat(depth));
            assert_eq!(
                layout_omml(&xml, 12.0, false).is_some(),
                depth < MAX_MATH_DEPTH
            );
        }
        let xml = r#"<m:oMath><m:d><m:dPr><m:begChr m:val='>x'/></m:dPr><m:e><m:r><m:t>z</m:t></m:r></m:e></m:d></m:oMath>"#;
        assert_eq!(glyphs(&layout_omml(xml, 12.0, false).unwrap())[0].0, ">");
    }

    #[test]
    fn italic_mathematical_letters_are_drawn_as_italic_plain_letters() {
        for (text, drawn) in [("𝑥ℎ𝑁", "xhN"), ("𝜋𝛩", "πΘ")] {
            for properties in ["", r#"<m:rPr><m:sty m:val="p"/></m:rPr>"#] {
                let xml = format!("<m:oMath><m:r>{properties}<m:t>{text}</m:t></m:r></m:oMath>");
                let layout = layout_omml(&xml, 12.0, false).unwrap();
                assert!(
                    matches!(&layout.items[..], [MathItem::Glyph { text, italic: true, .. }] if text == drawn),
                    "{:?}",
                    glyphs(&layout)
                );
            }
        }
    }

    #[test]
    fn accepts_only_xml_entities_and_character_references() {
        let xml = format!(
            "<m:oMath>{}</m:oMath>",
            run("&amp;&lt;&gt;&quot;&apos;&#65;&#x1F600;")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        let text: String = glyphs(&layout).into_iter().map(|g| g.0).collect();
        assert_eq!(text, "&<>\"'A😀");
        for entity in ["&nbsp;", "&amp", "&#;", "&#xD800;", "&#0;", "&#x+41;"] {
            let xml = format!("<m:oMath>{}</m:oMath>", run(entity));
            assert!(layout_omml(&xml, 12.0, false).is_none(), "{entity}");
        }
        assert!(layout_omml(r#"<m:oMath a="&nbsp;"/>"#, 12.0, false).is_none());
    }

    #[test]
    fn skips_deleted_moved_alternate_and_non_math_content() {
        let xml = format!(
            r#"<m:oMath {NS} xmlns:word="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:del>{hidden}<w:r><w:delText>gone</w:delText></w:r></w:del>
                <word:moveFrom>{hidden}</word:moveFrom>
                <mc:AlternateContent><mc:Choice Requires="w">{hidden}</mc:Choice><mc:Fallback>{hidden}</mc:Fallback></mc:AlternateContent>
                <w:f/>
                <m:f xmlns:m="urn:foreign"/>
                <w:r><w:t>word</w:t><m:t>foreign run</m:t></w:r>
                <w:rPr>{hidden}</w:rPr>
                <m:rPr>{hidden}</m:rPr>
                <m:r><w:rPr><m:nor/></w:rPr><w:t>foreign text</w:t><m:t>x</m:t></m:r>
                <w:ins>{inserted}</w:ins>
            </m:oMath>"#,
            hidden = run("hidden"),
            inserted = run("y")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        assert_eq!(layout.items.len(), 2);
        assert!(
            matches!(&layout.items[0], MathItem::Glyph { text, italic: true, .. } if text == "x")
        );
        assert!(matches!(&layout.items[1], MathItem::Glyph { text, .. } if text == "y"));
    }

    #[test]
    fn uses_geometry_defaults_for_bars_flags_and_empty_rows() {
        let bar = |props: &str| format!("<m:bar>{props}<m:e>{}</m:e></m:bar>", run("x"));
        let bottom = bar(r#"<m:barPr><m:pos m:val="bot"/></m:barPr>"#);
        let bottom = layout_omml(&bottom, 12.0, false).unwrap();
        assert!(matches!(bottom.items[0], MathItem::Rule { y, .. } if y > 0.0));
        for unset in ["", "<m:barPr/>"] {
            assert_eq!(bottom, layout_omml(&bar(unset), 12.0, false).unwrap());
        }
        let top = bar(r#"<m:barPr><m:pos m:val="top"/></m:barPr>"#);
        let top = layout_omml(&top, 12.0, false).unwrap();
        assert!(matches!(top.items[0], MathItem::Rule { y, h, .. } if y + h < 0.0));

        for (attr, enabled) in [
            ("", true),
            (r#" m:val="false""#, false),
            (r#" m:val="0""#, false),
            (r#" m:val="off""#, false),
        ] {
            let xml = format!(
                "<m:oMath><m:rad><m:radPr><m:degHide{attr}/></m:radPr><m:deg>{}</m:deg><m:e>{}</m:e></m:rad><m:nary><m:naryPr><m:subHide{attr}/><m:supHide{attr}/></m:naryPr><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:nary><m:r><m:rPr><m:nor{attr}/></m:rPr><m:t>z</m:t></m:r></m:oMath>",
                run("3"),
                run("x"),
                run("i"),
                run("n"),
                run("a")
            );
            let layout = layout_omml(&xml, 12.0, false).unwrap();
            let g = glyphs(&layout);
            for text in ["3", "i", "n"] {
                assert_eq!(g.iter().any(|item| item.0 == text), !enabled, "{attr}");
            }
            assert!(matches!(
                layout.items.last(),
                Some(MathItem::Glyph { text, italic, .. }) if text == "z" && *italic != enabled
            ));
        }
        for xml in ["<m:m/>", "<m:eqArr/>"] {
            assert_eq!(layout_omml(xml, 12.0, false).unwrap().depth, 0.0);
        }
    }

    #[test]
    fn fraction_stacks_at_script_size() {
        let xml = format!(
            "<m:oMath {NS}><m:f><m:num>{}</m:num><m:den>{}</m:den></m:f></m:oMath>",
            run("a"),
            run("b")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        let g = glyphs(&layout);
        assert_eq!(g.len(), 2);
        assert!((g[0].3 - 8.4).abs() < 0.01);
        assert!((g[0].2 + 6.96).abs() < 0.01, "num baseline {}", g[0].2);
        assert!((g[1].2 - 6.0).abs() < 0.01, "den baseline {}", g[1].2);
        assert!(
            layout
                .items
                .iter()
                .any(|i| matches!(i, MathItem::Rule { .. }))
        );
        assert!(layout.ascent / PX_PER_PT > 12.0 * 0.8);
        assert!(layout.depth / PX_PER_PT > 6.0);
    }

    #[test]
    fn subscript_drops_and_shrinks() {
        let xml = format!(
            "<m:oMath {NS}><m:sSub><m:e>{}</m:e><m:sub>{}</m:sub></m:sSub></m:oMath>",
            run("x"),
            run("1")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        let g = glyphs(&layout);
        assert!((g[1].2 - 2.4).abs() < 0.01);
        assert!((g[1].3 - 8.4).abs() < 0.01);
        assert!(g[1].1 > 0.0);
    }

    #[test]
    fn superscript_rises() {
        let xml = format!(
            "<m:oMath {NS}><m:sSup><m:e>{}</m:e><m:sup>{}</m:sup></m:sSup></m:oMath>",
            run("x"),
            run("2")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        assert!(glyphs(&layout)[1].2 < -4.0);
    }

    #[test]
    fn sub_in_fraction_uses_script_script_size() {
        let sub = format!(
            "<m:sSub><m:e>{}</m:e><m:sub>{}</m:sub></m:sSub>",
            run("x"),
            run("1")
        );
        let xml = format!(
            "<m:oMath {NS}><m:f><m:num>{sub}</m:num><m:den>{}</m:den></m:f></m:oMath>",
            run("y")
        );
        let layout = layout_omml(&xml, 12.0, false).unwrap();
        assert!((glyphs(&layout)[1].3 - 6.96).abs() < 0.01);
    }

    #[test]
    fn delimiters_stretch_around_tall_content() {
        let frac = format!(
            "<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>",
            run("a"),
            run("b")
        );
        let tall = format!("<m:oMath {NS}><m:d><m:e>{frac}</m:e></m:d></m:oMath>");
        let flat = format!("<m:oMath {NS}><m:d><m:e>{}</m:e></m:d></m:oMath>", run("a"));
        let tall = layout_omml(&tall, 12.0, false).unwrap();
        let flat = layout_omml(&flat, 12.0, false).unwrap();
        assert!((glyphs(&flat)[0].3 - 12.0).abs() < 0.01);
        assert!(
            (glyphs(&flat)[0].2 + 0.72).abs() < 0.01,
            "bracket baseline {}",
            glyphs(&flat)[0].2
        );
        assert!(glyphs(&tall)[0].3 > 14.0);
        assert!(tall.ascent > flat.ascent);
    }

    #[test]
    fn display_nary_stacks_limits() {
        let xml = format!(
            "<m:oMathPara {NS}><m:oMath><m:nary><m:naryPr><m:chr m:val=\"∑\"/></m:naryPr><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:nary></m:oMath></m:oMathPara>",
            run("i"),
            run("n"),
            run("a")
        );
        let layout = layout_omml(&xml, 12.0, true).unwrap();
        let g = glyphs(&layout);
        let sup = g.iter().find(|g| g.0 == "n").unwrap();
        let sub = g.iter().find(|g| g.0 == "i").unwrap();
        assert!(sup.2 < 0.0 && sub.2 > 0.0);
    }

    #[test]
    fn unknown_markup_still_lays_out_children() {
        let xml = format!("<m:oMath {NS}><m:weird>{}</m:weird></m:oMath>", run("z"));
        assert_eq!(glyphs(&layout_omml(&xml, 12.0, false).unwrap()).len(), 1);
    }

    #[test]
    fn deeply_nested_omml_returns_none_without_stack_overflow() {
        let mut xml = format!("<m:oMath {NS}>");
        for _ in 0..200 {
            xml.push_str("<m:f><m:num>");
        }
        xml.push_str(&run("x"));
        for _ in 0..200 {
            xml.push_str("</m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f>");
        }
        xml.push_str("</m:oMath>");
        assert!(layout_omml(&xml, 12.0, false).is_none());
    }

    #[test]
    fn malformed_non_ascii_attribute_quote_returns_none_without_panicking() {
        let xml = format!(
            "<m:oMath {NS}><m:f><m:fPr><m:type m:val=中文/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f></m:oMath>",
            run("a"),
            run("b")
        );
        assert!(layout_omml(&xml, 12.0, false).is_none());
    }

    #[test]
    fn non_positive_or_non_finite_font_size_returns_none() {
        let xml = format!("<m:oMath {NS}>{}</m:oMath>", run("x"));
        for size in [0.0, -12.0, f32::NAN, f32::INFINITY] {
            assert!(layout_omml(&xml, size, false).is_none());
        }
    }

    #[test]
    fn radical_and_matrix_lay_out_rules_and_cells() {
        let rad = format!(
            "<m:oMath {NS}><m:rad><m:deg>{}</m:deg><m:e>{}</m:e></m:rad></m:oMath>",
            run("3"),
            run("x")
        );
        let rad_layout = layout_omml(&rad, 12.0, false).unwrap();
        assert!(
            rad_layout
                .items
                .iter()
                .any(|item| matches!(item, MathItem::Rule { .. }))
        );
        assert!(glyphs(&rad_layout).iter().any(|g| g.0 == "3"));
        assert!(glyphs(&rad_layout).iter().any(|g| g.0 == "x"));

        let mat = format!(
            "<m:oMath {NS}><m:m><m:mr><m:e>{}</m:e><m:e>{}</m:e></m:mr><m:mr><m:e>{}</m:e><m:e>{}</m:e></m:mr></m:m></m:oMath>",
            run("a"),
            run("b"),
            run("c"),
            run("d")
        );
        let mat_layout = layout_omml(&mat, 12.0, true).unwrap();
        let g = glyphs(&mat_layout);
        assert_eq!(g.len(), 4);
        assert!(g[0].1 < g[1].1);
        assert!(g[0].2 < g[2].2);
        let bottom_baseline = g[2].2 * PX_PER_PT;
        assert!(
            bottom_baseline <= mat_layout.depth + 0.01,
            "bottom row baseline {bottom_baseline} exceeds depth {}",
            mat_layout.depth
        );
    }

    #[test]
    fn oversized_font_size_returns_none() {
        let xml = format!("<m:oMath {NS}>{}</m:oMath>", run("MMMMMMMMMMMMMMMM"));
        for size in [1639.0_f32, 1e38_f32] {
            assert!(layout_omml(&xml, size, false).is_none());
        }
    }

    #[test]
    fn barless_and_linear_fractions_honor_fraction_type() {
        let no_bar = format!(
            "<m:oMath {NS}><m:f><m:fPr><m:type m:val=\"noBar\"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f></m:oMath>",
            run("n"),
            run("k")
        );
        let layout = layout_omml(&no_bar, 12.0, false).unwrap();
        assert!(
            !layout
                .items
                .iter()
                .any(|item| matches!(item, MathItem::Rule { .. }))
        );
        assert_eq!(glyphs(&layout).len(), 2);

        let linear = format!(
            "<m:oMath {NS}><m:f><m:fPr><m:type m:val=\"lin\"/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f></m:oMath>",
            run("a"),
            run("b")
        );
        let lin_layout = layout_omml(&linear, 12.0, false).unwrap();
        assert!(
            !lin_layout
                .items
                .iter()
                .any(|item| matches!(item, MathItem::Rule { .. }))
        );
        assert!(glyphs(&lin_layout).iter().any(|g| g.0 == "/"));
    }

    #[test]
    fn stretched_delimiter_and_radical_reserve_full_painted_width() {
        let frac = format!(
            "<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>",
            run("a"),
            run("b")
        );
        let delim = format!("<m:oMath {NS}><m:d><m:e>{frac}</m:e></m:d></m:oMath>");
        let layout = layout_omml(&delim, 12.0, false).unwrap();
        let (open_x, open_w) = match &layout.items[0] {
            MathItem::Glyph { x, width, .. } => (*x, *width),
            other => panic!("expected opening delimiter glyph, got {other:?}"),
        };
        let inner_x = layout
            .items
            .iter()
            .find_map(|item| match item {
                MathItem::Glyph { text, x, .. } if text == "a" => Some(*x),
                _ => None,
            })
            .unwrap();
        assert!(
            inner_x + 0.01 >= open_x + open_w,
            "inner x {inner_x} overlaps opening delimiter end {}",
            open_x + open_w
        );
    }
}
