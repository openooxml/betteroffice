use super::{Namespace, Xml, first_char, parse_xml, qualified_name};

/// An equation as a revision view shows it; both are empty when the view shows nothing of it.
#[doc(hidden)]
pub struct Equation {
    /// `None` when LaTeX cannot say what the view shows.
    pub latex: Option<String>,
    /// The letters in reading order, without their structure.
    pub text: String,
}

/// `None` when the equation cannot be read.
#[doc(hidden)]
pub fn omml_to_latex(omml: &str, original: bool) -> Option<Equation> {
    let root = parse_xml(omml, true)?;
    let context = Context {
        original,
        aligned: false,
        top: true,
    };
    let mut text = String::new();
    context.letters(&root, &mut text);
    if context.holds_word_content(&root) {
        return Some(Equation { latex: None, text });
    }
    let source = context.node(&root).text;
    let lines: Vec<_> = source
        .split('\n')
        .map(str::trim)
        .filter(|line| !line.is_empty())
        .map(str::to_owned)
        .collect();
    let latex = match lines.as_slice() {
        [] if context.hides(&root) || blank(&root) => Some(String::new()),
        [] => None,
        [line] => Some(inert(line)),
        lines => Some(inert(&environment("gathered", lines).text)),
    };
    Some(Equation { latex, text })
}

/// The delimiter of an equation readable as LaTeX. A reader takes a lone `$` inside `$...$` as its
/// end even when escaped, so an equation that holds one gets the wide delimiter.
#[doc(hidden)]
pub fn math_delimiter(source: &str, display: bool) -> Option<&'static str> {
    let wide = display || source.contains('$');
    let refused = [
        "\\href",
        "\\url",
        "\\html",
        "\\csname",
        "\\includegraphics",
        "\\mmlToken",
        "\\style",
        "\\class",
        "\\cssId",
    ];
    if refused.iter().any(|command| source.contains(command)) {
        return None;
    }
    let (mut escaped, mut depth) = (false, 0i32);
    let mut chars = source.chars().peekable();
    while let Some(ch) = chars.next() {
        let tag = ch == '<'
            && chars
                .peek()
                .is_some_and(|next| next.is_ascii_alphabetic() || matches!(next, '/' | '!' | '?'));
        if tag || matches!(ch, '\r' | '\n' | '\u{2028}' | '\u{2029}' | '`' | '|') {
            return None;
        }
        if !escaped {
            match ch {
                '$' | '%' | '#' => return None,
                '{' => depth += 1,
                '}' if depth == 0 => return None,
                '}' => depth -= 1,
                _ => {}
            }
        }
        escaped = ch == '\\' && !escaped;
    }
    let bare = source.trim() == source && !source.contains("](");
    let whole = !source.is_empty() && bare && !escaped && depth == 0;
    whole.then_some(if wide { "$$" } else { "$" })
}

/// Whether an equation and the text beside it would run together.
#[doc(hidden)]
pub fn math_neighbours(left: &str, right: &str) -> bool {
    let slashes = |text: &str| {
        let count = text.bytes().rev().take_while(|&b| b == b'\\').count();
        !count.is_multiple_of(2)
    };
    if right.starts_with('$') {
        return left.ends_with(|c: char| c.is_alphanumeric() || c == '$')
            || left.ends_with("&#36;")
            || slashes(left);
    }
    left.strip_suffix('$').is_some_and(|left| !slashes(left))
        && (right.starts_with(char::is_alphanumeric)
            || right.starts_with(r"\$")
            || right.starts_with("&#36;"))
}

fn blank(node: &Xml<'_>) -> bool {
    node.text.trim().is_empty() && node.children.iter().all(blank)
}

/// `source` without what a reader without mathematics takes for a link or a tag.
fn inert(source: &str) -> String {
    let mut out = String::with_capacity(source.len());
    for c in source.replace("](", "]{}(").chars() {
        if out.ends_with('<') && opens_tag(c) {
            out.push(' ');
        }
        out.push(c);
    }
    out
}

/// Whether `<` and `c` begin an HTML tag, comment or declaration.
fn opens_tag(c: char) -> bool {
    c.is_ascii_alphabetic() || matches!(c, '/' | '!' | '?')
}

/// Signs that a reader may take only outside `\text`.
fn math_only(c: char) -> bool {
    matches!(c,
        '‼' | '\u{2100}'..='\u{214f}' | '\u{2190}'..='\u{23ff}' | '\u{27c0}'..='\u{27ff}'
        | '\u{2900}'..='\u{2aff}')
        && !matches!(c, '℃' | '℉' | '№' | '℠' | '™')
}

fn plain_text(text: &str) -> Part {
    let chars: Vec<_> = text.chars().collect();
    let mut out = String::new();
    let mut pieces = 0;
    for piece in chars.chunk_by(|a, b| math_only(*a) == math_only(*b)) {
        if math_only(piece[0]) {
            piece.iter().for_each(|&c| symbol(&mut out, c, false));
            pieces += piece.len();
            continue;
        }
        pieces += 1;
        out.push_str(r"\text{");
        for &ch in piece {
            match ch {
                '#' | '%' | '&' | '$' | '_' | '{' | '}' => {
                    out.push('\\');
                    out.push(ch);
                }
                '\\' => out.push_str(r"\textbackslash{}"),
                '^' => out.push_str(r"\textasciicircum{}"),
                '~' => out.push_str(r"\textasciitilde{}"),
                '`' => out.push('‘'),
                '<' => out.push_str(r"\textless{}"),
                '>' => out.push_str(r"\textgreater{}"),
                '|' => out.push_str(r"\textbar{}"),
                c if c.is_control() || matches!(c, '\u{2028}' | '\u{2029}') => out.push(' '),
                _ => out.push(ch),
            }
        }
        out.push('}');
    }
    Part {
        text: out,
        atom: pieces < 2,
        wide: chars.iter().filter(|&&c| !invisible(c)).count() > 1,
        ..Part::default()
    }
}

#[derive(Default)]
struct Part {
    text: String,
    atom: bool,
    tall: bool,
    /// Ends in an operand, which would take a script meant for the whole.
    open: bool,
    /// Shows more than one character, which an accent has to span.
    wide: bool,
}

impl Part {
    fn atom(text: String, tall: bool) -> Self {
        Self {
            text,
            atom: true,
            tall,
            ..Self::default()
        }
    }

    fn grouped(self) -> String {
        if self.atom || self.text.is_empty() {
            self.text
        } else {
            format!("{{{}}}", self.text)
        }
    }

    fn trimmed(mut self) -> Self {
        if self.text.starts_with(' ') || self.text.ends_with(' ') {
            self.text = self.text.trim_matches(' ').to_owned();
        }
        self
    }
}

/// Rows of an environment; a leading `[` would read as its optional argument.
fn environment(name: &str, rows: &[String]) -> Part {
    let mut body = String::new();
    for (index, row) in rows.iter().enumerate() {
        if index != 0 {
            body.push_str(r"\\ ");
        }
        if row.starts_with('[') {
            body.push_str("{}");
        }
        body.push_str(row);
    }
    Part::atom(format!(r"\begin{{{name}}}{body}\end{{{name}}}"), true)
}

/// Stands for a `#` of an equation array's own row until `set_number`; no XML text can hold it.
const NUMBER: &str = "\u{ffff}";

/// A row of the equation array `node`. Word hides the last `#` of a numbered one and sets the
/// number behind it at the margin; `gap` stands there, and every other `#` is `sign`.
fn set_number(node: &Xml<'_>, row: &str, gap: &str, sign: &str) -> String {
    let numbered = node.on_off("eqArrPr", "maxDist");
    let row = match row.rsplit_once(NUMBER).filter(|_| numbered) {
        Some((line, number)) => format!("{line}{gap}{number}"),
        None => row.to_owned(),
    };
    row.replace(NUMBER, sign)
}

/// Whether `text` is a word: letters, digits or a styled group of them.
fn word_end(text: &str) -> bool {
    if text.ends_with(char::is_alphanumeric) {
        return trailing_command(text).is_none_or(greek_name);
    }
    text.ends_with('}')
        && !text.ends_with(r"\}")
        && text.rfind('{').is_some_and(|open| {
            trailing_command(&text[..open])
                .is_some_and(|name| name == r"\text" || STYLES.contains(&name))
        })
}

fn word_start(text: &str) -> bool {
    text.starts_with(char::is_alphanumeric)
        || text.starts_with(r"\text{")
        || STYLES.iter().any(|style| text.starts_with(style))
        || GREEK.iter().any(|&(_, name)| text.starts_with(name))
}

/// Whether `text` ends in a script, which takes no second one.
fn ends_in_script(text: &str) -> bool {
    let bytes = text.as_bytes();
    let escaped = |index: usize| {
        let slashes = bytes[..index].iter().rev().take_while(|&&b| b == b'\\');
        slashes.count() % 2 == 1
    };
    let mut depth = 0usize;
    for index in (0..bytes.len()).rev() {
        match bytes[index] {
            b'}' if !escaped(index) => depth += 1,
            b'{' if !escaped(index) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return index > 0
                        && matches!(bytes[index - 1], b'_' | b'^')
                        && !escaped(index - 1);
                }
            }
            _ => {}
        }
        if depth == 0 {
            return false;
        }
    }
    false
}

/// The alignment marks of a row outside the environments inside it.
fn alignments(row: &str) -> usize {
    let (mut count, mut depth, mut rest) = (0, 0usize, row);
    while let Some(at) = rest.find(['\\', '&']) {
        rest = &rest[at..];
        if rest.starts_with(r"\begin{") {
            depth += 1;
        } else if rest.starts_with(r"\end{") {
            depth = depth.saturating_sub(1);
        } else if depth == 0 && rest.starts_with('&') {
            count += 1;
        }
        let mut chars = rest.chars();
        if chars.next() == Some('\\') {
            chars.next();
        }
        rest = chars.as_str();
    }
    count
}

/// Marks written on one letter; more would copy the letter once for each.
const MAX_MARKS: usize = 8;

fn combining(c: char) -> bool {
    matches!(c, '\u{300}'..='\u{36f}' | '\u{20d0}'..='\u{20ff}')
}

/// `base` under an accent; a combining mark with no command leaves the base alone.
fn accented(mark: &str, base: &Part) -> String {
    let text = &base.text;
    let wide = base.wide || !base.atom;
    let name = match mark {
        "\u{302}" if wide => "widehat",
        "\u{302}" => "hat",
        "\u{303}" if wide => "widetilde",
        "\u{303}" => "tilde",
        "\u{304}" if !wide => "bar",
        "\u{304}" | "\u{305}" => "overline",
        "\u{306}" => "breve",
        "\u{307}" => "dot",
        "\u{308}" => "ddot",
        "\u{20db}" => "dddot",
        "\u{30c}" => "check",
        "\u{301}" => "acute",
        "\u{300}" => "grave",
        "\u{30a}" => "mathring",
        "\u{332}" => "underline",
        "\u{20d7}" if wide => "overrightarrow",
        "\u{20d7}" => "vec",
        "\u{20d6}" => "overleftarrow",
        "\u{20e1}" => "overleftrightarrow",
        "\u{20d0}" => r"overset{\leftharpoonup}",
        "\u{20d1}" => r"overset{\rightharpoonup}",
        "\u{337}" | "\u{338}"
            if text.chars().count() == 1 && !text.starts_with(char::is_alphanumeric)
                || trailing_command(text) == Some(text.as_str()) =>
        {
            return format!(r"\not{text}");
        }
        "\u{337}" | "\u{338}" => "not",
        "\u{33f}" => return format!(r"\overline{{\overline{{{text}}}}}"),
        "\u{333}" => return format!(r"\underline{{\underline{{{text}}}}}"),
        _ if mark.starts_with(combining) => return format!("{{{text}}}"),
        _ => return stacked(true, &character(mark), text).text,
    };
    format!(r"\{name}{{{text}}}")
}

fn number(text: &str) -> bool {
    let digits = |s: &str| !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit());
    text.split_once('.')
        .map_or_else(|| digits(text), |(a, b)| digits(a) && digits(b))
}

fn trailing_command(text: &str) -> Option<&str> {
    let length = text
        .bytes()
        .rev()
        .take("overrightarrow".len() + 1)
        .take_while(u8::is_ascii_alphabetic)
        .count();
    let start = text.len() - length;
    if length != 0 && text[..start].ends_with('\\') {
        Some(&text[start - 1..])
    } else {
        None
    }
}

fn append(out: &mut String, text: &str) {
    if text.is_empty() {
        return;
    }
    if out.is_empty() {
        out.push_str(text);
        return;
    }
    let spaced = text.starts_with(' ') || out.ends_with(' ');
    let text = text.trim_start_matches(' ');
    if text.is_empty() {
        if !out.ends_with(' ') {
            out.push(' ');
        }
        return;
    }
    if out.as_str() == " " || out.ends_with(r"\ ") {
        out.push_str(text);
        return;
    }
    if out.ends_with(' ') {
        out.pop();
    }
    if text.starts_with('\'') && out.ends_with('}') {
        out.push_str("{}");
    }
    let command = trailing_command(out);
    if spaced && word_start(text) && (word_end(out) || out.ends_with([')', ']'])) {
        out.push_str(r"\ ");
    } else if command.is_some()
        && (text.starts_with(char::is_alphabetic)
            || (matches!(command, Some(r"\le" | r"\ge"))
                && text.starts_with(|c: char| c.is_ascii_digit())))
    {
        out.push(' ');
    }
    out.push_str(text);
}

fn sequence(parts: impl Iterator<Item = Part>) -> Part {
    let mut result = Part::default();
    let mut count = 0;
    for part in parts {
        if !part.text.trim().is_empty() {
            count += 1;
            result.atom = count == 1 && part.atom;
            result.open = count == 1 && part.open;
            result.wide = count > 1 || part.wide;
        }
        result.tall |= part.tall;
        append(&mut result.text, &part.text);
    }
    if count > 1 && number(result.text.trim()) {
        result.atom = true;
    }
    result
}

/// A letter or digit of Unicode's mathematical alphabets in its plain form, and its style there.
/// One that LaTeX has no such style for stays as it is.
pub(super) fn plain_letter(c: char) -> (char, Option<&'static str>) {
    const BOLD: Option<&str> = Some(r"\mathbf");
    const SCRIPT: Option<&str> = Some(r"\mathcal");
    const FRAKTUR: Option<&str> = Some(r"\mathfrak");
    const DOUBLE: Option<&str> = Some(r"\mathbb");
    const SANS: Option<&str> = Some(r"\mathsf");
    const MONO: Option<&str> = Some(r"\mathtt");
    const LATIN: [Option<&str>; 13] = [
        BOLD, None, BOLD, SCRIPT, SCRIPT, FRAKTUR, DOUBLE, FRAKTUR, SANS, SANS, SANS, SANS, MONO,
    ];
    const DIGITS: [Option<&str>; 5] = [BOLD, DOUBLE, SANS, SANS, MONO];
    let place = |first: char, size: u32| {
        let at = c as u32 - first as u32;
        ((at / size) as usize, at % size)
    };
    let nth = |first: char, at: u32| char::from_u32(first as u32 + at).unwrap_or(c);
    let (plain, style) = match c {
        'ℎ' => ('h', None),
        'ℬ' => ('B', SCRIPT),
        'ℰ' => ('E', SCRIPT),
        'ℱ' => ('F', SCRIPT),
        'ℋ' => ('H', SCRIPT),
        'ℐ' => ('I', SCRIPT),
        'ℒ' => ('L', SCRIPT),
        'ℳ' => ('M', SCRIPT),
        'ℛ' => ('R', SCRIPT),
        'ℭ' => ('C', FRAKTUR),
        'ℌ' => ('H', FRAKTUR),
        'ℑ' => ('I', FRAKTUR),
        'ℜ' => ('R', FRAKTUR),
        'ℨ' => ('Z', FRAKTUR),
        'ℍ' => ('H', DOUBLE),
        'ℙ' => ('P', DOUBLE),
        '𝐀'..='𝚣' => match place('𝐀', 52) {
            (alphabet, at @ 0..26) => (nth('A', at), LATIN[alphabet]),
            (alphabet, at) => (nth('a', at - 26), LATIN[alphabet]),
        },
        '𝚨'..='𝟉' => {
            let (alphabet, at) = place('𝚨', 58);
            let plain = match at {
                17 => 'Θ',
                25 => '∇',
                51 => '∂',
                0..=24 => nth('Α', at),
                26..=50 => nth('α', at - 26),
                _ => ['ϵ', 'ϑ', 'ϰ', 'ϕ', 'ϱ', 'ϖ'][at as usize - 52],
            };
            (plain, if alphabet == 1 { None } else { BOLD })
        }
        '𝟎'..='𝟿' => {
            let (alphabet, at) = place('𝟎', 10);
            (nth('0', at), DIGITS[alphabet])
        }
        _ => (c, None),
    };
    if matches!(style, SCRIPT | DOUBLE) && !plain.is_ascii_uppercase() {
        return (c, None);
    }
    (plain, style)
}

const GREEK: &[(char, &str)] = &[
    ('α', r"\alpha"),
    ('β', r"\beta"),
    ('γ', r"\gamma"),
    ('δ', r"\delta"),
    ('ε', r"\varepsilon"),
    ('ζ', r"\zeta"),
    ('η', r"\eta"),
    ('θ', r"\theta"),
    ('ι', r"\iota"),
    ('κ', r"\kappa"),
    ('λ', r"\lambda"),
    ('μ', r"\mu"),
    ('ν', r"\nu"),
    ('ξ', r"\xi"),
    ('π', r"\pi"),
    ('ρ', r"\rho"),
    ('σ', r"\sigma"),
    ('τ', r"\tau"),
    ('υ', r"\upsilon"),
    ('φ', r"\varphi"),
    ('χ', r"\chi"),
    ('ψ', r"\psi"),
    ('ω', r"\omega"),
    ('ς', r"\varsigma"),
    ('ϵ', r"\epsilon"),
    ('ϕ', r"\phi"),
    ('ϑ', r"\vartheta"),
    ('ϖ', r"\varpi"),
    ('ϱ', r"\varrho"),
    ('Γ', r"\Gamma"),
    ('Δ', r"\Delta"),
    ('Θ', r"\Theta"),
    ('Λ', r"\Lambda"),
    ('Ξ', r"\Xi"),
    ('Π', r"\Pi"),
    ('Σ', r"\Sigma"),
    ('Υ', r"\Upsilon"),
    ('Φ', r"\Phi"),
    ('Ψ', r"\Psi"),
    ('Ω', r"\Omega"),
];

const STYLES: [&str; 8] = [
    r"\boldsymbol",
    r"\mathbb",
    r"\mathcal",
    r"\mathfrak",
    r"\mathsf",
    r"\mathtt",
    r"\mathrm",
    r"\mathbf",
];

fn greek_name(name: &str) -> bool {
    GREEK.iter().any(|&(_, command)| command == name)
}

fn large_operator(c: char) -> Option<&'static str> {
    Some(match c {
        '∑' => r"\sum",
        '∏' => r"\prod",
        '∐' => r"\coprod",
        '∫' => r"\int",
        '∬' => r"\iint",
        '∭' => r"\iiint",
        '∮' => r"\oint",
        '⋃' => r"\bigcup",
        '⋂' => r"\bigcap",
        '⋁' => r"\bigvee",
        '⋀' => r"\bigwedge",
        '⨁' => r"\bigoplus",
        '⨂' => r"\bigotimes",
        '⨀' => r"\bigodot",
        '⨄' => r"\biguplus",
        _ => return None,
    })
}

fn symbol(out: &mut String, c: char, aligned: bool) {
    let token = match c {
        '±' => r"\pm",
        '∓' => r"\mp",
        '×' => r"\times",
        '÷' => r"\div",
        '⋅' | '·' => r"\cdot",
        '≤' => r"\le",
        '≥' => r"\ge",
        '≠' => r"\ne",
        '≈' => r"\approx",
        '≡' => r"\equiv",
        '∞' => r"\infty",
        '∂' => r"\partial",
        '∇' => r"\nabla",
        '→' => r"\to",
        '←' => r"\leftarrow",
        '↔' => r"\leftrightarrow",
        '⇒' => r"\Rightarrow",
        '⇐' => r"\Leftarrow",
        '⇔' => r"\Leftrightarrow",
        '↦' => r"\mapsto",
        '∈' => r"\in",
        '∉' => r"\notin",
        '⊂' => r"\subset",
        '⊆' => r"\subseteq",
        '⊃' => r"\supset",
        '⊇' => r"\supseteq",
        '∪' => r"\cup",
        '∩' => r"\cap",
        '∅' => r"\emptyset",
        '∀' => r"\forall",
        '∃' => r"\exists",
        '¬' => r"\neg",
        '∧' => r"\land",
        '∨' => r"\lor",
        '…' => r"\ldots",
        '⋯' => r"\cdots",
        '′' | '\'' => "'",
        '″' => "''",
        '‴' => "'''",
        '−' => "-",
        '*' => r"\ast",
        '|' => r"\mid",
        '∼' | '~' => r"\sim",
        '∝' => r"\propto",
        '⊥' => r"\perp",
        '∥' => r"\parallel",
        '⊕' => r"\oplus",
        '⊗' => r"\otimes",
        '∘' => r"\circ",
        '∠' => r"\angle",
        'ℝ' => r"\mathbb{R}",
        'ℕ' => r"\mathbb{N}",
        'ℤ' => r"\mathbb{Z}",
        'ℚ' => r"\mathbb{Q}",
        'ℂ' => r"\mathbb{C}",
        '&' if aligned => "&",
        '#' if aligned => NUMBER,
        '&' => r"\&",
        '#' => r"\#",
        '%' => r"\%",
        '$' => r"\$",
        // `\_` alone is also how Markdown escapes the sign in text between two dollar signs.
        '_' => r"\text{\_}",
        '{' => r"\{",
        '}' => r"\}",
        '\\' => r"\backslash",
        '^' => r"\hat{}",
        '`' => r"\grave{}",
        c if invisible(c) => return,
        c if c.is_whitespace() => " ",
        _ => {
            if let Some(op) = large_operator(c) {
                append(out, op);
            } else if let Some(&(_, name)) = GREEK.iter().find(|&&(letter, _)| letter == c) {
                append(out, name);
            } else {
                append(out, c.encode_utf8(&mut [0; 4]));
            }
            return;
        }
    };
    append(out, token);
}

fn invisible(c: char) -> bool {
    matches!(c, '\u{ad}' | '\u{200b}'..='\u{200f}' | '\u{2060}'..='\u{2064}' | '\u{feff}')
}

fn math_text(text: &str, style: Option<&str>, aligned: bool) -> Part {
    let mut out = String::new();
    let mut count = 0;
    let mut shown = 0;
    let mut open = None;
    let mut chars = text.chars().map(plain_letter).peekable();
    let mut after_letter = false;
    while let Some((c, own)) = chars.next() {
        let command = own.or(style).filter(|&style| match style {
            r"\mathrm" => c.is_alphabetic(),
            r"\mathbb" | r"\mathcal" => c.is_ascii_uppercase(),
            _ => c.is_alphanumeric(),
        });
        let command = match command {
            Some(r"\mathbf") if matches!(c, '\u{370}'..='\u{3ff}') => Some(r"\boldsymbol"),
            command => command,
        };
        if open.is_some() && open != command {
            out.push('}');
        }
        if c.is_whitespace() {
            while chars.peek().is_some_and(|(c, _)| c.is_whitespace()) {
                chars.next();
            }
            if after_letter && chars.peek().is_some_and(|(c, _)| c.is_alphanumeric()) {
                out.push_str(r"\ ");
            } else if out.is_empty() || chars.peek().is_none() {
                out.push(' ');
            }
            open = None;
            continue;
        }
        shown += usize::from(!invisible(c));
        if command.is_none() || open != command {
            count += 1;
        }
        if let Some(command) = command.filter(|_| open != command) {
            append(&mut out, command);
            out.push('{');
        }
        let mut letter = Part {
            atom: true,
            ..Part::default()
        };
        if combining(c) || chars.peek().is_some_and(|&(next, _)| combining(next)) {
            if combining(c) {
                letter.text = accented(c.encode_utf8(&mut [0; 4]), &letter);
            } else {
                symbol(&mut letter.text, c, aligned);
            }
            let mut marks = 0;
            while let Some((mark, _)) = chars.next_if(|&(next, _)| combining(next)) {
                marks += 1;
                if marks <= MAX_MARKS {
                    letter.text = accented(mark.encode_utf8(&mut [0; 4]), &letter);
                }
            }
            append(&mut out, &letter.text);
        } else {
            symbol(&mut out, c, aligned);
        }
        open = command;
        after_letter = c.is_alphanumeric() || matches!(c, ')' | ']');
    }
    if open.is_some() {
        out.push('}');
    }
    Part {
        atom: count == 1 || number(out.trim()),
        wide: shown > 1,
        text: out,
        ..Part::default()
    }
}

#[derive(Clone, Copy)]
struct Context {
    original: bool,
    aligned: bool,
    top: bool,
}

impl Context {
    fn children(self, node: &Xml<'_>) -> Part {
        sequence(node.children.iter().map(|child| self.node(child)))
    }

    fn arg(self, node: &Xml<'_>, name: &str) -> Part {
        node.child(name)
            .map(|child| self.children(child).trimmed())
            .unwrap_or_default()
    }

    /// Whether the view leaves out the revision `node` holds.
    fn leaves_out(self, node: &Xml<'_>) -> bool {
        node.namespace == Namespace::Word
            && match qualified_name(node.name).1 {
                "del" | "moveFrom" => !self.original,
                "ins" | "moveTo" => self.original,
                _ => false,
            }
    }

    /// Whether the view leaves out `node` itself: a run holds the mark, a structure keeps it in
    /// its control properties.
    fn removed(self, node: &Xml<'_>) -> bool {
        let marked = |n: &Xml<'_>| n.children.iter().any(|child| self.leaves_out(child));
        if node.math_name() == "r" {
            return marked(node);
        }
        node.children
            .iter()
            .filter(|child| child.math_name().ends_with("Pr"))
            .filter_map(|props| props.child("ctrlPr"))
            .any(|props| marked(props) || props.children.iter().any(marked))
    }

    fn hides(self, node: &Xml<'_>) -> bool {
        self.leaves_out(node)
            || self.removed(node)
            || node.children.iter().any(|child| self.hides(child))
    }

    /// Whether the view shows text or an object of Word's own kind, which has no source here.
    fn holds_word_content(self, node: &Xml<'_>) -> bool {
        let local = qualified_name(node.name).1;
        if self.leaves_out(node)
            || node.math_name() == "r" && self.removed(node)
            || node.namespace == Namespace::Compatibility && local == "Choice"
        {
            return false;
        }
        let hidden = self.hidden(node);
        node.namespace == Namespace::Word
            && matches!(
                local,
                "t" | "delText" | "noBreakHyphen" | "sym" | "drawing" | "pict" | "object"
            )
            || node
                .children
                .iter()
                .filter(|child| !hidden.contains(&Some(child.math_name())))
                .any(|child| self.holds_word_content(child))
    }

    /// The parts of `node` that Word keeps but does not show.
    fn hidden(self, node: &Xml<'_>) -> [Option<&'static str>; 2] {
        let hides = |props, flag, part| node.on_off(props, flag).then_some(part);
        match node.math_name() {
            _ if self.removed(node) => [None; 2],
            "nary" => [
                hides("naryPr", "subHide", "sub"),
                hides("naryPr", "supHide", "sup"),
            ],
            "rad" => [hides("radPr", "degHide", "deg"), None],
            "phant" => [phantom(node).then_some("e"), None],
            _ => [None; 2],
        }
    }

    fn letters(self, node: &Xml<'_>, out: &mut String) {
        let local = qualified_name(node.name).1;
        if local.ends_with("Pr")
            || self.leaves_out(node)
            || node.math_name() == "r" && self.removed(node)
            || node.namespace == Namespace::Compatibility && local == "Choice"
        {
            return;
        }
        if node.math_name() == "t" && self.aligned {
            out.push_str(&node.text.replace('&', "").replace('#', NUMBER));
        } else if node.math_name() == "t" || matches!(local, "t" | "delText") {
            out.push_str(&node.text);
        } else if local == "noBreakHyphen" {
            out.push('\u{2011}');
        }
        let name = match node.math_name() {
            _ if self.removed(node) => "",
            name => name,
        };
        let inner = Self {
            aligned: name == "eqArr" || self.aligned && matches!(name, "" | "oMath" | "r" | "e"),
            ..self
        };
        let hidden = self.hidden(node);
        for child in &node.children {
            if hidden.contains(&Some(child.math_name())) {
                continue;
            }
            let start = out.len();
            inner.letters(child, out);
            if name == "eqArr" {
                let row = set_number(node, &out[start..], " ", "#");
                out.truncate(start);
                out.push_str(&row);
            }
        }
    }

    /// The line break or alignment mark that `node` sets before itself.
    fn lead(self, node: &Xml<'_>) -> &'static str {
        let set = |flag| node.on_off("rPr", flag) || node.on_off("boxPr", flag);
        if self.top && set("brk") {
            "\n"
        } else if self.aligned && set("aln") {
            "&"
        } else {
            ""
        }
    }

    fn node(self, node: &Xml<'_>) -> Part {
        let local = qualified_name(node.name).1;
        if local.ends_with("Pr") || node.word_text() {
            return Part::default();
        }
        if self.leaves_out(node) {
            return Part::default();
        }
        if node.namespace == Namespace::Compatibility && local == "AlternateContent" {
            return node
                .children
                .iter()
                .find(|c| {
                    c.namespace == Namespace::Compatibility
                        && qualified_name(c.name).1 == "Fallback"
                })
                .map(|fallback| self.children(fallback))
                .unwrap_or_default();
        }
        if self.removed(node) {
            return if node.math_name() == "r" {
                Part::default()
            } else {
                self.children(node)
            };
        }
        let inner = Self {
            top: false,
            aligned: false,
            ..self
        };
        let mut part = match node.math_name() {
            "oMathPara" => {
                let mut out = Part::default();
                for child in &node.children {
                    let line = self.node(child);
                    if !line.text.is_empty() {
                        if !out.text.is_empty() {
                            out.text.push(if self.top { '\n' } else { ' ' });
                        }
                        out.text.push_str(&line.text);
                    }
                }
                out
            }
            "r" => self.run(node),
            "t" => math_text(&node.text, None, self.aligned),
            "f" => inner.fraction(node, false),
            "rad" => inner.radical(node),
            "sSup" | "sSub" | "sSubSup" | "sPre" => inner.scripts(node),
            "nary" => inner.nary(node),
            "d" => inner.delimiter(node),
            "m" => inner.matrix(node, "matrix"),
            "eqArr" => environment("aligned", &inner.aligned_rows(node)),
            "limLow" | "limUpp" => inner.limit(node),
            "func" => inner.function(node),
            "acc" | "bar" | "groupChr" | "borderBox" | "box" | "phant" => inner.decorate(node),
            _ => self.children(node),
        };
        if !part.text.is_empty() {
            part.text.insert_str(0, self.lead(node));
        }
        part
    }

    fn run(self, node: &Xml<'_>) -> Part {
        let normal = node.on_off("rPr", "nor");
        let style = match node.props_attr("rPr", "scr") {
            Some("double-struck") => Some(r"\mathbb"),
            Some("script") => Some(r"\mathcal"),
            Some("fraktur") => Some(r"\mathfrak"),
            Some("sans-serif") => Some(r"\mathsf"),
            Some("monospace") => Some(r"\mathtt"),
            _ => match node.props_attr("rPr", "sty") {
                Some("p") => Some(r"\mathrm"),
                Some("b" | "bi") => Some(r"\mathbf"),
                _ => None,
            },
        };
        sequence(node.children.iter().map(|child| {
            if child.math_name() == "t" {
                if normal && self.aligned && child.text.contains(['&', '#']) {
                    let mut out = String::new();
                    for cell in child.text.split_inclusive(['&', '#']) {
                        let words = cell.trim_end_matches(['&', '#']);
                        out.push_str(&plain_text(words).text);
                        out.push_str(&cell[words.len()..].replace('#', NUMBER));
                    }
                    Part::atom(out, false)
                } else if normal && !child.text.is_empty() {
                    plain_text(&child.text)
                } else {
                    math_text(&child.text, style, self.aligned)
                }
            } else if qualified_name(child.name).1 == "br" {
                Part::atom(if self.top { "\n" } else { " " }.to_owned(), false)
            } else {
                self.node(child)
            }
        }))
    }

    fn fraction(self, node: &Xml<'_>, binomial: bool) -> Part {
        let a = self.arg(node, "num");
        let b = self.arg(node, "den");
        match node.props_attr("fPr", "type") {
            Some("lin") => Part {
                tall: a.tall || b.tall,
                text: format!("{}/{}", a.grouped(), b.grouped()),
                ..Part::default()
            },
            Some("noBar") if !binomial => {
                let mut text = format!(r"{{{}\atop", a.text);
                append(&mut text, &b.text);
                text.push('}');
                Part::atom(text, true)
            }
            _ => {
                let name = if binomial { "binom" } else { "frac" };
                Part::atom(format!(r"\{name}{{{}}}{{{}}}", a.text, b.text), true)
            }
        }
    }

    fn radical(self, node: &Xml<'_>) -> Part {
        let base = self.arg(node, "e");
        let degree = if node.on_off("radPr", "degHide") {
            String::new()
        } else {
            self.arg(node, "deg").text
        };
        let index = if degree.is_empty() {
            String::new()
        } else if degree.contains(']') || (degree.starts_with('{') && degree.ends_with('}')) {
            // KaTeX takes off the first and last brace of `[{a}^{b}]` as if they were a pair.
            format!("[{{{degree}}}]")
        } else {
            format!("[{degree}]")
        };
        Part::atom(format!(r"\sqrt{index}{{{}}}", base.text), true)
    }

    fn indices(self, node: &Xml<'_>, text: &mut String) {
        for (name, hide, marker) in [("sub", "subHide", '_'), ("sup", "supHide", '^')] {
            if !node.on_off("naryPr", hide) {
                let index = self.arg(node, name);
                if !index.text.is_empty() {
                    text.push(marker);
                    text.push('{');
                    if index.text.trim_matches('\'').is_empty() {
                        text.push_str(&r"\prime".repeat(index.text.len()));
                    } else {
                        text.push_str(&index.text);
                    }
                    text.push('}');
                }
            }
        }
    }

    fn scripts(self, node: &Xml<'_>) -> Part {
        let mut base = self.arg(node, "e");
        let mut indices = String::new();
        self.indices(node, &mut indices);
        if indices.is_empty() {
            return base;
        }
        // On the brace itself a script would be its label.
        let label = |brace: &str| base.text.starts_with(brace);
        base.atom &= !label(r"\overbrace{") && !label(r"\underbrace{");
        let (tall, open) = (base.tall, base.open);
        if node.math_name() == "sPre" {
            let mut text = format!("{{}}{indices}");
            append(&mut text, &base.grouped());
            Part {
                open,
                ..Part::atom(text, tall)
            }
        } else {
            let text = if base.text.is_empty()
                || base.open
                || base.text.ends_with('\'')
                || ends_in_script(&base.text)
            {
                format!("{{{}}}", base.text)
            } else {
                known_operator(&base.text).unwrap_or_else(|| base.grouped())
            };
            Part::atom(text + &indices, tall)
        }
    }

    fn nary(self, node: &Xml<'_>) -> Part {
        let chr = node.props_attr("naryPr", "chr").unwrap_or("∫");
        let mut text = match chr.chars().next() {
            None => String::new(),
            Some(c) => match large_operator(c) {
                Some(command) => command.to_owned(),
                None => format!(r"\mathop{{{}}}", character(chr)),
            },
        };
        self.indices(node, &mut text);
        let operand = self.arg(node, "e");
        if text.is_empty() {
            return operand;
        }
        if text.starts_with(['_', '^']) {
            text.insert_str(0, "{}");
        }
        let open = !operand.text.is_empty();
        append(&mut text, &operand.grouped());
        Part {
            open,
            ..Part::atom(text, true)
        }
    }

    fn matrix(self, node: &Xml<'_>, name: &str) -> Part {
        let mut rows = Vec::new();
        for row in node.children.iter().filter(|c| c.math_name() == "mr") {
            let cells: Vec<_> = row
                .children
                .iter()
                .filter(|cell| cell.math_name() == "e")
                .map(|cell| self.children(cell).trimmed().text)
                .collect();
            rows.push(cells.join(" & "));
        }
        environment(name, &rows)
    }

    fn aligned_rows(self, node: &Xml<'_>) -> Vec<String> {
        let inner = Self {
            aligned: true,
            ..self
        };
        node.children
            .iter()
            .filter(|child| child.math_name() == "e")
            .map(|row| inner.children(row).trimmed().text)
            .map(|row| set_number(node, &row, r"\qquad ", r"\#"))
            .collect()
    }

    fn delimiter(self, node: &Xml<'_>) -> Part {
        let left = first_char(node.props_attr("dPr", "begChr").unwrap_or("("));
        let right = first_char(node.props_attr("dPr", "endChr").unwrap_or(")"));
        if let Some(only) = sole_child(node, "e").filter(|only| !self.removed(only)) {
            match (only.math_name(), left, right) {
                ("f", "(", ")") if only.props_attr("fPr", "type") == Some("noBar") => {
                    return self.fraction(only, true);
                }
                ("m", "(", ")") => return self.matrix(only, "pmatrix"),
                ("m", "[", "]") => return self.matrix(only, "bmatrix"),
                ("m", "{", "}") => return self.matrix(only, "Bmatrix"),
                ("m", "|", "|") => return self.matrix(only, "vmatrix"),
                ("m", "‖", "‖") => return self.matrix(only, "Vmatrix"),
                ("eqArr", "{", "") => {
                    let rows = self.aligned_rows(only);
                    if rows.iter().all(|row| alignments(row) < 2) {
                        return environment("cases", &rows);
                    }
                    let mut text = fence(left, true, true);
                    append(&mut text, &environment("aligned", &rows).text);
                    append(&mut text, &fence(right, false, true));
                    return Part::atom(text, true);
                }
                _ => {}
            }
        }
        let separator = match node.props_attr("dPr", "sepChr") {
            Some(" ") => r"\ ".to_owned(),
            sign => character(sign.unwrap_or("|")),
        };
        let mut content = String::new();
        let mut tall = false;
        for (i, arg) in node
            .children
            .iter()
            .filter(|c| c.math_name() == "e")
            .enumerate()
        {
            let part = self.children(arg).trimmed();
            if i != 0 {
                append(&mut content, &separator);
            }
            append(&mut content, &part.text);
            tall |= part.tall;
        }
        let stretch = tall || left.is_empty() || right.is_empty();
        let mut text = fence(left, true, stretch);
        append(&mut text, &content);
        append(&mut text, &fence(right, false, stretch));
        Part::atom(text, tall)
    }

    fn decorate(self, node: &Xml<'_>) -> Part {
        let base = self.arg(node, "e");
        let (tall, open) = (base.tall, base.open);
        let name = match node.math_name() {
            "box" => {
                return Part {
                    open,
                    ..Part::atom(base.grouped(), tall)
                };
            }
            "borderBox" => {
                let on = |name| node.on_off("borderBoxPr", name);
                let up = ["strikeBLTR", "strikeH", "strikeV"].into_iter().any(on);
                let down = on("strikeTLBR");
                let struck = match (up, down) {
                    (true, true) => format!(r"\xcancel{{{}}}", base.text),
                    (true, false) => format!(r"\cancel{{{}}}", base.text),
                    (false, true) => format!(r"\bcancel{{{}}}", base.text),
                    _ => base.grouped(),
                };
                let sides = ["hideTop", "hideBot", "hideLeft", "hideRight"];
                return if sides.into_iter().all(on) {
                    Part {
                        open: open && !up && !down,
                        ..Part::atom(struck, tall)
                    }
                } else {
                    Part::atom(format!(r"\boxed{{{struck}}}"), tall)
                };
            }
            "phant" => {
                if !phantom(node) {
                    return base;
                }
                "phantom"
            }
            "bar" if node.props_attr("barPr", "pos") == Some("top") => "overline",
            "bar" => "underline",
            "groupChr" => {
                let mark = node.props_attr("groupChrPr", "chr").unwrap_or("⏟");
                match first_char(mark) {
                    "⏟" => "underbrace",
                    "⏞" => "overbrace",
                    _ => {
                        let top = node.props_attr("groupChrPr", "pos") == Some("top");
                        return stacked(top, &character(mark), &base.text);
                    }
                }
            }
            _ => {
                let mark = node.props_attr("accPr", "chr").unwrap_or("\u{302}");
                return Part {
                    wide: base.wide || !base.atom,
                    ..Part::atom(accented(first_char(mark), &base), tall)
                };
            }
        };
        Part::atom(
            format!(r"\{name}{{{}}}", base.text),
            base.tall || name.ends_with("brace"),
        )
    }

    fn limit(self, node: &Xml<'_>) -> Part {
        let upper = node.math_name() == "limUpp";
        let base = self.arg(node, "e");
        let limit = self.arg(node, "lim").text;
        if limit.is_empty() {
            return base;
        }
        let named = operator_name(&base.text);
        let brace = |name| {
            base.atom && !base.open && base.text.starts_with(name) && !ends_in_script(&base.text)
        };
        let scripted = if upper {
            brace(r"\overbrace{")
        } else {
            let bare = base.text.strip_prefix('\\');
            matches!(
                named.as_deref(),
                Some(r"\lim" | r"\max" | r"\min" | r"\sup" | r"\inf" | r"\det" | r"\gcd" | r"\Pr")
            ) || brace(r"\underbrace{")
                || sole_child(node, "e")
                    .is_some_and(|c| c.math_name() == "nary" && !self.removed(c))
                    && bare.is_some_and(|name| name.bytes().all(|b| b.is_ascii_alphabetic()))
        };
        let text = named.unwrap_or(base.text);
        if scripted {
            let marker = if upper { '^' } else { '_' };
            Part::atom(format!("{text}{marker}{{{limit}}}"), true)
        } else {
            stacked(upper, &limit, &text)
        }
    }

    fn function(self, node: &Xml<'_>) -> Part {
        let name = self.arg(node, "fName");
        let argument = self.arg(node, "e");
        let tall = name.tall || argument.tall;
        let plain = name.text.len() > 1 && name.text.bytes().all(|b| b.is_ascii_alphabetic());
        let mut text = match operator_name(&name.text) {
            Some(name) => name,
            None if plain => format!(r"\operatorname{{{}}}", name.text),
            None => name.text,
        };
        let open = !argument.text.is_empty();
        append(&mut text, &argument.grouped());
        Part {
            open,
            ..Part::atom(text, tall)
        }
    }
}

fn phantom(node: &Xml<'_>) -> bool {
    let show = node.props_attr("phantPr", "show");
    matches!(show, Some("0" | "false" | "off"))
}

fn upright(text: &str) -> Option<&str> {
    text.strip_prefix(r"\mathrm{")?.strip_suffix('}')
}

fn known_operator(text: &str) -> Option<String> {
    let name = upright(text).unwrap_or(text);
    match name {
        "sin" | "cos" | "tan" | "cot" | "sec" | "csc" | "arcsin" | "arccos" | "arctan" | "sinh"
        | "cosh" | "tanh" | "ln" | "log" | "lg" | "exp" | "lim" | "max" | "min" | "sup" | "inf"
        | "det" | "dim" | "ker" | "deg" | "gcd" | "arg" | "Pr" => Some(format!(r"\{name}")),
        _ => None,
    }
}

fn operator_name(text: &str) -> Option<String> {
    known_operator(text).or_else(|| {
        let words = text.replace(r"}\ \mathrm{", r"\ ");
        upright(&words)
            .filter(|name| {
                name.split(r"\ ")
                    .all(|word| word.chars().all(char::is_alphabetic))
            })
            .map(|name| format!(r"\operatorname{{{name}}}"))
    })
}

fn stacked(upper: bool, mark: &str, base: &str) -> Part {
    let name = if upper { "overset" } else { "underset" };
    Part::atom(format!(r"\{name}{{{mark}}}{{{base}}}"), true)
}

fn sole_child<'a, 'xml>(node: &'a Xml<'xml>, name: &str) -> Option<&'a Xml<'xml>> {
    let mut args = node.children.iter().filter(|c| c.math_name() == name);
    let arg = args.next()?;
    if args.next().is_some() {
        return None;
    }
    let [only] = arg.children.as_slice() else {
        return None;
    };
    Some(only)
}

fn character(value: &str) -> String {
    math_text(first_char(value), None, false).trimmed().text
}

fn fence(value: &str, left: bool, stretch: bool) -> String {
    let token = match value {
        "" => ".",
        "(" | ")" | "[" | "]" => value,
        "{" => r"\{",
        "}" => r"\}",
        "|" if left => r"\lvert",
        "|" => r"\rvert",
        "‖" if left => r"\lVert",
        "‖" => r"\rVert",
        "⌊" => r"\lfloor",
        "⌋" => r"\rfloor",
        "⌈" => r"\lceil",
        "⌉" => r"\rceil",
        "⟨" | "〈" | "\u{2329}" => r"\langle",
        "⟩" | "〉" | "\u{232a}" => r"\rangle",
        _ if !stretch => return character(value),
        _ if left => return format!(r"{}\left.", character(value)),
        _ => return format!(r"\right.{}", character(value)),
    };
    if stretch {
        let side = if left { "left" } else { "right" };
        format!(r"\{side}{token}")
    } else {
        token.to_owned()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::math::{MAX_MATH_DEPTH, layout_omml};

    fn omml_to_latex(omml: &str, original: bool) -> Option<String> {
        super::omml_to_latex(omml, original)?.latex
    }

    fn convert(content: &str) -> String {
        omml_to_latex(&format!("<m:oMath>{content}</m:oMath>"), false).unwrap()
    }

    #[test]
    fn only_latex_infers_a_missing_root_prefix_binding() {
        let xml = r#"<q:oMath><q:r><a:rPr/><q:rPr><q:sty q:val="b"/></q:rPr><q:t>x</q:t></q:r></q:oMath>"#;
        assert_eq!(omml_to_latex(xml, false).unwrap(), r"\mathbf{x}");
        assert!(layout_omml(xml, 12.0, false).is_none());
        let foreign = xml.replace("<q:oMath>", r#"<q:oMath xmlns:q="urn:other">"#);
        assert!(omml_to_latex(&foreign, false).is_none());
        assert!(omml_to_latex("<q:e><q:r><q:t>x</q:t></q:r></q:e>", false).is_none());
    }

    #[test]
    fn alternate_content_and_moves_follow_the_view() {
        let xml = "<m:oMath>
            <mc:AlternateContent>
                <mc:Choice><m:r><m:t>choice</m:t></m:r></mc:Choice>
                <mc:Fallback><m:r><m:t>x</m:t></m:r></mc:Fallback>
            </mc:AlternateContent>
            <w:moveFrom><m:r><m:t>1</m:t></m:r></w:moveFrom>
            <w:moveTo><m:r><m:t>2</m:t></m:r></w:moveTo>
        </m:oMath>";
        assert_eq!(omml_to_latex(xml, false).unwrap(), "x2");
        assert_eq!(omml_to_latex(xml, true).unwrap(), "x1");
        let text = |original| super::super::omml_to_latex(xml, original).unwrap().text;
        assert_eq!(
            (text(false), text(true)),
            ("x2".to_owned(), "x1".to_owned())
        );
    }

    #[test]
    fn only_a_readable_equation_has_a_source() {
        for xml in ["<m:oMath/>", "<m:oMath><m:r/></m:oMath>"] {
            assert_eq!(omml_to_latex(xml, false).unwrap(), "");
        }
        assert!(omml_to_latex("<m:oMath>", false).is_none());
        for word in [
            "<w:t>if </w:t>",
            "<w:sym w:font='Symbol' w:char='F061'/>",
            "<w:noBreakHyphen/>",
            "<w:drawing/>",
        ] {
            let xml = format!("<m:oMath><m:r>{word}</m:r><m:r><m:t>x</m:t></m:r></m:oMath>");
            assert!(omml_to_latex(&xml, false).is_none());
            let xml = xml.replacen("<m:r>", "<m:r><w:del w:id='1'/>", 1);
            assert_eq!(omml_to_latex(&xml, false).unwrap(), "x");
            let hidden = format!(
                "<m:oMath><m:rad><m:radPr><m:degHide/></m:radPr><m:deg><m:r>{word}</m:r></m:deg><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:oMath>"
            );
            assert_eq!(omml_to_latex(&hidden, false).unwrap(), r"\sqrt{x}");
        }
        let deleted = "<m:oMath><m:r><w:t>p=</w:t></m:r><w:del><m:r><m:t>5</m:t></m:r><w:r><w:delText>6</w:delText></w:r></w:del><m:r><m:t>7</m:t></m:r></m:oMath>";
        for (original, text) in [(false, "p=7"), (true, "p=567")] {
            let equation = super::super::omml_to_latex(deleted, original).unwrap();
            assert_eq!((equation.latex, equation.text.as_str()), (None, text));
        }
        let nested = |n| {
            format!(
                "{}<m:r><m:t>x</m:t></m:r>{}",
                "<m:e>".repeat(n),
                "</m:e>".repeat(n)
            )
        };
        assert_eq!(
            omml_to_latex(&nested(MAX_MATH_DEPTH - 2), false).unwrap(),
            "x"
        );
        assert!(omml_to_latex(&nested(MAX_MATH_DEPTH - 1), false).is_none());
    }

    #[test]
    fn spaces_commands_and_numbers_survive_run_boundaries() {
        assert_eq!(
            convert("<m:r><m:t> α</m:t></m:r><m:r><m:t>x  y  +  2 </m:t></m:r>"),
            r"\alpha x\ y+2"
        );
        assert_eq!(
            convert(
                "<m:sSup><m:e><m:r><m:t>2.5</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>"
            ),
            "2.5^{2}"
        );
        assert_eq!(
            convert("<m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>dx+2</m:t></m:r>"),
            r"\mathrm{dx}+2"
        );
        assert_eq!(
            convert("<m:r><m:rPr><m:sty m:val='b'/></m:rPr><m:t>x y</m:t></m:r>"),
            r"\mathbf{x}\ \mathbf{y}"
        );
        let styled = |props: &str, text: &str| {
            convert(&format!(
                "<m:r><m:rPr>{props}</m:rPr><m:t>{text}</m:t></m:r>"
            ))
        };
        assert_eq!(
            styled("<m:sty m:val='b'/>", "σ+x"),
            r"\boldsymbol{\sigma}+\mathbf{x}"
        );
        assert_eq!(styled("<m:scr m:val='script'/>", "Ll1"), r"\mathcal{L}l1");
        assert_eq!(
            styled("<m:scr m:val='double-struck'/>", "1R"),
            r"1\mathbb{R}"
        );
        assert_eq!(styled("", "f(x) for x"), r"f(x)\ for\ x");
        assert_eq!(styled("", "a&lt;b&lt;/i&gt;0&lt;1"), "a< b< /i>0<1");
        assert_eq!(
            plain_text(" a  b_#$%&{} ").text,
            r"\text{ a  b\_\#\$\%\&\{\} }"
        );
        assert_eq!(
            plain_text("if x≠0, 5 ℃").text,
            r"\text{if x}\ne\text{0, 5 ℃}"
        );
        let power = "<m:sSup><m:e><m:r><m:rPr><m:nor/></m:rPr><m:t>a≤b</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>";
        assert_eq!(convert(power), r"{\text{a}\le\text{b}}^{2}");
    }

    #[test]
    fn a_removed_structure_or_run_leaves_only_what_survives() {
        let mark = |kind: &str| format!("<w:{kind} w:id='1'><w:rPr/></w:{kind}>");
        let run = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
        let fraction = |kind: &str, props: &str| {
            let top = format!("<w:{kind}>{}</w:{kind}>", run("1"));
            format!(
                "<m:oMath>{}<m:f><m:fPr><m:ctrlPr>{props}</m:ctrlPr></m:fPr><m:num>{top}</m:num><m:den>{}</m:den></m:f></m:oMath>",
                run("x+"),
                run("2")
            )
        };
        for (kind, removed_in_original) in [("del", false), ("ins", true)] {
            for props in [mark(kind), format!("<w:rPr>{}</w:rPr>", mark(kind))] {
                let xml = fraction(kind, &props);
                let latex = |original| omml_to_latex(&xml, original).unwrap();
                assert_eq!(latex(removed_in_original), "x+2");
                assert_eq!(latex(!removed_in_original), r"x+\frac{1}{2}");
            }
            let xml = format!("<m:oMath><m:r>{}<m:t>2</m:t></m:r></m:oMath>", mark(kind));
            assert_eq!(omml_to_latex(&xml, removed_in_original).unwrap(), "");
            assert_eq!(omml_to_latex(&xml, !removed_in_original).unwrap(), "2");
        }
        let xml = format!(
            "<m:d><m:e><m:f><m:fPr><m:type m:val='noBar'/><m:ctrlPr>{}</m:ctrlPr></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f></m:e></m:d>",
            mark("del"),
            run("n"),
            run("k")
        );
        assert_eq!(convert(&xml), "(nk)");
    }

    #[test]
    fn a_literal_underscore_is_written_as_text() {
        let run = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
        assert_eq!(convert(&run("a_b=α_1")), r"a\text{\_}b=\alpha\text{\_}1");
        let script = format!(
            "<m:sSub><m:e>{}</m:e><m:sub>{}</m:sub></m:sSub>",
            run("_"),
            run("_")
        );
        assert_eq!(convert(&script), r"\text{\_}_{\text{\_}}");
        let bold = "<m:r><m:rPr><m:sty m:val='b'/></m:rPr><m:t>a_b</m:t></m:r>";
        assert_eq!(convert(bold), r"\mathbf{a}\text{\_}\mathbf{b}");
    }

    #[test]
    fn a_base_that_ends_in_a_script_is_grouped_whatever_wraps_it() {
        let inner = "<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>";
        for base in [
            format!("<m:argPr/>{inner}<m:ctrlPr/>"),
            format!("{inner}<m:r/>"),
            format!("<w:ins>{inner}</w:ins>"),
            format!("<m:box><m:e>{inner}</m:e></m:box>"),
        ] {
            let xml =
                format!("<m:sSup><m:e>{base}</m:e><m:sup><m:r><m:t>3</m:t></m:r></m:sup></m:sSup>");
            assert_eq!(convert(&xml), "{x^{2}}^{3}", "{base}");
        }
        assert!(ends_in_script(r"a\sum_{i}x^{\{2\}}"));
        for text in [
            "",
            "x",
            r"\frac{x^{2}}{y}",
            r"\_{a}",
            r"\left(x^{2}\right)",
            "x^{2}y",
        ] {
            assert!(!ends_in_script(text), "{text}");
        }
    }

    #[test]
    fn a_script_or_limit_covers_the_whole_of_its_base() {
        let run = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
        let name =
            |text: &str| format!("<m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>{text}</m:t></m:r>");
        let func = format!(
            "<m:func><m:fName>{}</m:fName><m:e>{}</m:e></m:func>",
            name("sin"),
            run("x")
        );
        let sum = format!(
            "<m:nary><m:naryPr><m:chr m:val='∑'/></m:naryPr><m:e>{}</m:e></m:nary>",
            run("x")
        );
        let brace = format!("<m:groupChr><m:e>{}</m:e></m:groupChr>", run("x"));
        for (base, power, limit) in [
            (func.clone(), r"{\sin x}^{2}", r"\underset{n}{\sin x}"),
            (
                format!("<m:box><m:e>{func}</m:e></m:box>"),
                r"{\sin x}^{2}",
                r"\underset{n}{\sin x}",
            ),
            (sum, r"{\sum x}^{2}", r"\underset{n}{\sum x}"),
            (
                brace.clone() + &run("+y"),
                r"{\underbrace{x}+y}^{2}",
                r"\underset{n}{\underbrace{x}+y}",
            ),
            (brace, r"{\underbrace{x}}^{2}", r"\underbrace{x}_{n}"),
            (name("max"), r"\max^{2}", r"\max_{n}"),
            (
                name("argmin"),
                r"\mathrm{argmin}^{2}",
                r"\underset{n}{\operatorname{argmin}}",
            ),
        ] {
            let powered = format!(
                "<m:sSup><m:e>{base}</m:e><m:sup>{}</m:sup></m:sSup>",
                run("2")
            );
            assert_eq!(convert(&powered), power);
            let limited = format!(
                "<m:limLow><m:e>{base}</m:e><m:lim>{}</m:lim></m:limLow>",
                run("n")
            );
            assert_eq!(convert(&limited), limit);
        }
    }

    #[test]
    fn spaces_between_words_survive_a_change_of_style() {
        let run =
            |props: &str, text: &str| format!("<m:r><m:rPr>{props}</m:rPr><m:t>{text}</m:t></m:r>");
        let bold = "<m:sty m:val='b'/>";
        for (xml, latex) in [
            (
                run("", "x ") + &run("<m:sty m:val='p'/>", "dx"),
                r"x\ \mathrm{dx}",
            ),
            (
                run("", "a ") + &run("<m:nor/>", "for") + &run("", " b"),
                r"a\ \text{for}\ b",
            ),
            (run(bold, "x ") + &run(bold, "y"), r"\mathbf{x}\ \mathbf{y}"),
            (
                run("", "x ") + &run("", "= ") + &run(bold, "y"),
                r"x=\mathbf{y}",
            ),
        ] {
            assert_eq!(convert(&xml), latex);
        }
    }

    #[test]
    fn a_display_equation_inside_another_stays_on_its_line() {
        let line = |text: &str| format!("<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>");
        let both = format!("<m:oMathPara>{}{}</m:oMathPara>", line("a"), line("b"));
        let xml = format!(
            "<m:f><m:num>{both}</m:num><m:den>{}</m:den></m:f>",
            line("c")
        );
        assert_eq!(convert(&xml), r"\frac{a b}{c}");
    }

    #[test]
    fn alignment_marks_inside_an_environment_do_not_count() {
        assert_eq!(alignments(r"\begin{matrix}a & b & c\end{matrix}&\&"), 1);
        assert_eq!(alignments(r"10&x+&3&y\\"), 3);
    }

    #[test]
    fn an_accent_spans_every_letter_of_its_base() {
        let accent = |mark, base: &str| {
            format!(r#"<m:acc><m:accPr><m:chr m:val="{mark}"/></m:accPr><m:e>{base}</m:e></m:acc>"#)
        };
        let bold = r#"<m:rPr><m:sty m:val="b"/></m:rPr>"#;
        let normal = "<m:rPr><m:nor/></m:rPr>";
        let (arrow, hat, bar) = ("\u{20d7}", "\u{302}", "\u{304}");
        for (mark, props, text, latex) in [
            (arrow, bold, "A", r"\vec{\mathbf{A}}"),
            (arrow, bold, "AB", r"\overrightarrow{\mathbf{AB}}"),
            (
                arrow,
                bold,
                "xγ",
                r"\overrightarrow{\mathbf{x}\boldsymbol{\gamma}}",
            ),
            (hat, normal, "AB", r"\widehat{\text{AB}}"),
            (hat, normal, "x\u{200b}", "\\hat{\\text{x\u{200b}}}"),
            (hat, "", "1\u{200b}", r"\hat{1}"),
            (bar, "", "12", r"\overline{12}"),
            (bar, "", "x", r"\bar{x}"),
        ] {
            let run = format!("<m:r>{props}<m:t>{text}</m:t></m:r>");
            assert_eq!(convert(&accent(mark, &run)), latex);
        }
        let nested = accent(hat, &accent(bar, "<m:r><m:t>12</m:t></m:r>"));
        assert_eq!(convert(&nested), r"\widehat{\overline{12}}");
    }

    #[test]
    fn letters_of_the_mathematical_alphabets_are_plain_letters_with_a_style() {
        for (text, latex) in [
            ("𝑥ℎ𝑷𝟐", r"xh\mathbf{P2}"),
            ("𝜋𝝅𝛑", r"\pi\boldsymbol{\pi\pi}"),
            ("𝛩𝛳𝚺𝜔𝜛", r"\Theta\Theta\boldsymbol{\Sigma}\omega\varpi"),
            ("𝛁𝜕", r"\nabla\partial"),
            ("𝒜ℒ𝓑", r"\mathcal{ALB}"),
            ("𝔸ℙ", r"\mathbb{AP}"),
            ("𝔤ℌ", r"\mathfrak{gH}"),
            ("𝖠𝚣𝟿", r"\mathsf{A}\mathtt{z9}"),
            ("𝓁𝟙", "𝓁𝟙"),
        ] {
            assert_eq!(convert(&format!("<m:r><m:t>{text}</m:t></m:r>")), latex);
        }
        let bold = "<m:r><m:rPr><m:sty m:val='b'/></m:rPr><m:t>𝑎𝒜</m:t></m:r>";
        assert_eq!(convert(bold), r"\mathbf{a}\mathcal{A}");
    }

    #[test]
    fn a_degree_between_two_groups_is_one_group() {
        let degree = "<m:sSup><m:e><m:r><m:t>ab</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>";
        assert_eq!(
            convert(&format!(
                "<m:rad><m:deg>{degree}</m:deg><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>"
            )),
            r"\sqrt[{{ab}^{2}}]{x}"
        );
    }

    #[test]
    fn combining_marks_become_commands_or_go() {
        assert_eq!(
            convert("<m:r><m:t>x\u{305}\u{305}y\u{20d7}z\u{334}</m:t></m:r>"),
            r"\overline{\overline{x}}\vec{y}{z}"
        );
        assert_eq!(
            convert("<m:r><m:t>a=\u{338}b\u{338}</m:t></m:r>"),
            r"a\not=\not{b}"
        );
        let prime = "<m:sPre><m:sub/><m:sup><m:r><m:t>2</m:t></m:r></m:sup><m:e><m:r><m:t>′</m:t></m:r></m:e></m:sPre>";
        assert_eq!(convert(prime), "{}^{2}{}'");
        let raised = "<m:sSup><m:e><m:r><m:t>f</m:t></m:r></m:e><m:sup><m:r><m:t>″</m:t></m:r></m:sup></m:sSup><m:r><m:t>(x)</m:t></m:r>";
        assert_eq!(convert(raised), r"f^{\prime\prime}(x)");
        for (text, latex) in [
            ("x</m:t></m:r><m:r><m:t>\u{307}", r"x\dot{}"),
            ("=</m:t></m:r><m:r><m:t>\u{338}x", r"=\not{}x"),
            ("\u{302}\u{307}", r"\dot{\hat{}}"),
            ("∈\u{338}ℝ\u{338}", r"\not\in\not{\mathbb{R}}"),
        ] {
            assert_eq!(convert(&format!("<m:r><m:t>{text}</m:t></m:r>")), latex);
        }
        let many = format!("<m:r><m:t>x{}</m:t></m:r>", "\u{305}".repeat(10_000));
        assert_eq!(convert(&many).matches("overline").count(), MAX_MARKS);
        assert_eq!(
            convert(
                "<m:acc><m:accPr><m:chr m:val='\u{20e1}'/></m:accPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:acc>"
            ),
            r"\overleftrightarrow{x}"
        );
    }

    #[test]
    fn invisible_operators_primes_and_named_bases() {
        let named = |base: &str, index: &str| {
            format!(
                "<m:sSub><m:e><m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>{base}</m:t></m:r></m:e><m:sub><m:r><m:t>{index}</m:t></m:r></m:sub></m:sSub>"
            )
        };
        assert_eq!(convert(&named("log", "2")), r"\log_{2}");
        assert_eq!(convert(&named("C", "6")), r"\mathrm{C}_{6}");
        assert_eq!(
            convert(&format!("{}<m:r><m:t>′</m:t></m:r>", named("x", "1"))),
            r"\mathrm{x}_{1}{}'"
        );
        assert_eq!(
            convert("<m:r><m:t>f\u{2061}′φϕεϵ</m:t></m:r>"),
            r"f'\varphi\phi\varepsilon\epsilon"
        );
        assert!(
            omml_to_latex("<m:oMath><m:r><m:t>\u{2061}</m:t></m:r></m:oMath>", false).is_none()
        );
    }

    #[test]
    fn hidden_limits_and_hidden_degrees_are_omitted() {
        let xml = "<m:nary>
            <m:naryPr><m:chr m:val='∬'/><m:subHide/><m:supHide m:val='0'/></m:naryPr>
            <m:sub><m:r><m:t>1</m:t></m:r></m:sub>
            <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
            <m:e><m:rad>
                <m:radPr><m:degHide/></m:radPr>
                <m:deg><m:r><m:t>3</m:t></m:r></m:deg>
                <m:e><m:r><m:t>x</m:t></m:r></m:e>
            </m:rad></m:e>
        </m:nary>";
        assert_eq!(convert(xml), r"\iint^{2}\sqrt{x}");
        assert_eq!(super::super::omml_to_latex(xml, false).unwrap().text, "2x");
        let removed = xml.replace(
            "</m:radPr>",
            "<m:ctrlPr><w:del w:id='1'/></m:ctrlPr></m:radPr>",
        );
        let shown = super::super::omml_to_latex(&removed, false).unwrap();
        assert_eq!(
            (shown.latex.unwrap().as_str(), shown.text.as_str()),
            (r"\iint^{2}{3x}", "23x")
        );
    }

    #[test]
    fn breaks_and_alignment_points_in_properties_are_kept() {
        let run =
            |props: &str, text: &str| format!("<m:r><m:rPr>{props}</m:rPr><m:t>{text}</m:t></m:r>");
        let lines = r"\begin{gathered}a\\ +b\end{gathered}";
        let boxed = format!(
            "<m:box><m:boxPr><m:brk/></m:boxPr><m:e>{}</m:e></m:box>",
            run("", "+")
        );
        assert_eq!(convert(&(run("", "a") + &run("<m:brk/>", "+b"))), lines);
        assert_eq!(convert(&(run("", "a") + &boxed + &run("", "b"))), lines);
        let array =
            "<m:oMath><m:eqArr><m:e><m:r><m:t>x+y&amp;=5</m:t></m:r></m:e></m:eqArr></m:oMath>";
        let equation = super::super::omml_to_latex(array, false).unwrap();
        assert_eq!(
            equation.latex.unwrap(),
            r"\begin{aligned}x+y&=5\end{aligned}"
        );
        assert_eq!(equation.text, "x+y=5");
        let row = |a: &str, b: &str| format!("<m:e>{}{}</m:e>", run("", a), run("<m:aln/>", b));
        assert_eq!(
            convert(&format!(
                "<m:eqArr>{}{}</m:eqArr>",
                row("x", "=1"),
                row("y", "=2")
            )),
            r"\begin{aligned}x&=1\\ y&=2\end{aligned}"
        );
    }

    #[test]
    fn function_names_stay_upright_and_apart_from_their_operand() {
        let run =
            |props: &str, text: &str| format!("<m:r><m:rPr>{props}</m:rPr><m:t>{text}</m:t></m:r>");
        let function = |props: &str, name: &str| {
            let name = run(props, name);
            format!(
                "<m:func><m:fName>{name}</m:fName><m:e>{}</m:e></m:func>",
                run("", "x")
            )
        };
        let plain = "<m:sty m:val='p'/>";
        assert_eq!(convert(&function("", "sgn")), r"\operatorname{sgn}x");
        assert_eq!(
            convert(&function(plain, "arg max")),
            r"\operatorname{arg\ max}x"
        );
        let sine = function(plain, "sin");
        let sides = "<m:hideTop/><m:hideBot/><m:hideLeft/><m:hideRight/>";
        for base in [
            format!(
                "<m:sPre><m:sub>{}</m:sub><m:e>{sine}</m:e></m:sPre>",
                run("", "a")
            ),
            format!(
                "<m:borderBox><m:borderBoxPr>{sides}</m:borderBoxPr><m:e>{sine}</m:e></m:borderBox>"
            ),
        ] {
            let xml = format!(
                "<m:sSup><m:e>{base}</m:e><m:sup>{}</m:sup></m:sSup>",
                run("", "2")
            );
            assert!(convert(&xml).ends_with(r"\sin x}^{2}"), "{}", convert(&xml));
        }
    }

    #[test]
    fn a_skewed_fraction_keeps_its_parts_together_and_a_blank_separator_its_space() {
        let run = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
        let skewed = format!(
            "<m:f><m:fPr><m:type m:val='skw'/></m:fPr><m:num>{}</m:num><m:den>{}</m:den></m:f>",
            run("a+b"),
            run("c+d")
        );
        assert_eq!(convert(&skewed), r"\frac{a+b}{c+d}");
        let pair = format!(
            "<m:d><m:dPr><m:sepChr m:val=' '/></m:dPr><m:e>{}</m:e><m:e>{}</m:e></m:d>",
            run("x"),
            run("y")
        );
        assert_eq!(convert(&pair), r"(x\ y)");
        let brace = "<m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>a</m:t></m:r><m:r><m:t>} </m:t></m:r><m:r><m:t>b</m:t></m:r>";
        assert_eq!(convert(brace), r"\mathrm{a}\}b");
    }

    #[test]
    fn a_numbered_equation_keeps_its_number_without_the_hidden_sign() {
        let numbered = |props: &str| {
            let xml = format!(
                "<m:oMath><m:eqArr><m:eqArrPr>{props}</m:eqArrPr><m:e><m:r><m:t>E=m#</m:t></m:r><m:d><m:e><m:r><m:t>1</m:t></m:r></m:e></m:d></m:e></m:eqArr></m:oMath>"
            );
            let equation = super::super::omml_to_latex(&xml, false).unwrap();
            (equation.latex.unwrap(), equation.text)
        };
        let (latex, text) = numbered("<m:maxDist m:val='1'/>");
        assert_eq!(latex, r"\begin{aligned}E=m\qquad (1)\end{aligned}");
        assert_eq!(text, "E=m 1");
        let (latex, text) = numbered("");
        assert_eq!(latex, r"\begin{aligned}E=m\#(1)\end{aligned}");
        assert_eq!(text, "E=m#1");
        let nested = "<m:oMath><m:eqArr><m:eqArrPr><m:maxDist/></m:eqArrPr><m:e><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>#S</m:t></m:r></m:den></m:f></m:e></m:eqArr></m:oMath>";
        let equation = super::super::omml_to_latex(nested, false).unwrap();
        assert_eq!(
            equation.latex.unwrap(),
            r"\begin{aligned}\frac{1}{\#S}\end{aligned}"
        );
        assert_eq!(equation.text, "1#S");
    }

    #[test]
    fn nested_braces_with_several_alignment_points_convert_each_row_once() {
        let mut inner = format!("<m:r><m:t>{}</m:t></m:r>", "x".repeat(8_192));
        for _ in 0..13 {
            inner = format!(
                "<m:d><m:dPr><m:begChr m:val='{{'/><m:endChr m:val=''/></m:dPr><m:e><m:eqArr><m:e><m:r><m:t>a&amp;b&amp;c</m:t></m:r>{inner}</m:e></m:eqArr></m:e></m:d>"
            );
        }
        let source = convert(&inner);
        assert_eq!(source.matches(r"\left\{").count(), 13);
        assert_eq!(source.matches('x').count(), 8_192);
    }

    #[test]
    fn half_open_fences_and_scripted_bases_keep_their_scope() {
        let xml = "<m:d>
            <m:dPr><m:begChr m:val=''/><m:endChr m:val='‖'/></m:dPr>
            <m:e><m:sSup>
                <m:e><m:sSup>
                    <m:e><m:r><m:t>xy</m:t></m:r></m:e>
                    <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
                </m:sSup></m:e>
                <m:sup><m:r><m:t>3</m:t></m:r></m:sup>
            </m:sSup></m:e>
            <m:e><m:r><m:t>z</m:t></m:r></m:e>
        </m:d>";
        assert_eq!(convert(xml), r"\left.{{xy}^{2}}^{3}\mid z\right\rVert");
    }

    #[test]
    fn text_and_character_properties_cannot_break_out_of_math() {
        for source in [
            plain_text("</script>-->|`\\$^\n\u{2028}").text,
            convert(
                "<m:d><m:dPr><m:begChr m:val='&lt;'/><m:endChr m:val='`'/></m:dPr><m:e><m:r><m:t>$</m:t></m:r></m:e></m:d>",
            ),
        ] {
            assert!(!source.contains(['|', '`', '\n', '\u{2028}']));
            assert!(!source.contains("</") && !source.contains("-->"));
            assert!(source.contains(r"\$"));
        }
    }
}
