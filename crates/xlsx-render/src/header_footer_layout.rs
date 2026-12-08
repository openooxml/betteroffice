use crate::{Align, TextValign};

#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterLine {
    pub runs: Vec<HeaderFooterRun>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterRun {
    pub text: RunText,
    pub font_name: Option<String>,
    pub font_style: Option<String>,
    pub size_pt: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub underline: Underline,
    pub strikethrough: bool,
    pub superscript: bool,
    pub subscript: bool,
    pub color: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RunText {
    Literal(String),
    PageNumber { offset: i64 },
    PageCount,
    Date,
    Time,
    FileName,
    FilePath,
    SheetName,
    Picture,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Underline {
    None,
    Single,
    Double,
}

#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterSet {
    pub different_first: bool,
    pub different_odd_even: bool,
    pub odd: HeaderFooterRaw,
    pub even: Option<HeaderFooterRaw>,
    pub first: Option<HeaderFooterRaw>,
}

/// Raw header and footer text, including section codes.
#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterRaw {
    pub header: Option<String>,
    pub footer: Option<String>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct FieldContext {
    /// Printed page number including the configured starting number.
    pub page_number: u32,
    pub page_count: u32,
    pub date: String,
    pub time: String,
    pub file_name: String,
    pub file_path: String,
    pub sheet_name: String,
}

/// Margins in page points.
#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterMargins {
    pub left: f64,
    pub right: f64,
    pub header: f64,
    pub footer: f64,
}

#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterFrames {
    pub header: HeaderFooterFrame,
    pub footer: HeaderFooterFrame,
    pub font_scale: f64,
}

#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterFrame {
    pub left: HeaderFooterAnchor,
    pub center: HeaderFooterAnchor,
    pub right: HeaderFooterAnchor,
}

#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterAnchor {
    pub x: f64,
    pub y: f64,
    pub align: Align,
    pub valign: TextValign,
}

/// Tokenizes left, center, and right sections, carrying style across fragments.
/// Unmarked text starts in the center. Empty sections have no lines.
pub fn section_lines(raw: &str) -> [Vec<HeaderFooterLine>; 3] {
    tokenize(raw, true)
}

/// Tokenizes a single section, carrying formatting across lines.
pub fn parse_header_footer_runs(raw_section: &str) -> Vec<HeaderFooterLine> {
    let [_, mut center, _] = tokenize(raw_section, false);
    if center.is_empty() {
        center.push(HeaderFooterLine { runs: Vec::new() });
    }
    center
}

fn tokenize(mut raw: &str, follow_sections: bool) -> [Vec<HeaderFooterLine>; 3] {
    let mut sections = std::array::from_fn(|_| Section::new());
    let mut section = 1;
    let mut literal = String::new();
    while !raw.is_empty() {
        let Some(token) = take_token(&mut raw) else {
            continue;
        };
        let current = &mut sections[section];
        match token {
            Token::Literal(text) => literal.push_str(text),
            Token::LineBreak => {
                current.flush_literal(&mut literal);
                current.end_line();
            }
            Token::Section(index) if follow_sections => {
                current.flush_literal(&mut literal);
                section = index;
            }
            Token::Section(_) => {}
            Token::Code(code) => {
                current.flush_literal(&mut literal);
                current.apply(code);
            }
        }
    }
    sections[section].flush_literal(&mut literal);
    sections.map(|mut section| {
        if !section.runs.is_empty() || !section.lines.is_empty() {
            section.end_line();
        }
        section.lines
    })
}

struct Section {
    lines: Vec<HeaderFooterLine>,
    runs: Vec<HeaderFooterRun>,
    style: HeaderFooterRun,
}

impl Section {
    fn new() -> Self {
        Self {
            lines: Vec::new(),
            runs: Vec::new(),
            style: HeaderFooterRun {
                text: RunText::Literal(String::new()),
                font_name: None,
                font_style: None,
                size_pt: None,
                bold: false,
                italic: false,
                underline: Underline::None,
                strikethrough: false,
                superscript: false,
                subscript: false,
                color: None,
            },
        }
    }

    fn end_line(&mut self) {
        self.lines.push(HeaderFooterLine {
            runs: std::mem::take(&mut self.runs),
        });
    }

    fn flush_literal(&mut self, literal: &mut String) {
        if !literal.is_empty() {
            self.push_run(RunText::Literal(std::mem::take(literal)));
        }
    }

    fn push_run(&mut self, text: RunText) {
        self.runs.push(HeaderFooterRun {
            text,
            ..self.style.clone()
        });
    }

    fn apply(&mut self, code: Code<'_>) {
        let style = &mut self.style;
        match code {
            Code::Field(text) => self.push_run(text),
            Code::Font(name, variant) => {
                if !matches!(name, "" | "-") {
                    style.font_name = Some(name.to_owned());
                }
                if !matches!(variant, "" | "-") {
                    style.font_style = Some(variant.to_owned());
                    match variant.to_ascii_lowercase().as_str() {
                        "regular" => (style.bold, style.italic) = (false, false),
                        "bold" => (style.bold, style.italic) = (true, false),
                        "italic" | "oblique" => (style.bold, style.italic) = (false, true),
                        "bold italic" | "bold oblique" => {
                            (style.bold, style.italic) = (true, true)
                        }
                        _ => {}
                    }
                }
            }
            Code::Size(size) => style.size_pt = Some(size),
            Code::Color(color) => style.color = Some(color.to_owned()),
            Code::Bold => style.bold = !style.bold,
            Code::Italic => style.italic = !style.italic,
            Code::Underline(underline) => {
                style.underline = if style.underline == underline {
                    Underline::None
                } else {
                    underline
                };
            }
            Code::Strikethrough => style.strikethrough = !style.strikethrough,
            Code::Superscript => {
                style.superscript = !style.superscript;
                style.subscript = false;
            }
            Code::Subscript => {
                style.subscript = !style.subscript;
                style.superscript = false;
            }
        }
    }
}

enum Token<'a> {
    Literal(&'a str),
    LineBreak,
    Section(usize),
    Code(Code<'a>),
}

enum Code<'a> {
    Field(RunText),
    Font(&'a str, &'a str),
    Size(f64),
    Color(&'a str),
    Bold,
    Italic,
    Underline(Underline),
    Strikethrough,
    Superscript,
    Subscript,
}

fn take_token<'a>(rest: &mut &'a str) -> Option<Token<'a>> {
    let input = *rest;
    let index = input.find(['&', '\r', '\n']).unwrap_or(input.len());
    if index != 0 {
        let (text, tail) = input.split_at(index);
        *rest = tail;
        return Some(Token::Literal(text));
    }
    let Some(suffix) = input.strip_prefix('&') else {
        *rest = input.strip_prefix("\r\n").unwrap_or(&input[1..]);
        return Some(Token::LineBreak);
    };
    let Some(code) = suffix.chars().next() else {
        *rest = "";
        return Some(Token::Literal("&"));
    };
    if matches!(code, '\r' | '\n') {
        *rest = suffix;
        return Some(Token::Literal("&"));
    }
    *rest = &suffix[code.len_utf8()..];
    let code = match code {
        '&' => return Some(Token::Literal("&")),
        'L' => return Some(Token::Section(0)),
        'C' => return Some(Token::Section(1)),
        'R' => return Some(Token::Section(2)),
        'P' => {
            Code::Field(RunText::PageNumber {
                offset: take_page_offset(rest),
            })
        }
        'N' => Code::Field(RunText::PageCount),
        'D' => Code::Field(RunText::Date),
        'T' => Code::Field(RunText::Time),
        'F' => Code::Field(RunText::FileName),
        'Z' => Code::Field(RunText::FilePath),
        'A' => Code::Field(RunText::SheetName),
        'G' => Code::Field(RunText::Picture),
        '"' => {
            let Some((font, tail)) = rest.split_once('"') else {
                *rest = "";
                return None;
            };
            *rest = tail;
            let (name, variant) = font.split_once(',').unwrap_or((font, ""));
            Code::Font(name, variant)
        }
        '0'..='9' => {
            let count = suffix.bytes().take_while(u8::is_ascii_digit).count();
            let (digits, tail) = suffix.split_at(count);
            *rest = tail;
            let size = digits
                .parse::<u16>()
                .ok()
                .filter(|size| (1..=409).contains(size))?;
            Code::Size(f64::from(size))
        }
        'B' => Code::Bold,
        'I' => Code::Italic,
        'U' => Code::Underline(Underline::Single),
        'E' => Code::Underline(Underline::Double),
        'S' => Code::Strikethrough,
        'X' => Code::Superscript,
        'Y' => Code::Subscript,
        'K' => {
            let (color, tail) = rest.split_at_checked(6)?;
            if !is_color(color) {
                return None;
            }
            *rest = tail;
            Code::Color(color)
        }
        'O' | 'H' => return None,
        _ => return Some(Token::Literal(&input[..input.len() - rest.len()])),
    };
    Some(Token::Code(code))
}

fn is_color(color: &str) -> bool {
    color.bytes().all(|byte| byte.is_ascii_hexdigit())
        || matches!(
            color.as_bytes(),
            [
                b'0'..=b'9',
                b'0'..=b'9',
                b'+' | b'-',
                b'0'..=b'9',
                b'0'..=b'9',
                b'0'..=b'9'
            ]
        )
}

/// Takes a signed page offset; one outside `i64` stays in the text, as the parser shows it.
fn take_page_offset(rest: &mut &str) -> i64 {
    let Some(digits) = rest.strip_prefix(['+', '-']) else {
        return 0;
    };
    let count = digits.bytes().take_while(u8::is_ascii_digit).count();
    let (offset, tail) = rest.split_at(count + 1);
    match offset.parse() {
        Ok(offset) if count > 0 => {
            *rest = tail;
            offset
        }
        _ => 0,
    }
}

/// Selects the variant for a zero-based page index, or `None` for blank.
pub fn header_footer_for_page(hf: &HeaderFooterSet, page_index: usize) -> Option<&HeaderFooterRaw> {
    if page_index == 0 && hf.different_first {
        return hf.first.as_ref();
    }
    if page_index % 2 == 1 && hf.different_odd_even {
        return hf.even.as_ref();
    }
    Some(&hf.odd)
}

/// Resolves text fields, preserving lines, formatting, and picture markers.
pub fn resolve_fields(lines: &[HeaderFooterLine], ctx: &FieldContext) -> Vec<HeaderFooterLine> {
    let mut resolved = lines.to_vec();
    for run in resolved.iter_mut().flat_map(|line| &mut line.runs) {
        let text = match &run.text {
            RunText::Literal(_) | RunText::Picture => continue,
            RunText::PageNumber { offset } => {
                let page = i64::from(ctx.page_number);
                if let Some(number) = page.checked_add(*offset) {
                    number.to_string()
                } else {
                    (i128::from(page) + i128::from(*offset)).to_string()
                }
            }
            RunText::PageCount => ctx.page_count.to_string(),
            RunText::Date => ctx.date.clone(),
            RunText::Time => ctx.time.clone(),
            RunText::FileName => ctx.file_name.clone(),
            RunText::FilePath => ctx.file_path.clone(),
            RunText::SheetName => ctx.sheet_name.clone(),
        };
        run.text = RunText::Literal(text);
    }
    resolved
}

/// Places header top and footer bottom anchors in page points from the top left.
///
/// Our reading centers within the aligned margins or, when unaligned, on the page.
/// Unaligned edges use an assumed 36 pt inset.
pub fn place_header_footer(
    paper: (f64, f64),
    margins: &HeaderFooterMargins,
    page_scale: f64,
    scale_with_doc: bool,
    align_with_margins: bool,
) -> HeaderFooterFrames {
    let (width, height) = paper;
    let (left, center, right) = if align_with_margins {
        let right = width - margins.right;
        (margins.left, margins.left.midpoint(right), right)
    } else {
        (36.0, width / 2.0, width - 36.0)
    };
    let frame = |y, valign| {
        let anchor = |x, align| HeaderFooterAnchor {
            x,
            y,
            align,
            valign,
        };
        HeaderFooterFrame {
            left: anchor(left, Align::Left),
            center: anchor(center, Align::Center),
            right: anchor(right, Align::Right),
        }
    };
    HeaderFooterFrames {
        header: frame(margins.header, TextValign::Top),
        footer: frame(height - margins.footer, TextValign::Bottom),
        font_scale: if scale_with_doc { page_scale } else { 1.0 },
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_parse::parse_header_footer_text;

    fn texts(line: &HeaderFooterLine) -> Vec<RunText> {
        line.runs.iter().map(|run| run.text.clone()).collect()
    }

    fn literal(text: &str) -> RunText {
        RunText::Literal(text.to_owned())
    }

    fn line_text(line: &HeaderFooterLine) -> String {
        line.runs
            .iter()
            .map(|run| match &run.text {
                RunText::Literal(value) => value.as_str(),
                RunText::PageNumber { .. } => "&[Page]",
                RunText::PageCount => "&[Pages]",
                RunText::Date => "&[Date]",
                RunText::Time => "&[Time]",
                RunText::FileName => "&[File]",
                RunText::FilePath => "&[Path]",
                RunText::SheetName => "&[Tab]",
                RunText::Picture => "&[Picture]",
            })
            .collect()
    }

    #[test]
    fn consumes_all_size_digits_and_ignores_out_of_range_sizes() {
        let raw = "&12a&409b&0&410&999999999999999999999999c&00013d&9９e";
        let lines = parse_header_footer_runs(raw);
        let runs = &lines[0].runs;
        assert_eq!(
            texts(&lines[0]),
            [literal("a"), literal("bc"), literal("d"), literal("９e")]
        );
        assert_eq!(runs[0].size_pt, Some(12.0));
        assert_eq!(runs[1].size_pt, Some(409.0));
        assert_eq!(runs[2].size_pt, Some(13.0));
        assert_eq!(runs[3].size_pt, Some(9.0));
    }

    #[test]
    fn repeated_sections_keep_style_and_end_tokens_at_each_switch() {
        let [left, center, right] = section_lines("&L&B&12&C3&L4&P&R+2&L-5&Kff0&Cswap&L0AAend");
        assert_eq!(
            texts(&left[0]),
            [
                literal("4"),
                RunText::PageNumber { offset: 0 },
                literal("-5ff0"),
                literal("0AAend"),
            ]
        );
        assert!(left[0].runs.iter().all(|run| run.bold));
        assert!(left[0].runs.iter().all(|run| run.size_pt == Some(12.0)));
        assert!(left[0].runs.iter().all(|run| run.color.is_none()));
        assert_eq!(line_text(&center[0]), "3swap");
        assert_eq!(line_text(&right[0]), "+2");
        assert!(center[0].runs.iter().all(|run| !run.bold));
    }

    #[test]
    fn quoted_font_consumes_line_breaks_and_section_codes() {
        let lines = parse_header_footer_runs("&\"A\r\nB\rC\nD&R,Bold\"a");
        assert_eq!(lines.len(), 1);
        assert_eq!(texts(&lines[0]), [literal("a")]);
        assert_eq!(
            lines[0].runs[0].font_name.as_deref(),
            Some("A\r\nB\rC\nD&R")
        );
    }

    #[test]
    fn each_line_ending_breaks_a_line_after_text_or_ampersand() {
        let lines = parse_header_footer_runs("a\rb\r\nc\nd&\r&\r\n&\n");
        assert_eq!(
            lines.iter().map(texts).collect::<Vec<_>>(),
            [
                vec![literal("a")],
                vec![literal("b")],
                vec![literal("c")],
                vec![literal("d&")],
                vec![literal("&")],
                vec![literal("&")],
                vec![],
            ]
        );
    }

    #[test]
    fn sections_preserve_run_codes_escapes_and_source_order() {
        let [left, center, right] =
            section_lines("pre&&L&L&\"A&R,Bold\"α&Rright&Ccenter&Lβ\r\n&Lγ\rδ");
        assert_eq!(line_text(&center[0]), "pre&Lcenter");
        assert_eq!(line_text(&right[0]), "right");
        assert_eq!(left[0].runs[0].font_name.as_deref(), Some("A&R"));
        assert!(left.iter().flat_map(|line| &line.runs).all(|run| run.bold));
        assert_eq!(
            left.iter().map(line_text).collect::<Vec<_>>(),
            ["αβ", "γ", "δ"]
        );
    }

    #[test]
    fn section_assignment_matches_the_worksheet_parser() {
        for source in [
            "&Ccenter&&L&L&\"Arial&R,Bold\"left&12 34\r&Rright\r\n&L\none\rtwo",
            "&L&B&12&C3&L4&P&R+2&L-5&Kff0&Cswap&L0AAend",
            "&Lx&123y&999999999999999999999z&C&\"A\r\n&R,Bold\"a&O&H&Qodd & B&é&R&Kred&",
            "&L&P&N&C&D&T&R&F&Z&A&G&\"unfinished\r\n&Lhidden",
            "a_x000D_&\r\n&\n&\r&Lleft&Cab\r&L\r\n&C\ncd&",
            "",
        ] {
            let parsed = parse_header_footer_text(source);
            let labels = section_lines(&parsed.raw)
                .map(|section| section.iter().map(line_text).collect::<Vec<_>>().join("\n"));
            assert_eq!(
                labels,
                [parsed.left, parsed.center, parsed.right],
                "{source:?}"
            );
        }
    }

    #[test]
    fn tokenizes_every_field_and_keeps_non_offset_signs() {
        let lines = parse_header_footer_runs("&P&P+12&P-34&P-x&N&D&T&F&Z&A&G");
        assert_eq!(
            texts(&lines[0]),
            [
                RunText::PageNumber { offset: 0 },
                RunText::PageNumber { offset: 12 },
                RunText::PageNumber { offset: -34 },
                RunText::PageNumber { offset: 0 },
                literal("-x"),
                RunText::PageCount,
                RunText::Date,
                RunText::Time,
                RunText::FileName,
                RunText::FilePath,
                RunText::SheetName,
                RunText::Picture,
            ]
        );
    }

    #[test]
    fn page_offsets_use_the_full_signed_range() {
        let lines = parse_header_footer_runs(concat!(
            "&P+2147483648&P-2147483649&P+9223372036854775807&P-9223372036854775808",
            "&P+9223372036854775808&P-9223372036854775809",
        ));
        let offsets: Vec<_> = lines[0]
            .runs
            .iter()
            .filter_map(|run| match run.text {
                RunText::PageNumber { offset } => Some(offset),
                _ => None,
            })
            .collect();
        assert_eq!(
            offsets,
            [2_147_483_648, -2_147_483_649, i64::MAX, i64::MIN, 0, 0]
        );
        assert_eq!(
            lines[0].runs.last().unwrap().text,
            literal("-9223372036854775809")
        );
    }

    #[test]
    fn font_styles_match_case_insensitively_and_read_oblique_as_italic() {
        for (raw, bold, italic) in [
            ("&\"Arial,bold\"a", true, false),
            ("&B&\"Arial,regular\"a", false, false),
            ("&\"Helvetica,Oblique\"a", false, true),
            ("&\"Helvetica,Bold Oblique\"a", true, true),
        ] {
            let run = &parse_header_footer_runs(raw)[0].runs[0];
            assert_eq!((run.bold, run.italic), (bold, italic), "{raw}");
        }
    }

    #[test]
    fn font_parts_update_attributes_and_toggles_in_stream_order() {
        let lines = parse_header_footer_runs(concat!(
            "&\"Arial,Bold Italic\"a&Bb&\"Courier\"c&\",\"d&\"-,-\"e",
            "&\"-,Bold\"f&\",Italic\"g&\",Regular\"h&B&\",Custom, Extra\"i",
        ));
        let runs = &lines[0].runs;
        assert_eq!(runs.len(), 9);
        assert!(runs[0].bold && runs[0].italic);
        for run in &runs[1..5] {
            assert!(!run.bold && run.italic);
            assert_eq!(run.font_style.as_deref(), Some("Bold Italic"));
        }
        for run in &runs[2..5] {
            assert_eq!(run.font_name.as_deref(), Some("Courier"));
        }
        assert!(runs[5].bold && !runs[5].italic);
        assert!(!runs[6].bold && runs[6].italic);
        assert!(!runs[7].bold && !runs[7].italic);
        assert!(runs[8].bold && !runs[8].italic);
        assert_eq!(runs[8].font_style.as_deref(), Some("Custom, Extra"));
    }

    #[test]
    fn tokenizes_font_size_and_both_color_forms() {
        let lines = parse_header_footer_runs(concat!(
            "&\"Arial,Regular\"&12a",
            "&\"-,Italic\"&9x",
            "&\"Courier New,-\"&123m",
            "&Kff00AAb&K01+033c&K02-017d&1#2",
        ));
        let runs = &lines[0].runs;
        assert_eq!(
            texts(&lines[0]),
            [
                literal("a"),
                literal("x"),
                literal("m"),
                literal("b"),
                literal("c"),
                literal("d"),
                literal("#2"),
            ]
        );
        assert_eq!(runs[0].font_name.as_deref(), Some("Arial"));
        assert_eq!(runs[0].font_style.as_deref(), Some("Regular"));
        assert_eq!(runs[0].size_pt, Some(12.0));
        assert_eq!(runs[1].font_name.as_deref(), Some("Arial"));
        assert_eq!(runs[1].font_style.as_deref(), Some("Italic"));
        assert_eq!(runs[1].size_pt, Some(9.0));
        assert_eq!(runs[2].font_name.as_deref(), Some("Courier New"));
        assert_eq!(runs[2].font_style.as_deref(), Some("Italic"));
        assert_eq!(runs[2].size_pt, Some(123.0));
        assert_eq!(runs[3].color.as_deref(), Some("ff00AA"));
        assert_eq!(runs[4].color.as_deref(), Some("01+033"));
        assert_eq!(runs[5].color.as_deref(), Some("02-017"));
        assert_eq!(runs[6].size_pt, Some(1.0));
    }

    #[test]
    fn toggles_and_styles_persist_across_lines() {
        let lines = parse_header_footer_runs("a&Bb&Ic\r\n&Ud&U&Ee&Sf&Xg&Yh\ni&Y&Sj&E&Bk&Il");
        let [first, second, third] = lines.as_slice() else {
            panic!("expected three lines, got {lines:?}");
        };
        assert_eq!(texts(first), [literal("a"), literal("b"), literal("c")]);
        assert_eq!(
            texts(second),
            [
                literal("d"),
                literal("e"),
                literal("f"),
                literal("g"),
                literal("h"),
            ]
        );
        assert_eq!(
            texts(third),
            [literal("i"), literal("j"), literal("k"), literal("l")]
        );
        assert!(!first.runs[0].bold && !first.runs[0].italic);
        assert!(first.runs[1].bold && !first.runs[1].italic);
        assert!(first.runs[2].bold && first.runs[2].italic);
        assert!(second.runs[0].bold && second.runs[0].italic);
        assert_eq!(second.runs[0].underline, Underline::Single);
        assert_eq!(second.runs[1].underline, Underline::Double);
        assert!(!second.runs[1].strikethrough && second.runs[2].strikethrough);
        assert!(second.runs[3].superscript && !second.runs[3].subscript);
        assert!(!second.runs[4].superscript && second.runs[4].subscript);
        assert!(!third.runs[0].superscript && third.runs[0].subscript);
        assert!(!third.runs[1].subscript && !third.runs[1].strikethrough);
        assert!(third.runs[1].bold && third.runs[1].italic);
        assert_eq!(third.runs[2].underline, Underline::None);
        assert!(!third.runs[2].bold && third.runs[2].italic);
        assert!(!third.runs[3].bold && !third.runs[3].italic);
    }

    #[test]
    fn preserves_literal_ampersands_and_blank_lines() {
        let lines = parse_header_footer_runs("A & B&&C&Qodd&é&O&H&\r\n\n&Kred\n&");
        assert_eq!(lines.len(), 4);
        assert_eq!(line_text(&lines[0]), "A & B&C&Qodd&é&");
        assert!(lines[1].runs.is_empty());
        assert_eq!(texts(&lines[2]), [literal("red")]);
        assert_eq!(lines[2].runs[0].color, None);
        assert_eq!(texts(&lines[3]), [literal("&")]);
        assert_eq!(parse_header_footer_runs("x\n").len(), 2);
    }

    #[test]
    fn script_toggles_clear_each_other_and_can_toggle_off() {
        let lines = parse_header_footer_runs("&Xa&Yb&Yc&Yd&Xe&Xf");
        let scripts: Vec<_> = lines[0]
            .runs
            .iter()
            .map(|run| (run.superscript, run.subscript))
            .collect();
        assert_eq!(
            scripts,
            [
                (true, false),
                (false, true),
                (false, false),
                (false, true),
                (true, false),
                (false, false),
            ]
        );
    }

    #[test]
    fn changing_underline_style_replaces_the_current_style() {
        let lines = parse_header_footer_runs("&Ua&Eb&Ec&Ed&Ue&Uf");
        let underlines: Vec<_> = lines[0].runs.iter().map(|run| run.underline).collect();
        assert_eq!(
            underlines,
            [
                Underline::Single,
                Underline::Double,
                Underline::None,
                Underline::Double,
                Underline::Single,
                Underline::None,
            ]
        );
    }

    fn pair(text: &str) -> HeaderFooterRaw {
        HeaderFooterRaw {
            header: Some(text.to_owned()),
            footer: None,
        }
    }

    #[test]
    fn selects_enabled_page_variants_and_leaves_missing_ones_blank() {
        let odd = pair("Odd");
        let even = pair("Even");
        let first = pair("First");
        let mut hf = HeaderFooterSet {
            different_first: false,
            different_odd_even: false,
            odd: odd.clone(),
            even: Some(even.clone()),
            first: Some(first.clone()),
        };
        assert_eq!(header_footer_for_page(&hf, 0), Some(&odd));
        assert_eq!(header_footer_for_page(&hf, 1), Some(&odd));
        hf.different_first = true;
        assert_eq!(header_footer_for_page(&hf, 0), Some(&first));
        assert_eq!(header_footer_for_page(&hf, 1), Some(&odd));
        hf.different_odd_even = true;
        assert_eq!(header_footer_for_page(&hf, 0), Some(&first));
        assert_eq!(header_footer_for_page(&hf, 1), Some(&even));
        assert_eq!(header_footer_for_page(&hf, 2), Some(&odd));
        assert_eq!(header_footer_for_page(&hf, 3), Some(&even));
        hf.first = None;
        hf.even = None;
        assert_eq!(header_footer_for_page(&hf, 0), None);
        assert_eq!(header_footer_for_page(&hf, 1), None);
    }

    #[test]
    fn resolves_fields_and_preserves_line_and_run_formatting() {
        let lines = parse_header_footer_runs("&B&P&P+8&P-1&P-4&P-8&N\n&D&T&F&Z&A&G&Itext");
        let ctx = FieldContext {
            page_number: 4,
            page_count: 7,
            date: "2026-12-08".to_owned(),
            time: "09:15".to_owned(),
            file_name: "book.xlsx".to_owned(),
            file_path: "/reports/".to_owned(),
            sheet_name: "Summary".to_owned(),
        };
        let resolved = resolve_fields(&lines, &ctx);
        assert_eq!(resolved.len(), 2);
        assert_eq!(
            texts(&resolved[0]),
            [
                literal(&4_u32.to_string()),
                literal(&(4 + 8).to_string()),
                literal(&(4 - 1).to_string()),
                literal(&(4 - 4).to_string()),
                literal("-4"),
                literal(&7_u32.to_string()),
            ]
        );
        assert_eq!(
            texts(&resolved[1]),
            [
                literal("2026-12-08"),
                literal("09:15"),
                literal("book.xlsx"),
                literal("/reports/"),
                literal("Summary"),
                RunText::Picture,
                literal("text"),
            ]
        );
        assert!(
            resolved
                .iter()
                .flat_map(|line| &line.runs)
                .all(|run| run.bold)
        );
        assert!(resolved[1].runs[6].italic);
        assert_eq!(lines[1].runs[5].text, RunText::Picture);
    }

    #[test]
    fn resolves_signed_page_numbers_without_clamping() {
        let lines = parse_header_footer_runs("&P-8&P+9223372036854775807&P-9223372036854775808");
        let ctx = FieldContext {
            page_number: 4,
            page_count: 7,
            date: String::new(),
            time: String::new(),
            file_name: String::new(),
            file_path: String::new(),
            sheet_name: String::new(),
        };
        assert_eq!(
            texts(&resolve_fields(&lines, &ctx)[0]),
            [
                literal("-4"),
                literal("9223372036854775811"),
                literal("-9223372036854775804"),
            ]
        );
    }

    #[test]
    fn places_letter_anchors_at_excel_default_margins() {
        let paper = (8.5 * 72.0, 11.0 * 72.0);
        let margins = HeaderFooterMargins {
            left: 0.7 * 72.0,
            right: 0.7 * 72.0,
            header: 0.3 * 72.0,
            footer: 0.3 * 72.0,
        };
        let frames = place_header_footer(paper, &margins, 75.0 / 100.0, true, true);
        assert_eq!(frames.font_scale, 75.0 / 100.0);
        for (frame, y, valign) in [
            (frames.header, 0.3 * 72.0, TextValign::Top),
            (
                frames.footer,
                (11.0 * 72.0) - (0.3 * 72.0),
                TextValign::Bottom,
            ),
        ] {
            for (anchor, x, align) in [
                (frame.left, 0.7 * 72.0, Align::Left),
                (frame.center, 8.5 * 72.0 / 2.0, Align::Center),
                (frame.right, (8.5 * 72.0) - (0.7 * 72.0), Align::Right),
            ] {
                assert_eq!(
                    anchor,
                    HeaderFooterAnchor {
                        x,
                        y,
                        align,
                        valign,
                    }
                );
            }
        }
    }

    #[test]
    fn places_unaligned_anchors_half_an_inch_from_the_edges() {
        let paper = (8.5 * 72.0, 11.0 * 72.0);
        let margins = HeaderFooterMargins {
            left: 0.7 * 72.0,
            right: 1.0 * 72.0,
            header: 0.2 * 72.0,
            footer: 0.3 * 72.0,
        };
        let frames = place_header_footer(paper, &margins, 75.0 / 100.0, false, false);
        assert_eq!(frames.font_scale, 1.0);
        assert_eq!(frames.header.left.y, 0.2 * 72.0);
        assert_eq!(frames.footer.left.y, (11.0 * 72.0) - (0.3 * 72.0));
        for frame in [frames.header, frames.footer] {
            assert_eq!(frame.left.x, 0.5 * 72.0);
            assert_eq!(frame.center.x, 8.5 * 72.0 / 2.0);
            assert_eq!(frame.right.x, (8.5 - 0.5) * 72.0);
        }
        let aligned = place_header_footer(paper, &margins, 75.0 / 100.0, false, true);
        assert_eq!(aligned.font_scale, 1.0);
        assert_eq!(
            aligned.header.center.x,
            (margins.left + aligned.header.right.x) / 2.0
        );
        assert_eq!(aligned.header.right.x, (8.5 - 1.0) * 72.0);
    }
}
