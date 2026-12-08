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
    PageNumber { offset: i32 },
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

/// Splits raw text into left, center, and right sections, preserving run codes and `&&`.
pub fn split_sections(raw: &str) -> [String; 3] {
    let mut sections = [String::new(), String::new(), String::new()];
    let mut section = 1;
    let mut chars = raw.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '\r' {
            if chars.peek() == Some(&'\n') {
                chars.next();
            }
            sections[section].push('\n');
            continue;
        }
        if ch != '&' {
            sections[section].push(ch);
            continue;
        }
        match chars.peek().copied() {
            Some(code @ ('L' | 'C' | 'R')) => {
                chars.next();
                section = match code {
                    'L' => 0,
                    'C' => 1,
                    _ => 2,
                };
            }
            Some('&') => {
                chars.next();
                sections[section].push_str("&&");
            }
            Some('"') => {
                chars.next();
                sections[section].push_str("&\"");
                for ch in chars.by_ref() {
                    sections[section].push(ch);
                    if ch == '"' {
                        break;
                    }
                }
            }
            _ => sections[section].push('&'),
        }
    }
    sections
}

/// Tokenizes one raw section with formatting that persists across its lines.
pub fn parse_header_footer_runs(raw_section: &str) -> Vec<HeaderFooterLine> {
    let mut style = HeaderFooterRun {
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
    };
    raw_section
        .split('\n')
        .map(|line| parse_line(line.strip_suffix('\r').unwrap_or(line), &mut style))
        .collect()
}

fn parse_line(mut raw: &str, style: &mut HeaderFooterRun) -> HeaderFooterLine {
    let mut runs = Vec::new();
    let mut literal = String::new();
    while let Some((prefix, suffix)) = raw.split_once('&') {
        literal.push_str(prefix);
        let Some(code) = suffix.chars().next() else {
            raw = "&";
            break;
        };
        raw = &suffix[code.len_utf8()..];
        if code == '&' {
            literal.push('&');
            continue;
        }
        let Some(code) = parse_code(code, &mut raw) else {
            continue;
        };
        push_literal(&mut runs, &mut literal, style);
        match code {
            Code::Field(text) => runs.push(HeaderFooterRun {
                text,
                ..style.clone()
            }),
            Code::Font(name, variant) => {
                if name != "-" {
                    style.font_name = Some(name.to_owned());
                }
                if variant != "-" {
                    style.font_style = Some(variant.to_owned());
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
            Code::Superscript => style.superscript = !style.superscript,
            Code::Subscript => style.subscript = !style.subscript,
        }
    }
    literal.push_str(raw);
    push_literal(&mut runs, &mut literal, style);
    HeaderFooterLine { runs }
}

fn push_literal(runs: &mut Vec<HeaderFooterRun>, literal: &mut String, style: &HeaderFooterRun) {
    if !literal.is_empty() {
        runs.push(HeaderFooterRun {
            text: RunText::Literal(std::mem::take(literal)),
            ..style.clone()
        });
    }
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

fn parse_code<'a>(code: char, rest: &mut &'a str) -> Option<Code<'a>> {
    let code = match code {
        'P' => Code::Field(RunText::PageNumber {
            offset: take_page_offset(rest),
        }),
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
            let (name, variant) = font.split_once(',')?;
            Code::Font(name, variant)
        }
        '0'..='9' => {
            let mut size = code as u8 - b'0';
            if let Some(digit @ b'0'..=b'9') = rest.bytes().next() {
                size = size * 10 + (digit - b'0');
                *rest = &rest[1..];
            }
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
        _ => return None,
    };
    Some(code)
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

fn take_page_offset(rest: &mut &str) -> i32 {
    let Some(digits) = rest.strip_prefix(['+', '-']) else {
        return 0;
    };
    let count = digits.bytes().take_while(u8::is_ascii_digit).count();
    if count == 0 {
        return 0;
    }
    let (offset, tail) = rest.split_at(count + 1);
    *rest = tail;
    offset.parse().unwrap_or(if offset.starts_with('-') {
        i32::MIN
    } else {
        i32::MAX
    })
}

/// Selects the enabled variant for a zero-based index in the printed sequence.
pub fn header_footer_for_page(hf: &HeaderFooterSet, page_index: usize) -> &HeaderFooterRaw {
    if page_index == 0 && hf.different_first {
        return hf.first.as_ref().unwrap_or(&hf.odd);
    }
    if page_index % 2 == 1 && hf.different_odd_even {
        return hf.even.as_ref().unwrap_or(&hf.odd);
    }
    &hf.odd
}

/// Resolves fields while preserving run formatting and line boundaries.
pub fn resolve_fields(lines: &[HeaderFooterLine], ctx: &FieldContext) -> Vec<HeaderFooterLine> {
    let mut resolved = lines.to_vec();
    for run in resolved.iter_mut().flat_map(|line| &mut line.runs) {
        let text = match &run.text {
            RunText::Literal(_) => continue,
            RunText::PageNumber { offset } => {
                (i64::from(ctx.page_number) + i64::from(*offset))
                    .max(0)
                    .to_string()
            }
            RunText::PageCount => ctx.page_count.to_string(),
            RunText::Date => ctx.date.clone(),
            RunText::Time => ctx.time.clone(),
            RunText::FileName => ctx.file_name.clone(),
            RunText::FilePath => ctx.file_path.clone(),
            RunText::SheetName => ctx.sheet_name.clone(),
            RunText::Picture => String::new(),
        };
        run.text = RunText::Literal(text);
    }
    resolved
}

/// Places anchors in page points relative to the top left.
///
/// - Left and right sections align outward at their sheet margins when requested.
/// - The 36 pt fallback inset is an assumption pending Excel measurement.
/// - Center alignment at the paper midpoint is an assumption pending Excel measurement.
/// - The header stacks down from its margin, assuming a first-line top anchor.
/// - The footer stacks up from its margin, assuming a last-line bottom anchor.
/// - Font scale is the page scale when requested and 1 otherwise.
pub fn place_header_footer(
    paper: (f64, f64),
    margins: &HeaderFooterMargins,
    page_scale: f64,
    scale_with_doc: bool,
    align_with_margins: bool,
) -> HeaderFooterFrames {
    let (width, height) = paper;
    let (left, right) = if align_with_margins {
        (margins.left, margins.right)
    } else {
        (36.0, 36.0)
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
            center: anchor(width / 2.0, Align::Center),
            right: anchor(width - right, Align::Right),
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

    #[test]
    fn sections_preserve_run_codes_escapes_and_source_order() {
        let sections = split_sections("pre&&L&L&\"A&R,Bold\"&Bα&Rright&Ccenter&Lβ\r\n&Lγ\rδ");
        assert_eq!(
            sections,
            ["&\"A&R,Bold\"&Bαβ\nγ\nδ", "pre&&Lcenter", "right"]
        );
        let center = parse_header_footer_runs(&sections[1]);
        assert_eq!(texts(&center[0]), [literal("pre&Lcenter")]);
        let left = parse_header_footer_runs(&sections[0]);
        assert_eq!(left[0].runs[0].font_name.as_deref(), Some("A&R"));
        assert!(left[1].runs[0].bold);
        assert_eq!(texts(&left[0]), [literal("αβ")]);
    }

    #[test]
    fn section_assignment_matches_the_worksheet_parser() {
        let source = "&Ccenter&&L&L&\"Arial&R,Bold\"left&12 34\r&Rright\r\n&L\none\rtwo";
        let parsed = parse_header_footer_text(source);
        let sections = split_sections(&parsed.raw);
        let labels = sections.map(|section| {
            parse_header_footer_runs(&section)
                .into_iter()
                .map(|line| {
                    let mut text = String::new();
                    for run in line.runs {
                        if let RunText::Literal(value) = run.text {
                            text.push_str(&value);
                        }
                    }
                    text
                })
                .collect::<Vec<_>>()
                .join("\n")
        });
        assert_eq!(labels, [parsed.left, parsed.center, parsed.right]);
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
    fn tokenizes_font_size_and_both_color_forms() {
        let lines = parse_header_footer_runs(concat!(
            "&\"Arial,Regular\"&12a",
            "&\"-,Italic\"&9x",
            "&\"Courier New,-\"&123",
            "&Kff00AAb&K01+033c&K02-017d&1#2",
        ));
        let runs = &lines[0].runs;
        assert_eq!(
            texts(&lines[0]),
            [
                literal("a"),
                literal("x"),
                literal("3"),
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
        assert_eq!(runs[2].size_pt, Some(12.0));
        assert_eq!(runs[3].color.as_deref(), Some("ff00AA"));
        assert_eq!(runs[4].color.as_deref(), Some("01+033"));
        assert_eq!(runs[5].color.as_deref(), Some("02-017"));
        assert_eq!(runs[6].size_pt, Some(1.0));
    }

    #[test]
    fn toggles_persist_across_lines_and_unwind_independently() {
        let lines = parse_header_footer_runs("a&Bb&Ic\r\n&Ud&U&Ee&Sf&Xg&Yh\n&Xi&Y&Sj&E&Bk&Il");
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
        assert!(second.runs[4].superscript && second.runs[4].subscript);
        assert!(!third.runs[0].superscript && third.runs[0].subscript);
        assert!(!third.runs[1].subscript && !third.runs[1].strikethrough);
        assert!(third.runs[1].bold && third.runs[1].italic);
        assert_eq!(third.runs[2].underline, Underline::None);
        assert!(!third.runs[2].bold && third.runs[2].italic);
        assert!(!third.runs[3].bold && !third.runs[3].italic);
    }

    #[test]
    fn preserves_literal_ampersands_and_blank_lines() {
        let lines = parse_header_footer_runs("A&&B&Qé&\r\n\n&Kred\n&");
        assert_eq!(lines.len(), 4);
        assert_eq!(texts(&lines[0]), [literal("A&Bé&")]);
        assert!(lines[1].runs.is_empty());
        assert_eq!(texts(&lines[2]), [literal("red")]);
        assert_eq!(lines[2].runs[0].color, None);
        assert_eq!(texts(&lines[3]), [literal("&")]);
        assert_eq!(parse_header_footer_runs("x\n").len(), 2);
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
    fn selects_first_even_and_odd_only_when_enabled_and_present() {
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
        assert_eq!(header_footer_for_page(&hf, 0), &odd);
        assert_eq!(header_footer_for_page(&hf, 1), &odd);
        hf.different_first = true;
        assert_eq!(header_footer_for_page(&hf, 0), &first);
        assert_eq!(header_footer_for_page(&hf, 1), &odd);
        hf.different_odd_even = true;
        assert_eq!(header_footer_for_page(&hf, 0), &first);
        assert_eq!(header_footer_for_page(&hf, 1), &even);
        assert_eq!(header_footer_for_page(&hf, 2), &odd);
        assert_eq!(header_footer_for_page(&hf, 3), &even);
        hf.first = None;
        hf.even = None;
        assert_eq!(header_footer_for_page(&hf, 0), &odd);
        assert_eq!(header_footer_for_page(&hf, 1), &odd);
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
                literal("0"),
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
                literal(""),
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
        assert_eq!(aligned.header.center.x, 8.5 * 72.0 / 2.0);
        assert_eq!(aligned.header.right.x, (8.5 - 1.0) * 72.0);
    }
}
