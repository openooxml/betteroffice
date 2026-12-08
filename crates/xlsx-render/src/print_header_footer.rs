use std::sync::Arc;

use xlsx_model::styles::{Color, Theme};
use xlsx_parse::{HeaderFooterPair, SheetHeaderFooter};

use crate::{
    ASCENT_RATIO, DESCENT_RATIO, DrawCmd, FieldContext, HeaderFooterAnchor, HeaderFooterLine,
    HeaderFooterMargins, HeaderFooterRaw, HeaderFooterSet, Margins, PrintMetrics, PrintPage, Rect,
    RunText, RunUnderline, TEXT_COLOR, TextRun, TextRunBaseline, TextValign, Underline, geometry,
    header_footer_for_page, place_header_footer, resolve_fields, section_lines, wrapped_line_height,
};

pub struct PrintPageHeaderFooter<'a> {
    pub source: &'a SheetHeaderFooter,
    pub page_index: usize,
    pub fields: &'a FieldContext,
    pub theme: &'a Theme,
    pub metrics: &'a PrintMetrics,
}

/// Returns page commands and `[header, footer]` text in left, center, right order.
pub fn render_print_header_footer(
    page: &PrintPage,
    paper_px: (u32, u32),
    dpi: u32,
    margins: Margins,
    input: PrintPageHeaderFooter<'_>,
) -> (Vec<DrawCmd>, [[String; 3]; 2]) {
    let source = input.source;
    let variants = HeaderFooterSet {
        different_first: source.different_first,
        different_odd_even: source.different_odd_even,
        odd: raw_pair(&source.odd),
        even: source.even.as_ref().map(raw_pair),
        first: source.first.as_ref().map(raw_pair),
    };
    let Some(variant) = header_footer_for_page(&variants, input.page_index) else {
        return Default::default();
    };
    let paper = (page.paper.width_pt, page.paper.height_pt);
    let frames = place_header_footer(
        paper,
        &HeaderFooterMargins {
            left: margins.left,
            right: margins.right,
            header: margins.header,
            footer: margins.footer,
        },
        page.scale,
        source.scale_with_doc,
        source.align_with_margins,
    );
    let pixels = |points: f64| (points * f64::from(dpi) / 72.0) as f32;
    let paper_clip = Rect {
        w: pixels(paper.0).min(paper_px.0 as f32),
        h: pixels(paper.1).min(paper_px.1 as f32),
        ..Rect::default()
    };
    let font_scale = (frames.font_scale * f64::from(dpi) / 96.0) as f32;
    let mut commands = Vec::new();
    let sections = [
        (variant.header.as_deref(), frames.header),
        (variant.footer.as_deref(), frames.footer),
    ]
    .map(|(raw, frame)| {
        let Some(raw) = raw else {
            return Default::default();
        };
        let [left, center, right] = section_lines(raw);
        [(left, frame.left), (center, frame.center), (right, frame.right)].map(|(lines, anchor)| {
            render_section(
                &lines,
                &anchor,
                paper_clip,
                pixels,
                font_scale,
                &input,
                &mut commands,
            )
        })
    });
    (commands, sections)
}

fn raw_pair(pair: &HeaderFooterPair) -> HeaderFooterRaw {
    HeaderFooterRaw {
        header: pair.header.as_ref().map(|text| text.raw.clone()),
        footer: pair.footer.as_ref().map(|text| text.raw.clone()),
    }
}

fn render_section(
    lines: &[HeaderFooterLine],
    anchor: &HeaderFooterAnchor,
    clip: Rect,
    pixels: impl Fn(f64) -> f32,
    font_scale: f32,
    input: &PrintPageHeaderFooter<'_>,
    commands: &mut Vec<DrawCmd>,
) -> String {
    let default_size = input.metrics.font_size_pt;
    let font_family: Arc<str> = input.metrics.font_family.as_str().into();
    let print_dpi = Some(f64::from(input.metrics.dpi));
    let (x, y) = (pixels(anchor.x), pixels(anchor.y));
    let section_start = commands.len();
    let mut section_text = String::new();
    let mut top = 0.0;
    let mut last_bottom = 0.0;
    for (index, line) in resolve_fields(lines, input.fields).into_iter().enumerate() {
        let mut text = String::new();
        let mut offset = 0;
        let mut runs = Vec::new();
        let mut line_size = 0.0_f32;
        for run in line.runs {
            let RunText::Literal(literal) = run.text else {
                continue;
            };
            if literal.is_empty() {
                continue;
            }
            let size = run.size_pt.map(|size| size as f32);
            line_size = line_size.max(size.unwrap_or(default_size));
            let end = offset + literal.encode_utf16().count() as u32;
            text.push_str(&literal);
            runs.push(TextRun {
                start: offset,
                end,
                font_family: run
                    .font_name
                    .as_deref()
                    .filter(|name| !name.trim().is_empty())
                    .map(Arc::from),
                font_size: size.map(|size| size * font_scale),
                color: run
                    .color
                    .as_deref()
                    .and_then(|code| resolve_color(code, input.theme)),
                bold: Some(run.bold),
                italic: Some(run.italic),
                underline: Some(run.underline != Underline::None),
                underline_style: (run.underline == Underline::Double).then_some(RunUnderline::Double),
                strike: Some(run.strikethrough),
                baseline: if run.superscript {
                    Some(TextRunBaseline::Superscript)
                } else if run.subscript {
                    Some(TextRunBaseline::Subscript)
                } else {
                    None
                },
            });
            offset = end;
        }
        if index != 0 {
            section_text.push('\n');
        }
        section_text.push_str(&text);
        if text.is_empty() {
            line_size = default_size;
        }
        let em = line_size * font_scale * geometry::PX_PER_PT as f32;
        let baseline = top + em * ASCENT_RATIO;
        last_bottom = baseline + em * DESCENT_RATIO;
        top += wrapped_line_height(line_size, print_dpi) * font_scale;
        if !text.is_empty() && clip.w > 0.0 && clip.h > 0.0 {
            commands.push(DrawCmd::Text {
                x,
                y: baseline,
                text: text.into(),
                font_size: default_size * font_scale,
                color: TEXT_COLOR.into(),
                clip,
                align: anchor.align,
                bold: false,
                italic: false,
                underline: false,
                underline_style: None,
                strike: false,
                highlight: None,
                dashed_underline: false,
                font_family: Some(font_family.clone()),
                number_format: None,
                ghost: false,
                chart: false,
                rotation_deg: None,
                rotation_box: None,
                rotation_valign: None,
                stacked: false,
                wrap: None,
                runs,
            });
        }
    }
    let origin = if anchor.valign == TextValign::Bottom {
        last_bottom
    } else {
        0.0
    };
    for command in &mut commands[section_start..] {
        if let DrawCmd::Text { y: baseline, .. } = command {
            *baseline = y + (*baseline - origin);
        }
    }
    section_text
}

fn resolve_color(code: &str, theme: &Theme) -> Option<Arc<str>> {
    if code.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return Some(format!("#{code}").into());
    }
    let (index, tint) = code.split_at_checked(2)?;
    let idx = index.parse().ok()?;
    let tint = f64::from(tint.parse::<i16>().ok()?) / 100.0;
    Color::Theme { idx, tint }.resolve(theme).map(Arc::from)
}
