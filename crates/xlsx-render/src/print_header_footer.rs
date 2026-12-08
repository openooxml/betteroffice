use std::sync::Arc;

use xlsx_model::styles::{Color, Theme};
use xlsx_parse::{HeaderFooterPair, SheetHeaderFooter};

use crate::{
    ASCENT_RATIO, Align, DESCENT_RATIO, DrawCmd, FONT_SIZE_PT, FieldContext, HeaderFooterAnchor,
    HeaderFooterLine, HeaderFooterMargins, HeaderFooterRaw, HeaderFooterSet, Margins, PrintPage,
    Rect, RunText, RunUnderline, TEXT_COLOR, TextValign, Underline, header_footer_for_page,
    place_header_footer, resolve_fields, section_lines,
};

pub struct PrintPageHeaderFooter<'a> {
    pub source: &'a SheetHeaderFooter,
    pub page_index: usize,
    pub fields: &'a FieldContext,
    pub theme: &'a Theme,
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
    let header_clip = Rect {
        h: pixels(margins.top).clamp(0.0, paper_clip.h),
        ..paper_clip
    };
    let footer_top = pixels(paper.1 - margins.bottom).clamp(0.0, paper_clip.h);
    let footer_clip = Rect {
        y: footer_top,
        h: paper_clip.h - footer_top,
        ..paper_clip
    };
    let font_scale = frames.font_scale * f64::from(dpi) / 96.0;
    let mut commands = Vec::new();
    let sections = [
        (variant.header.as_deref(), frames.header, header_clip),
        (variant.footer.as_deref(), frames.footer, footer_clip),
    ]
    .map(|(raw, frame, clip)| {
        let Some(raw) = raw else {
            return Default::default();
        };
        let [left, center, right] = section_lines(raw);
        [(left, frame.left), (center, frame.center), (right, frame.right)].map(|(lines, anchor)| {
            render_section(
                &resolve_fields(&lines, input.fields),
                &anchor,
                clip,
                pixels,
                font_scale,
                input.theme,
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
    font_scale: f64,
    theme: &Theme,
    commands: &mut Vec<DrawCmd>,
) -> String {
    let default_size = f64::from(FONT_SIZE_PT);
    let lines: Vec<Vec<_>> = lines
        .iter()
        .map(|line| {
            line.runs
                .iter()
                .filter_map(|run| match &run.text {
                    RunText::Literal(text) if !text.is_empty() => {
                        let size = run.size_pt.unwrap_or(default_size) * font_scale;
                        let width = crate::wrap::estimate_text_width(text, size);
                        Some((run, text.as_str(), size as f32, width))
                    }
                    _ => None,
                })
                .collect()
        })
        .collect();
    let text = lines
        .iter()
        .map(|line| {
            line.iter()
                .map(|&(_, text, _, _)| text)
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n");
    if text.is_empty() || clip.w <= 0.0 || clip.h <= 0.0 {
        return text;
    }

    let mut top = 0.0;
    let baselines: Vec<_> = lines
        .iter()
        .map(|line| {
            let size = line
                .iter()
                .map(|&(_, _, size, _)| size)
                .reduce(f32::max)
                .unwrap_or((default_size * font_scale) as f32);
            let height = size * crate::geometry::PX_PER_PT as f32;
            let baseline = top + height * ASCENT_RATIO;
            top += height;
            (baseline, height * DESCENT_RATIO)
        })
        .collect();
    let anchor_y = pixels(anchor.y);
    let origin_y = if anchor.valign == TextValign::Bottom {
        let (baseline, descent) = baselines[baselines.len() - 1];
        baseline + descent
    } else {
        baselines[0].0
    };
    let anchor_x = pixels(anchor.x);
    let anchor_offset = |width| match anchor.align {
        Align::Left => 0.0,
        Align::Center => width / 2.0,
        Align::Right => width,
    };
    for (line, (baseline, _)) in lines.into_iter().zip(baselines) {
        let line_width: f32 = line.iter().map(|&(_, _, _, width)| width).sum();
        let mut advance = 0.0;
        for (run, text, font_size, width) in line {
            commands.push(DrawCmd::Text {
                x: anchor_x + advance - anchor_offset(line_width - width),
                y: anchor_y + (baseline - origin_y),
                text: text.into(),
                font_size,
                color: run
                    .color
                    .as_deref()
                    .and_then(|code| resolve_color(code, theme))
                    .unwrap_or_else(|| TEXT_COLOR.into()),
                clip,
                align: anchor.align,
                bold: run.bold,
                italic: run.italic,
                underline: run.underline != Underline::None,
                underline_style: (run.underline == Underline::Double).then_some(RunUnderline::Double),
                strike: run.strikethrough,
                highlight: None,
                dashed_underline: false,
                font_family: run.font_name.as_deref().map(Arc::from),
                number_format: None,
                ghost: false,
                chart: false,
                rotation_deg: None,
                rotation_box: None,
                rotation_valign: None,
                stacked: false,
                wrap: None,
                runs: Vec::new(),
            });
            advance += width;
        }
    }
    text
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
