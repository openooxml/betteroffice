use pdf_writer::Date;

use std::ops::Range;

use crate::page::{
    Artifact, Document, ElementId, GlyphRun, Kid, Language, LinkTarget, Op, Page, Paint, Path,
    PathSeg, Point, Rect, Stroke, Structure, TextMode,
};

use super::PdfError;

const MAX_GROUP_DEPTH: usize = 64;
const MAX_STATE_DEPTH: usize = 1024;

/// Validates the entire model, including skipped content, before writing.
pub(super) fn document(doc: &Document) -> Result<Option<Date>, PdfError> {
    for font in &doc.fonts {
        finite(font.coords.iter().map(|&(_, coordinate)| coordinate))?;
    }
    for page in &doc.pages {
        if ![page.width, page.height]
            .into_iter()
            .all(|value| value > 0.0 && value <= 14_400.0)
        {
            return Err(PdfError::InvalidDocument(
                "page dimensions must be in (0, 14400] points".into(),
            ));
        }
        validate_artifacts(page)?;
        ops(&page.ops, doc, 0, 0)?;
    }
    if let Some(structure) = &doc.structure {
        validate_structure(structure, &doc.pages)?;
    }
    doc.metadata
        .as_ref()
        .and_then(|metadata| metadata.creation_date.as_deref())
        .map(|date| {
            parse_date(date)
                .ok_or_else(|| PdfError::InvalidDocument("invalid ISO 8601 creation date".into()))
        })
        .transpose()
}

/// `x-none` is the tag some programs write for no language.
pub(super) fn valid_language_tag(lang: &str) -> bool {
    if lang.eq_ignore_ascii_case("x-none") {
        return false;
    }
    let mut subtags = lang.split('-');
    let Some(first) = subtags.next() else {
        return false;
    };
    let valid_first = ((2..=8).contains(&first.len())
        && first.bytes().all(|byte| byte.is_ascii_alphabetic()))
        || first.eq_ignore_ascii_case("i")
        || first.eq_ignore_ascii_case("x");
    valid_first
        && subtags.all(|subtag| {
            (1..=8).contains(&subtag.len())
                && subtag.bytes().all(|byte| byte.is_ascii_alphanumeric())
        })
}

pub(super) fn ordered_artifacts(page: &Page) -> Vec<&Artifact> {
    let mut artifacts: Vec<_> = page
        .artifacts
        .iter()
        .filter(|artifact| !artifact.ops.is_empty())
        .collect();
    artifacts.sort_unstable_by_key(|artifact| (artifact.ops.start, artifact.ops.end));
    artifacts
}

fn validate_artifacts(page: &Page) -> Result<(), PdfError> {
    if page.artifacts.iter().any(|artifact| {
        let ops = &artifact.ops;
        ops.start > ops.end || ops.end > page.ops.len()
    }) {
        return Err(PdfError::InvalidDocument(
            "artifact operation range is out of bounds".into(),
        ));
    }
    let mut end = 0;
    for artifact in ordered_artifacts(page) {
        if artifact.ops.start < end {
            return Err(PdfError::InvalidDocument(
                "artifact operation ranges overlap".into(),
            ));
        }
        if !balanced(&page.ops[artifact.ops.clone()]) {
            return Err(PdfError::InvalidDocument(
                "unbalanced graphics state in artifact".into(),
            ));
        }
        end = artifact.ops.end;
    }
    Ok(())
}

fn balanced(ops: &[Op]) -> bool {
    let depth = ops.iter().try_fold(0usize, |depth, op| match op {
        Op::PushState => Some(depth + 1),
        Op::PopState => depth.checked_sub(1),
        _ => Some(depth),
    });
    depth == Some(0)
}

/// Checks that the elements form a tree and that no operation has two places in it.
fn validate_structure(structure: &Structure, pages: &[Page]) -> Result<(), PdfError> {
    let invalid = |reason: &str| Err(PdfError::InvalidDocument(reason.into()));
    let mut placed = vec![false; structure.elements.len()];
    let mut place = |id: ElementId, holder: Option<usize>| {
        let index = id.0 as usize;
        let free = placed.get(index) == Some(&false) && holder.is_none_or(|holder| holder < index);
        if free {
            placed[index] = true;
        }
        free
    };
    let mut content: Vec<Vec<&Range<usize>>> = pages
        .iter()
        .map(|page| {
            let artifacts = page.artifacts.iter().map(|artifact| &artifact.ops);
            artifacts.filter(|ops| !ops.is_empty()).collect()
        })
        .collect();
    let mut links: Vec<(u32, usize)> = Vec::new();
    if !structure.kids.iter().all(|&id| place(id, None)) {
        return invalid("a structure element has no place or two");
    }
    for (index, element) in structure.elements.iter().enumerate() {
        for kid in &element.kids {
            match kid {
                Kid::Element(id) => {
                    if !place(*id, Some(index)) {
                        return invalid("a structure element has no place or two");
                    }
                }
                Kid::Content { page, ops } => {
                    let Some(operations) = pages
                        .get(*page as usize)
                        .and_then(|page| page.ops.get(ops.clone()))
                    else {
                        return invalid("structure content is out of bounds");
                    };
                    if !balanced(operations) {
                        return invalid("unbalanced graphics state in structure content");
                    }
                    if !ops.is_empty() {
                        content[*page as usize].push(ops);
                    }
                }
                Kid::Link { page, op } => {
                    let page_ops = pages.get(*page as usize).map(|page| &page.ops);
                    if !matches!(page_ops.and_then(|ops| ops.get(*op)), Some(Op::Link { .. })) {
                        return invalid("a structure element names a link that is none");
                    }
                    links.push((*page, *op));
                }
            }
        }
    }
    if placed.contains(&false) {
        return invalid("a structure element has no place or two");
    }
    let is_run = |part: &Language| {
        let ops = pages.get(part.page as usize).map(|page| &page.ops);
        matches!(ops.and_then(|ops| ops.get(part.op)), Some(Op::GlyphRun(_)))
    };
    if !structure.languages.iter().all(is_run) {
        return invalid("a language names a glyph run that is none");
    }
    links.sort_unstable();
    if links.windows(2).any(|pair| pair[0] == pair[1]) {
        return invalid("a link has two places in the structure");
    }
    for ranges in &mut content {
        ranges.sort_unstable_by_key(|ops| ops.start);
        if ranges.windows(2).any(|pair| pair[1].start < pair[0].end) {
            return invalid("structure content overlaps");
        }
    }
    Ok(())
}

fn ops(
    operations: &[Op],
    doc: &Document,
    group_depth: usize,
    inherited_state_depth: usize,
) -> Result<(), PdfError> {
    let mut depth = 0usize;
    for op in operations {
        match op {
            Op::PushState => {
                if inherited_state_depth + depth == MAX_STATE_DEPTH {
                    return Err(PdfError::InvalidDocument(
                        "PushState nesting exceeds 1024 levels".into(),
                    ));
                }
                depth += 1;
            }
            Op::PopState => {
                depth = depth.checked_sub(1).ok_or_else(|| {
                    PdfError::InvalidDocument("PopState without PushState in this scope".into())
                })?;
            }
            Op::Transform(transform) => finite(transform.0)?,
            Op::Clip { path, .. } => validate_path(path)?,
            Op::FillPath { path, paint, .. } => {
                validate_path(path)?;
                validate_paint(paint)?;
            }
            Op::StrokePath {
                path,
                stroke,
                paint,
            } => {
                validate_path(path)?;
                validate_stroke(stroke)?;
                validate_paint(paint)?;
            }
            Op::Image {
                image,
                rect,
                opacity,
                ..
            } => {
                if image.0 as usize >= doc.images.len() {
                    return Err(PdfError::InvalidDocument(format!(
                        "image index {} is out of range",
                        image.0
                    )));
                }
                validate_rect(*rect)?;
                finite([*opacity])?;
            }
            Op::GlyphRun(run) => {
                if run.font.0 as usize >= doc.fonts.len() {
                    return Err(PdfError::InvalidDocument(format!(
                        "font index {} is out of range",
                        run.font.0
                    )));
                }
                validate_text(run)?;
            }
            Op::Group {
                opacity,
                ops: children,
            } => {
                if group_depth == MAX_GROUP_DEPTH {
                    return Err(PdfError::InvalidDocument(
                        "group nesting exceeds 64 levels".into(),
                    ));
                }
                finite([*opacity])?;
                ops(
                    children,
                    doc,
                    group_depth + 1,
                    inherited_state_depth + depth,
                )?;
            }
            Op::Link { rects, target } => {
                if let LinkTarget::Uri(uri) = target
                    && uri.chars().any(char::is_control)
                {
                    return Err(PdfError::InvalidDocument(
                        "link URI contains a control character".into(),
                    ));
                }
                for &rect in rects {
                    validate_rect(rect)?;
                }
            }
            Op::Dest {
                point: destination, ..
            } => point(*destination)?,
        }
    }
    Ok(())
}

fn finite(values: impl IntoIterator<Item = f32>) -> Result<(), PdfError> {
    if values.into_iter().all(f32::is_finite) {
        Ok(())
    } else {
        Err(PdfError::InvalidDocument("non-finite number".into()))
    }
}

fn point(point: Point) -> Result<(), PdfError> {
    finite([point.x, point.y])
}

fn validate_rect(rect: Rect) -> Result<(), PdfError> {
    finite([rect.x, rect.y, rect.width, rect.height])
}

fn validate_text(run: &GlyphRun) -> Result<(), PdfError> {
    if !run.size.is_finite() || run.size <= 0.0 {
        return Err(PdfError::InvalidDocument(
            "text size must be finite and positive".into(),
        ));
    }
    point(run.origin)?;
    for glyph in &run.glyphs {
        finite([glyph.x, glyph.y, glyph.advance])?;
    }
    if run.glyphs.is_empty()
        && !run
            .text
            .chars()
            .all(|ch| ch.is_whitespace() || is_default_ignorable(ch))
    {
        return Err(PdfError::InvalidDocument(
            "glyphless text run contains text that is neither whitespace nor default-ignorable"
                .into(),
        ));
    }
    let mut end = 0;
    let mut ranges = Vec::new();
    for cluster in &run.clusters {
        if cluster.glyphs.start != end
            || cluster.glyphs.end < end
            || cluster.glyphs.end as usize > run.glyphs.len()
        {
            return Err(PdfError::InvalidDocument(
                "text clusters must cover glyphs in order".into(),
            ));
        }
        end = cluster.glyphs.end;
        if run
            .text
            .get(cluster.text.start as usize..cluster.text.end as usize)
            .is_none()
        {
            return Err(PdfError::InvalidDocument(
                "text cluster must be on UTF-8 boundaries within the source text".into(),
            ));
        }
        if !cluster.text.is_empty() {
            ranges.push((cluster.text.start, cluster.text.end));
        }
    }
    if end as usize != run.glyphs.len() {
        return Err(PdfError::InvalidDocument(
            "text clusters must cover glyphs in order".into(),
        ));
    }
    ranges.sort_unstable();
    if ranges.windows(2).any(|pair| pair[0].1 > pair[1].0) {
        return Err(PdfError::InvalidDocument(
            "text cluster ranges overlap".into(),
        ));
    }
    validate_paint(&run.paint)?;
    if let TextMode::Stroke(stroke) | TextMode::FillStroke(stroke) = &run.mode {
        validate_stroke(stroke)?;
    }
    Ok(())
}

fn is_default_ignorable(ch: char) -> bool {
    matches!(
        ch,
        '\u{00ad}'
            | '\u{034f}'
            | '\u{061c}'
            | '\u{115f}'..='\u{1160}'
            | '\u{17b4}'..='\u{17b5}'
            | '\u{180b}'..='\u{180f}'
            | '\u{200b}'..='\u{200f}'
            | '\u{202a}'..='\u{202e}'
            | '\u{2060}'..='\u{206f}'
            | '\u{3164}'
            | '\u{fe00}'..='\u{fe0f}'
            | '\u{feff}'
            | '\u{ffa0}'
            | '\u{1bca0}'..='\u{1bca3}'
            | '\u{1d173}'..='\u{1d17a}'
            | '\u{e0000}'..='\u{e0fff}'
    )
}

fn validate_path(path: &Path) -> Result<(), PdfError> {
    if path
        .0
        .first()
        .is_some_and(|seg| !matches!(seg, PathSeg::MoveTo(_)))
    {
        return Err(PdfError::InvalidDocument(
            "path must start with MoveTo".into(),
        ));
    }
    for segment in &path.0 {
        match *segment {
            PathSeg::MoveTo(p) | PathSeg::LineTo(p) => point(p)?,
            PathSeg::CubicTo(first, second, end) => {
                point(first)?;
                point(second)?;
                point(end)?;
            }
            PathSeg::Close => {}
        }
    }
    Ok(())
}

fn validate_paint(paint: &Paint) -> Result<(), PdfError> {
    let stops = match paint {
        Paint::Solid(_) => return Ok(()),
        Paint::Linear(gradient) => {
            point(gradient.start)?;
            point(gradient.end)?;
            &gradient.stops
        }
        Paint::Radial(gradient) => {
            point(gradient.start)?;
            point(gradient.end)?;
            finite([gradient.start_radius, gradient.end_radius])?;
            if gradient.start_radius < 0.0 || gradient.end_radius < 0.0 {
                return Err(PdfError::InvalidDocument(
                    "negative radial gradient radius".into(),
                ));
            }
            &gradient.stops
        }
    };
    finite(stops.iter().map(|stop| stop.offset))
}

fn validate_stroke(stroke: &Stroke) -> Result<(), PdfError> {
    finite([stroke.width, stroke.miter_limit])?;
    if stroke.width < 0.0 || stroke.miter_limit < 1.0 {
        return Err(PdfError::InvalidDocument(
            "stroke width must be nonnegative and miter limit must be at least one".into(),
        ));
    }
    if let Some(dash) = &stroke.dash {
        finite(dash.array.iter().copied())?;
        finite([dash.offset])?;
        if !dash.array.is_empty()
            && (dash.array.iter().any(|&length| length < 0.0)
                || !dash.array.iter().any(|&length| length > 0.0))
        {
            return Err(PdfError::InvalidDocument(
                "nonempty dash patterns need nonnegative lengths and a positive length".into(),
            ));
        }
    }
    Ok(())
}

fn parse_date(iso: &str) -> Option<Date> {
    let (&[y1, y2, y3, y4, b'-', m1, m2, b'-', d1, d2], time) =
        iso.as_bytes().split_first_chunk::<10>()?
    else {
        return None;
    };
    let year = u16::from(two_digits(y1, y2, 99)?) * 100 + u16::from(two_digits(y3, y4, 99)?);
    let month = two_digits(m1, m2, 12)?;
    let leap = year.is_multiple_of(4) && (!year.is_multiple_of(100) || year.is_multiple_of(400));
    let days = match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if leap => 29,
        2 => 28,
        _ => return None,
    };
    let day = two_digits(d1, d2, days)?;
    if day == 0 {
        return None;
    }
    let date = Date::new(year).month(month).day(day);
    if time.is_empty() {
        return Some(date);
    }
    let (&[b'T', h1, h2, b':', m1, m2], remainder) = time.split_first_chunk::<6>()? else {
        return None;
    };
    let hour = two_digits(h1, h2, 23)?;
    let minute = two_digits(m1, m2, 59)?;
    let (second, zone) = match remainder {
        [b':', s1, s2, zone @ ..] => (Some(two_digits(*s1, *s2, 59)?), zone),
        zone => (None, zone),
    };
    if zone.is_empty() {
        let date = date.hour(hour).minute(minute);
        return Some(match second {
            Some(second) => date.second(second),
            None => date,
        });
    }
    let second = second.unwrap_or(0);
    let (offset_hour, offset_minute) = match zone {
        [b'Z'] => (0, 0),
        [sign @ (b'+' | b'-'), h1, h2, b':', m1, m2] => {
            let hours = two_digits(*h1, *h2, 23)? as i8;
            let minutes = two_digits(*m1, *m2, 59)?;
            if *sign == b'-' && hours == 0 && minutes == 0 {
                return None;
            }
            if *sign == b'-' && hours == 0 && minutes != 0 {
                return Some(negative_subhour_offset(date, hour, minute, second, minutes));
            }
            (if *sign == b'-' { -hours } else { hours }, minutes)
        }
        _ => return None,
    };
    Some(
        date.hour(hour)
            .minute(minute)
            .second(second)
            .utc_offset_hour(offset_hour)
            .utc_offset_minute(offset_minute),
    )
}

/// Preserves the instant because PDF date offsets take their sign from the hour.
fn negative_subhour_offset(date: Date, hour: u8, minute: u8, second: u8, offset: u8) -> Date {
    if hour == 0 {
        let utc_minutes = minute + offset;
        date.hour(utc_minutes / 60)
            .minute(utc_minutes % 60)
            .second(second)
            .utc_offset_hour(0)
    } else {
        date.hour(hour - 1)
            .minute(minute)
            .second(second)
            .utc_offset_hour(-1)
            .utc_offset_minute(offset)
    }
}

fn two_digits(tens: u8, ones: u8, max: u8) -> Option<u8> {
    if !tens.is_ascii_digit() || !ones.is_ascii_digit() {
        return None;
    }
    let value = (tens - b'0') * 10 + (ones - b'0');
    (value <= max).then_some(value)
}
