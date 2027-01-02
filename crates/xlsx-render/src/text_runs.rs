//! A text command's runs as the pieces a single-line painter draws.

use std::ops::Range;
use std::sync::Arc;

use unicode_bidi::{BidiClass, BidiInfo, Level, bidi_class};
use unicode_segmentation::UnicodeSegmentation;
use xlsx_model::styles::Stylesheet;
use xlsx_model::{RichRun, RunBaseline, RunUnderline};

use crate::display_list::{DrawCmd, TextRun, TextRunBaseline};

/// A span of a text command's text, as byte offsets, with every font
/// property resolved against the command's own.
#[derive(Debug, Clone, PartialEq)]
pub struct TextPiece {
    pub range: Range<usize>,
    pub font_family: Option<Arc<str>>,
    pub font_size: f32,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    /// The kind of `underline` when it is not single.
    pub underline_style: Option<RunUnderline>,
    pub strike: bool,
    pub color: Arc<str>,
    /// Carried for the painters; no painter raises or lowers a piece yet.
    pub baseline: Option<TextRunBaseline>,
    /// The level of its writing direction, odd from right to left.
    pub bidi_level: u8,
}

impl TextPiece {
    pub fn is_rtl(&self) -> bool {
        self.bidi_level % 2 == 1
    }

    fn same_style(&self, other: &Self) -> bool {
        self.font_family == other.font_family
            && self.font_size == other.font_size
            && self.bold == other.bold
            && self.italic == other.italic
            && self.underline == other.underline
            && self.underline_style == other.underline_style
            && self.strike == other.strike
            && self.color == other.color
            && self.baseline == other.baseline
    }
}

/// The pieces a painter draws for `command` on one baseline, or on each line
/// [`wrap_run_lines`] breaks them into, in the order of its text, each where
/// [`piece_places`] puts it, or `None` when it paints the command as one plain
/// run: a command without runs, runs that all carry the command's own font,
/// and the cases the pieces do not cover yet (rotated, stacked,
/// number-formatted or highlighted text, and right-to-left text whose runs
/// carry no level). Neighbouring pieces in the same font and direction join
/// into one.
pub fn run_pieces(command: &DrawCmd) -> Option<Vec<TextPiece>> {
    let DrawCmd::Text {
        text,
        font_size,
        color,
        bold,
        italic,
        underline,
        underline_style,
        strike,
        highlight,
        dashed_underline,
        font_family,
        number_format,
        rotation_deg,
        stacked,
        runs,
        ..
    } = command
    else {
        return None;
    };
    if runs.is_empty()
        || rotation_deg.is_some()
        || *stacked
        || number_format.is_some()
        || highlight.is_some()
        || *dashed_underline
        || (has_right_to_left(text) && runs.iter().all(|run| run.bidi_level.is_none()))
    {
        return None;
    }
    let base = TextPiece {
        range: 0..0,
        font_family: font_family.clone(),
        font_size: *font_size,
        bold: *bold,
        italic: *italic,
        underline: *underline,
        underline_style: underline_kind(*underline, *underline_style),
        strike: *strike,
        color: color.clone(),
        baseline: None,
        bidi_level: 0,
    };
    let mut pieces = Vec::new();
    let mut offsets = ByteOffsets::new(text);
    let mut cursor = 0;
    for run in runs {
        let start = offsets.at(run.start).max(cursor);
        let end = offsets.at(run.end);
        if end <= start {
            continue;
        }
        push(&mut pieces, cursor..start, &base);
        push(&mut pieces, start..end, &styled(&base, run));
        cursor = end;
    }
    push(&mut pieces, cursor..text.len(), &base);
    let styled = pieces.iter().any(|piece| !piece.same_style(&base));
    styled.then_some(pieces)
}

/// Where each of the `pieces` of one line begins, `widths` wide, on a line that begins at `left`:
/// next to each other in the order they are seen, which their levels give (UAX #9, rule L2).
pub fn piece_places(pieces: &[TextPiece], widths: &[f32], left: f32) -> Vec<f32> {
    let mut order: Vec<usize> = (0..pieces.len()).collect();
    let highest = pieces.iter().map(|piece| piece.bidi_level).max();
    for level in (1..=highest.unwrap_or(0)).rev() {
        let inside = |index: usize| pieces[index].bidi_level >= level;
        for part in order.chunk_by_mut(|&a, &b| inside(a) == inside(b)) {
            if inside(part[0]) {
                part.reverse();
            }
        }
    }
    let mut places = vec![left; pieces.len()];
    let mut pen = left;
    for index in order {
        places[index] = pen;
        pen += widths[index];
    }
    places
}

/// The pieces of each line a wrapped command paints, split where its lines
/// break; `measure` gives the width of part of a piece's text in its font.
pub fn wrap_run_lines(
    text: &str,
    pieces: &[TextPiece],
    width: f32,
    mut measure: impl FnMut(&TextPiece, &str) -> f32,
) -> Vec<Vec<TextPiece>> {
    wrap_piece_lines(text, pieces, width, |line| {
        line.iter()
            .map(|piece| measure(piece, &text[piece.range.clone()]))
            .sum()
    })
}

/// [`wrap_run_lines`] with `measure` given all pieces of a line, as they stand when it is painted.
#[doc(hidden)]
pub fn wrap_piece_lines(
    text: &str,
    pieces: &[TextPiece],
    width: f32,
    mut measure: impl FnMut(&[TextPiece]) -> f32,
) -> Vec<Vec<TextPiece>> {
    let spans = crate::wrap::wrap_spans(text, width, |span| measure(&within(pieces, span)));
    let lines = spans.into_iter().map(|span| within(pieces, span));
    lines.collect()
}

/// The parts of the pieces that lie in `span`.
fn within(pieces: &[TextPiece], span: Range<usize>) -> Vec<TextPiece> {
    let first = pieces.partition_point(|piece| piece.range.end <= span.start);
    pieces[first..]
        .iter()
        .take_while(|piece| piece.range.start < span.end)
        .map(|piece| TextPiece {
            range: piece.range.start.max(span.start)..piece.range.end.min(span.end),
            ..piece.clone()
        })
        .filter(|piece| !piece.range.is_empty())
        .collect()
}

/// Whether `text` holds a right-to-left letter (Hebrew, Arabic, Syriac,
/// Thaana, N'Ko, Samaritan, Mandaic and their presentation forms) or a
/// control that opens right-to-left text.
pub fn has_right_to_left(text: &str) -> bool {
    text.chars().any(|ch| {
        matches!(
            ch as u32,
            0x0590..=0x08ff
                | 0xfb1d..=0xfdff
                | 0xfe70..=0xfefc
                | 0x1_0800..=0x1_0fff
                | 0x1_e800..=0x1_efff
                | 0x200f
                | 0x202b
                | 0x202e
                | 0x2067
        )
    })
}

/// A cell's source runs as its text command carries them: UTF-16 offsets into
/// `text`, colours resolved by `styles` as the cell font's is. A link cell
/// without a font of its own draws in the link style over the whole cell, so
/// its runs carry no colour or underline. A run keeps its size only when it is
/// a valid Excel font size in points.
pub(crate) fn cell_runs(
    text: &str,
    runs: &[RichRun],
    styles: &Stylesheet,
    use_link_style: bool,
) -> Vec<TextRun> {
    let mut offsets = Utf16Offsets::new(text);
    runs.iter()
        .filter_map(|run| {
            let start = offsets.at(run.start as usize);
            let end = offsets.at(run.end as usize);
            if end <= start {
                return None;
            }
            let style = &run.style;
            let underline = style.underline.filter(|_| !use_link_style);
            Some(TextRun {
                start,
                end,
                font_family: style
                    .name
                    .as_deref()
                    .filter(|name| !name.trim().is_empty())
                    .map(Arc::from),
                font_size: style
                    .size_pt
                    .filter(|size| (1.0..=409.0).contains(size))
                    .map(|size| size as f32),
                bold: style.bold,
                italic: style.italic,
                underline: underline.map(|kind| kind != RunUnderline::None),
                underline_style: underline.and_then(|kind| underline_kind(true, Some(kind))),
                strike: style.strike,
                color: style
                    .color
                    .as_ref()
                    .filter(|_| !use_link_style)
                    .and_then(|color| styles.resolve_color(color))
                    .map(Arc::from),
                baseline: match style.baseline {
                    Some(RunBaseline::Superscript) => Some(TextRunBaseline::Superscript),
                    Some(RunBaseline::Subscript) => Some(TextRunBaseline::Subscript),
                    _ => None,
                },
                bidi_level: None,
            })
        })
        .collect()
}

fn is_right_to_left_letter(character: char) -> bool {
    matches!(bidi_class(character), BidiClass::R | BidiClass::AL)
}

/// Whether the lines of a cell run from right to left: as its reading order says, or as the first
/// character that is no blank does. Text without right-to-left letters never does.
pub(crate) fn reads_right_to_left(reading_order: Option<u32>, text: &str) -> bool {
    match reading_order {
        Some(1) => false,
        Some(2) => has_right_to_left(text),
        _ => text
            .chars()
            .find(|character| !character.is_whitespace())
            .is_some_and(is_right_to_left_letter),
    }
}

/// Whether a text stands at the right of its cell when the cell names no side: its first character
/// that is neither a blank nor a digit is a right-to-left letter.
pub(crate) fn begins_at_the_right(text: &str) -> bool {
    text.chars()
        .find(|character| !character.is_whitespace() && !character.is_numeric())
        .is_some_and(is_right_to_left_letter)
}

/// The runs of a text with a right-to-left character, cut where the writing direction changes on a
/// line that runs from right to left (`rtl`) or not. They then cover all of the text, each with
/// its level; other texts keep `runs`. What is seen as one character, such as a letter with its
/// marks, is in one style and direction, those of its beginning.
pub(crate) fn directed(text: &str, runs: Vec<TextRun>, rtl: bool) -> Vec<TextRun> {
    if runs.is_empty() || !has_right_to_left(text) {
        return runs;
    }
    let line = if rtl { Level::rtl() } else { Level::ltr() };
    let levels = BidiInfo::new(text, Some(line)).levels;
    let mut directed: Vec<TextRun> = Vec::new();
    let mut open = None;
    let (mut next, mut unit) = (0, 0);
    for (byte, character) in text.grapheme_indices(true) {
        while runs.get(next).is_some_and(|run| run.end <= unit) {
            next += 1;
        }
        let own = runs.get(next).filter(|run| run.start <= unit);
        let level = levels[byte].number();
        if open != Some((own.map(|_| next), level)) {
            open = Some((own.map(|_| next), level));
            directed.push(TextRun {
                start: unit,
                bidi_level: Some(level),
                ..own.cloned().unwrap_or_default()
            });
        }
        unit += character.encode_utf16().count() as u32;
        if let Some(run) = directed.last_mut() {
            run.end = unit;
        }
    }
    directed
}

/// The smallest and largest sizes in the text, including any base-sized spans.
pub(crate) fn size_range(size: f32, text: &str, runs: &[TextRun]) -> (f32, f32) {
    let units = text.encode_utf16().count() as u32;
    let mut covered = 0;
    let mut cursor = 0;
    let mut range = None::<(f32, f32)>;
    for run in runs {
        let start = run.start.max(cursor);
        let end = run.end.min(units);
        if end <= start {
            continue;
        }
        covered += end - start;
        cursor = end;
        let own = run.font_size.unwrap_or(size);
        range = Some(range.map_or((own, own), |(smallest, largest)| {
            (smallest.min(own), largest.max(own))
        }));
    }
    let (smallest, largest) = range.unwrap_or((size, size));
    if covered < units {
        (smallest.min(size), largest.max(size))
    } else {
        (smallest, largest)
    }
}

/// UTF-8 byte offsets of one text as UTF-16 code units, read forward from
/// the last offset asked for.
struct Utf16Offsets<'t> {
    text: &'t str,
    byte: usize,
    unit: u32,
}

impl<'t> Utf16Offsets<'t> {
    fn new(text: &'t str) -> Self {
        Self {
            text,
            byte: 0,
            unit: 0,
        }
    }

    /// `byte` in UTF-16 code units; an offset inside a character counts from
    /// that character's start and one past the end from the end.
    fn at(&mut self, byte: usize) -> u32 {
        let mut byte = byte.min(self.text.len());
        while !self.text.is_char_boundary(byte) {
            byte -= 1;
        }
        if byte < self.byte {
            self.byte = 0;
            self.unit = 0;
        }
        let units: usize = self.text[self.byte..byte]
            .chars()
            .map(char::len_utf16)
            .sum();
        self.unit += units as u32;
        self.byte = byte;
        self.unit
    }
}

/// UTF-16 offsets into one text as byte offsets, by the rules of [`TextRun::byte_range`], read
/// forward from the last offset asked for.
struct ByteOffsets<'t> {
    text: &'t str,
    byte: usize,
    unit: u32,
}

impl<'t> ByteOffsets<'t> {
    fn new(text: &'t str) -> Self {
        Self {
            text,
            byte: 0,
            unit: 0,
        }
    }

    fn at(&mut self, unit: u32) -> usize {
        if unit < self.unit {
            self.byte = 0;
            self.unit = 0;
        }
        for character in self.text[self.byte..].chars() {
            let end = self.unit + character.len_utf16() as u32;
            if end > unit {
                break;
            }
            self.unit = end;
            self.byte += character.len_utf8();
        }
        self.byte
    }
}

fn push(pieces: &mut Vec<TextPiece>, range: Range<usize>, style: &TextPiece) {
    if range.is_empty() {
        return;
    }
    if let Some(last) = pieces.last_mut()
        && last.same_style(style)
        && last.bidi_level == style.bidi_level
    {
        last.range.end = range.end;
        return;
    }
    pieces.push(TextPiece {
        range,
        ..style.clone()
    });
}

fn styled(base: &TextPiece, run: &TextRun) -> TextPiece {
    let underline = run.underline.unwrap_or(base.underline);
    TextPiece {
        range: 0..0,
        font_family: run.font_family.clone().or_else(|| base.font_family.clone()),
        font_size: run.font_size.unwrap_or(base.font_size),
        bold: run.bold.unwrap_or(base.bold),
        italic: run.italic.unwrap_or(base.italic),
        underline,
        underline_style: underline_kind(underline, run.underline_style.or(base.underline_style)),
        strike: run.strike.unwrap_or(base.strike),
        color: run.color.clone().unwrap_or_else(|| base.color.clone()),
        baseline: run.baseline,
        bidi_level: run.bidi_level.unwrap_or(0),
    }
}

fn underline_kind(underline: bool, style: Option<RunUnderline>) -> Option<RunUnderline> {
    match style {
        Some(RunUnderline::None | RunUnderline::Single) => None,
        style if underline => style,
        _ => None,
    }
}
