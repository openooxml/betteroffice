//! Wasm-safe text shaping and placement for the XLSX PDF painter.

use std::collections::HashMap;
use std::ops::Range;
use std::sync::Arc;

use ooxml_text::{
    BaseDirection, FontId, FontStore, PathCmd, ShapeDirection, ShapedGlyph, bidi_paragraphs,
    visual_order_for_levels,
};
use skrifa::instance::{LocationRef, Size};
use skrifa::raw::TableProvider;
use skrifa::raw::tables::os2::SelectionFlags;
use skrifa::raw::types::Version16Dot16;
use skrifa::{FontRef, MetadataProvider};
use unicode_segmentation::UnicodeSegmentation;
use xlsx_render::{Align, NumberFormatLayout, Rect as DlRect, TextValign, has_right_to_left};

use crate::fmath;
use crate::geom::{Color, Paint, Path, PathSeg, Point, Rect, Transform};

/// A face's metrics as skrifa reads them, taken once when the face is
/// registered: units per em, ascender, descender, and the underline and
/// strikeout position and thickness when the font has them.
#[derive(Clone, Copy, Debug)]
pub(crate) struct FaceInfo {
    upem: i32,
    ascender: i16,
    descender: i16,
    underline: Option<(i16, i16)>,
    strikeout: Option<(i16, i16)>,
}

impl FaceInfo {
    pub(crate) fn read(bytes: &[u8]) -> Option<Self> {
        let font = FontRef::new(bytes).ok()?;
        let head = font.head().ok()?;
        let maxp = font.maxp().ok()?;
        let usable = (16..=16_384).contains(&head.units_per_em())
            && matches!(head.index_to_loc_format(), 0 | 1)
            && matches!(
                maxp.version(),
                Version16Dot16::VERSION_0_5 | Version16Dot16::VERSION_1_0
            )
            && maxp.num_glyphs() > 0;
        if !usable {
            return None;
        }
        let metrics = font.metrics(Size::unscaled(), LocationRef::default());
        let hhea = font.hhea().ok()?;
        let os2 = font.os2().ok().filter(|os2| {
            let length = match os2.version() {
                0 => 78,
                1 => 86,
                2..=4 => 96,
                5 => 100,
                _ => return false,
            };
            os2.offset_data().len() >= length
        });
        let typographic = os2.as_ref().is_some_and(|os2| {
            os2.version() >= 4
                && os2
                    .fs_selection()
                    .contains(SelectionFlags::USE_TYPO_METRICS)
        });
        // each value falls back on its own: some fonts leave one of the two at zero
        let line = |hhea: i16, typo: Option<i16>, windows: Option<i16>| {
            let hhea = (!typographic && hhea != 0).then_some(hhea);
            let typo = typo.filter(|&value| typographic || value != 0);
            hhea.or(typo).or(windows).unwrap_or(0)
        };
        let ascender = line(
            hhea.ascender().to_i16(),
            os2.as_ref().map(|os2| os2.s_typo_ascender()),
            os2.as_ref().map(|os2| os2.us_win_ascent() as i16),
        );
        let descender = line(
            hhea.descender().to_i16(),
            os2.as_ref().map(|os2| os2.s_typo_descender()),
            os2.as_ref()
                .map(|os2| (os2.us_win_descent() as i16).wrapping_neg()),
        );
        Some(Self {
            upem: i32::from(metrics.units_per_em),
            ascender,
            descender,
            underline: metrics
                .underline
                .map(|decoration| (decoration.offset as i16, decoration.thickness as i16)),
            strikeout: metrics
                .strikeout
                .filter(|_| os2.is_some())
                .map(|decoration| (decoration.offset as i16, decoration.thickness as i16)),
        })
    }
}

/// A face a run draws with: its id in a font store, its metrics, and the
/// glyph cache its outlines go through, which is bound to that store.
#[derive(Clone, Copy)]
pub(crate) struct RunFace<'a> {
    pub(crate) data: &'a std::sync::Arc<[u8]>,
    pub(crate) store: &'a FontStore,
    pub(crate) id: FontId,
    pub(crate) info: FaceInfo,
}

impl RunFace<'_> {
    fn units_per_em(&self) -> i32 {
        self.info.upem
    }

    fn ascender(&self) -> i16 {
        self.info.ascender
    }

    fn descender(&self) -> i16 {
        self.info.descender
    }

    fn underline_metrics(&self) -> Option<(i16, i16)> {
        self.info.underline
    }

    fn strikeout_metrics(&self) -> Option<(i16, i16)> {
        self.info.strikeout
    }
}

pub(crate) struct FontFace {
    pub data: Arc<[u8]>,
    pub bold: bool,
    pub italic: bool,
    pub id: FontId,
    pub info: FaceInfo,
}

/// The faces a workbook's runs draw with, in one store.
#[derive(Default)]
pub struct FontStack {
    pub(crate) store: FontStore,
}

thread_local! {
    static EMBEDDED: EmbeddedFont = EmbeddedFont::new();
}

/// The bundled carlito in a store of its own, one per thread.
struct EmbeddedFont {
    store: FontStore,
    id: FontId,
    info: FaceInfo,
}

impl EmbeddedFont {
    fn new() -> Self {
        let mut store = FontStore::new();
        let id = store
            .register_slice(FONT_BYTES)
            .expect("embedded carlito is a valid font");
        Self {
            store,
            id,
            info: FaceInfo::read(FONT_BYTES).expect("embedded carlito is a valid font"),
        }
    }
}

pub(crate) const ITALIC_SHEAR: f32 = 0.21;
pub(crate) const FONT_BYTES: &[u8] = include_bytes!("../assets/Carlito-Regular.ttf");
pub(crate) const PX_PER_PT: f32 = 96.0 / 72.0;
pub const STACKED_LINE_HEIGHT_RATIO: f32 = 1.2;
const STACKED_ASCENT_RATIO: f32 = 0.8;

pub fn stacked_line_height(font_size_pt: f32) -> f32 {
    font_size_pt * PX_PER_PT * STACKED_LINE_HEIGHT_RATIO
}

fn rotated_available_length(cell: &DlRect, deg: f32, font_size_pt: f32) -> f32 {
    xlsx_render::rotated_available_length(cell.w, cell.h, deg, font_size_pt)
}

/// Runs `paint` with the embedded carlito.
pub(crate) fn with_embedded<R>(paint: impl FnOnce(RunFace<'_>) -> R) -> R {
    EMBEDDED.with(|font| {
        static DATA: std::sync::OnceLock<std::sync::Arc<[u8]>> = std::sync::OnceLock::new();
        paint(RunFace {
            data: DATA.get_or_init(|| FONT_BYTES.into()),
            store: &font.store,
            id: font.id,
            info: font.info,
        })
    })
}

/// advance width in px of `text` at `font_size_pt` with the embedded font.
pub fn measure_text(text: &str, font_size_pt: f32) -> f32 {
    with_embedded(|face| {
        let scale = font_size_pt * PX_PER_PT / face.units_per_em() as f32;
        let glyphs = shape(face, text);
        let total = total_advance(&glyphs);
        total as f32 * scale
    })
}

const MAX_FONT_BYTES: usize = 32 * 1024 * 1024;
const MAX_FONT_FACES: usize = 256;
const MAX_FONT_REGISTRATIONS: usize = 4_096;

#[derive(Default)]
pub struct PdfFonts {
    faces: HashMap<(String, bool, bool), Vec<FontFace>>,
    data: Vec<Arc<[u8]>>,
    registered: Vec<(FontId, FaceInfo)>,
    pub(crate) stack: FontStack,
    registrations: usize,
}

impl PdfFonts {
    pub fn register_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        data: Vec<u8>,
        face_bold: bool,
        face_italic: bool,
    ) -> Result<(), String> {
        if data.len() > MAX_FONT_BYTES {
            return Err(format!("font exceeds {MAX_FONT_BYTES} bytes"));
        }
        self.register_shared_font(family, bold, italic, data.into(), face_bold, face_italic)
    }

    pub fn register_shared_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        data: Arc<[u8]>,
        face_bold: bool,
        face_italic: bool,
    ) -> Result<(), String> {
        if data.len() > MAX_FONT_BYTES {
            return Err(format!("font exceeds {MAX_FONT_BYTES} bytes"));
        }
        let key = (family.trim().to_lowercase(), bold, italic);
        if self.faces.get(&key).is_some_and(|chain| {
            chain.iter().any(|face| {
                (face.bold, face.italic) == (face_bold, face_italic)
                    && (Arc::ptr_eq(&face.data, &data) || face.data == data)
            })
        }) {
            return Ok(());
        }
        if self.registrations >= MAX_FONT_REGISTRATIONS {
            return Err(format!(
                "more than {MAX_FONT_REGISTRATIONS} font registrations"
            ));
        }
        let known = self
            .data
            .iter()
            .position(|known| Arc::ptr_eq(known, &data) || known.as_ref() == data.as_ref());
        let (data, (id, info)) = if let Some(index) = known {
            (Arc::clone(&self.data[index]), self.registered[index])
        } else {
            if self.data.len() >= MAX_FONT_FACES {
                return Err(format!("more than {MAX_FONT_FACES} font faces"));
            }
            let Some(info) = FaceInfo::read(&data) else {
                return Err("invalid raster font".into());
            };
            let id = self
                .stack
                .store
                .register_shared(Arc::clone(&data))
                .map_err(|_| "invalid raster font".to_string())?;
            self.data.push(Arc::clone(&data));
            self.registered.push((id, info));
            (data, (id, info))
        };
        self.faces.entry(key).or_default().push(FontFace {
            data,
            bold: face_bold,
            italic: face_italic,
            id,
            info,
        });
        self.registrations += 1;
        Ok(())
    }

    pub fn face_count(&self) -> usize {
        self.data.len()
    }

    pub fn registration_count(&self) -> usize {
        self.registrations
    }

    #[doc(hidden)]
    pub fn shared_font_data(&self, data: &Arc<[u8]>) -> Option<Arc<[u8]>> {
        self.data
            .iter()
            .find(|known| Arc::ptr_eq(known, data) || known.as_ref() == data.as_ref())
            .map(Arc::clone)
    }

    pub fn print_font_data(&self, family: &str, bold: bool, italic: bool) -> &[u8] {
        self.font_data(family, bold, italic).unwrap_or(FONT_BYTES)
    }

    pub fn font_data(&self, family: &str, bold: bool, italic: bool) -> Option<&[u8]> {
        self.chain(family, bold, italic)
            .first()
            .map(|face| face.data.as_ref())
    }

    /// The width in pixels at which the painter draws `text`.
    pub fn measure(&self, family: &str, bold: bool, italic: bool, text: &str, size: f32) -> f32 {
        measure_text_with_fonts(self.chain(family, bold, italic), &self.stack, text, size)
    }

    pub(crate) fn chain(&self, family: &str, bold: bool, italic: bool) -> &[FontFace] {
        self.faces
            .get(&(family.trim().to_lowercase(), bold, italic))
            .map_or(&[], Vec::as_slice)
    }
}

pub(crate) fn shape(face: RunFace<'_>, text: &str) -> Vec<ShapedGlyph> {
    ooxml_text::shape(face.store, face.id, text, face.units_per_em() as f32, &[])
        .unwrap_or_default()
}

/// [`shape`] for a piece of a line whose writing direction is known.
pub(crate) fn shape_towards(
    face: RunFace<'_>,
    text: &str,
    direction: ShapeDirection,
) -> Vec<ShapedGlyph> {
    let size = face.units_per_em() as f32;
    ooxml_text::shape_with_direction(face.store, face.id, text, size, &[], direction)
        .unwrap_or_default()
}

pub(crate) fn total_advance(glyphs: &[ShapedGlyph]) -> i32 {
    glyphs.iter().fold(0i32, |total, glyph| {
        total.saturating_add(glyph.x_advance as i32)
    })
}

/// The glyph outline in font design units, in our own path type. A letter made
/// bold without a bold face is widened the way the screen widens it; a glyph
/// that cannot be widened falls back to its crisp outline.
pub(crate) fn glyph_path(face: RunFace<'_>, glyph_id: u32, made_bold: bool) -> Option<Path> {
    let glyph_id = u16::try_from(glyph_id).ok()?;
    let outline = face.store.outline_glyph(face.id, glyph_id).ok()?;
    if made_bold && let Some(widened) = ooxml_text::embolden::embolden_glyph_outline(&outline) {
        return Some(path_from_cmds(&widened));
    }
    Some(path_from_cmds(&outline.cmds))
}

pub(crate) fn path_from_cmds(cmds: &[PathCmd]) -> Path {
    let mut segments = Vec::with_capacity(cmds.len());
    for cmd in cmds {
        segments.push(match *cmd {
            PathCmd::MoveTo { x, y } => PathSeg::MoveTo(Point::new(x, y)),
            PathCmd::LineTo { x, y } => PathSeg::LineTo(Point::new(x, y)),
            PathCmd::QuadTo { cx, cy, x, y } => {
                PathSeg::QuadTo(Point::new(cx, cy), Point::new(x, y))
            }
            PathCmd::CubicTo {
                c1x,
                c1y,
                c2x,
                c2y,
                x,
                y,
            } => PathSeg::CubicTo(Point::new(c1x, c1y), Point::new(c2x, c2y), Point::new(x, y)),
            PathCmd::Close => PathSeg::Close,
        });
    }
    Path(segments)
}

#[derive(Clone, Copy)]
#[allow(dead_code)]
pub(crate) struct Rotation {
    pub cos: f32,
    pub sin: f32,
    pub cx: f32,
    pub cy: f32,
    pub ox: f32,
    pub oy: f32,
}

pub(crate) trait TextTarget {
    fn fill_limit(&self) -> usize {
        usize::MAX
    }

    fn fill_limit_exceeded(&mut self) {}

    /// A line of a cell, or a piece of it in its own style, begins.
    fn line_begins(&mut self) {}

    /// Where in its line's text the glyphs that follow begin.
    fn text_starts_at(&mut self, _: usize) {}

    /// Whether a number uses its cell's padding before it turns into `####`.
    fn numbers_use_padding(&self) -> bool {
        false
    }

    fn clipped(&mut self, clip: &DlRect, draw: impl FnOnce(&mut Self, f32, f32));

    fn bar(&mut self, rect: Rect, color: Color, paint: &Paint, transform: Transform);

    fn glyphs<'a>(
        &mut self,
        face: RunFace<'_>,
        run: &TextRun,
        scale: f32,
        paint: &Paint,
        rotation: Option<Rotation>,
        positions: impl Iterator<Item = (&'a ShapedGlyph, f32, f32)>,
    );
}
#[allow(clippy::too_many_arguments)]
fn paint_run(
    target: &mut impl TextTarget,
    face: RunFace<'_>,
    glyphs: &[ShapedGlyph],
    pen: f32,
    run: &TextRun,
    scale: f32,
    paint: &Paint,
    run_width: f32,
    ox: f32,
    oy: f32,
) {
    paint_highlight(target, face, run, pen, run_width, scale, ox, oy);
    let mut x = pen;
    let positions = glyphs.iter().map(|pos| {
        let tx = x + pos.x_offset * scale - ox;
        let ty = run.y - pos.y_offset * scale - oy;
        x += pos.x_advance * scale;
        (pos, tx, ty)
    });
    target.glyphs(face, run, scale, paint, None, positions);
    paint_decorations(target, face, run, pen, run_width, scale, paint, ox, oy);
}

#[allow(clippy::too_many_arguments)]
fn paint_highlight(
    target: &mut impl TextTarget,
    face: RunFace<'_>,
    run: &TextRun,
    pen: f32,
    run_width: f32,
    scale: f32,
    ox: f32,
    oy: f32,
) {
    let Some(color) = run.highlight else {
        return;
    };
    let ascent = face.ascender() as f32 * scale;
    let descent = -face.descender() as f32 * scale;
    let Some(rect) = Rect::from_xywh(
        pen - ox - 2.0,
        run.y - oy - ascent - 1.0,
        run_width + 4.0,
        ascent + descent + 2.0,
    ) else {
        return;
    };
    let mut paint = Paint::default();
    paint.set_color(color);
    target.bar(rect, color, &paint, Transform::identity());
}

/// Where a double underline's second line sits, in font units: one line width and a gap of at
/// least a pixel below the first.
fn second_underline(position: f32, thickness: f32, scale: f32) -> f32 {
    let line = (thickness * scale).max(0.5);
    position - (line + line.max(1.0)) / scale
}

#[allow(clippy::too_many_arguments)]
fn paint_decorations(
    target: &mut impl TextTarget,
    face: RunFace<'_>,
    run: &TextRun,
    pen: f32,
    run_width: f32,
    scale: f32,
    paint: &Paint,
    ox: f32,
    oy: f32,
) {
    if run_width <= 0.0 {
        return;
    }
    let em = face.units_per_em() as f32;
    let mut bar = |center_up: f32, thickness: f32| {
        let h = (thickness * scale).max(0.5);
        let cy = run.y - center_up * scale - oy;
        if let Some(rect) = Rect::from_xywh(pen - ox, cy - h / 2.0, run_width, h) {
            target.bar(rect, run.color, paint, Transform::identity());
        }
    };
    if run.underline {
        let m = face.underline_metrics();
        let pos = m.map(|m| m.0 as f32).unwrap_or(-0.1 * em);
        let thick = m.map(|m| m.1 as f32).unwrap_or(0.05 * em);
        bar(pos, thick);
        if run.double_underline {
            bar(second_underline(pos, thick, scale), thick);
        }
    }
    if run.strike {
        let m = face.strikeout_metrics();
        let pos = m.map(|m| m.0 as f32).unwrap_or(0.26 * em);
        let thick = m.map(|m| m.1 as f32).unwrap_or(0.05 * em);
        bar(pos, thick);
    }
    if run.dashed_underline {
        let m = face.underline_metrics();
        let pos = m.map(|m| m.0 as f32).unwrap_or(-0.1 * em);
        let thick = m.map(|m| m.1 as f32).unwrap_or(0.05 * em);
        let h = (thick * scale).max(0.5);
        let y = run.y - pos * scale - oy - h / 2.0;
        let dash = 3.0_f32.max(h * 2.0);
        let gap = 2.0_f32.max(h);
        let mut x = pen - ox;
        let end = x + run_width;
        while x < end {
            if let Some(rect) = Rect::from_xywh(x, y, dash.min(end - x), h) {
                target.bar(rect, run.color, paint, Transform::identity());
            }
            let next = x + (dash + gap);
            if next == x {
                break;
            }
            x = next;
        }
    }
}
/// Part of a line that one face draws: its text in reading order, its glyphs from left to right.
struct Segment<'a> {
    face: usize,
    start: usize,
    text: &'a str,
    glyphs: Vec<ShapedGlyph>,
}

/// A piece of a line in one face and one writing direction.
struct Piece {
    face: usize,
    text: Range<usize>,
    direction: ShapeDirection,
}

/// The parts of a line from left to right, for a line that starts at the left as on the screen.
fn segments<'a>(
    faces: &[FontFace],
    stack: &FontStack,
    text: &'a str,
    rtl: bool,
) -> Vec<Segment<'a>> {
    let shaped = |face, text: &str, direction| {
        with_face(faces, stack, face, |face| {
            shape_towards(face, text, direction)
        })
    };
    if !rtl && !has_right_to_left(text) {
        let mut start = 0;
        let parts = by_face(faces, stack, text).into_iter();
        return parts
            .map(|(face, text)| {
                let part = Segment {
                    face,
                    start,
                    text,
                    glyphs: shaped(face, text, ShapeDirection::Auto),
                };
                start += text.len();
                part
            })
            .collect();
    }
    let pieces = visual_pieces(faces, stack, text, rtl);
    let mut segments = Vec::new();
    for neighbours in pieces.chunk_by(|a, b| a.face == b.face) {
        for part in text_parts(neighbours) {
            let start = part.iter().map(|piece| piece.text.start).min();
            let start = start.unwrap_or(0);
            let mut glyphs = Vec::new();
            for piece in part {
                let offset = (piece.text.start - start) as u32;
                let shaped = shaped(piece.face, &text[piece.text.clone()], piece.direction);
                glyphs.extend(shaped.into_iter().map(|glyph| ShapedGlyph {
                    cluster: glyph.cluster + offset,
                    ..glyph
                }));
            }
            let length: usize = part.iter().map(|piece| piece.text.len()).sum();
            segments.push(Segment {
                face: part[0].face,
                start,
                text: &text[start..start + length],
                glyphs,
            });
        }
    }
    segments
}

/// Cuts pieces that are neighbours on the line where they are apart in the text.
fn text_parts(pieces: &[Piece]) -> Vec<&[Piece]> {
    let mut reading: Vec<_> = (0..pieces.len()).collect();
    reading.sort_unstable_by_key(|&index| pieces[index].text.start);
    let mut stretch = vec![0; pieces.len()];
    for pair in reading.windows(2) {
        let apart = pieces[pair[0]].text.end != pieces[pair[1]].text.start;
        stretch[pair[1]] = stretch[pair[0]] + usize::from(apart);
    }
    let mut parts = Vec::new();
    let mut rest = pieces;
    for same in stretch.chunk_by(|a, b| a == b) {
        let (part, after) = rest.split_at(same.len());
        parts.push(part);
        rest = after;
    }
    parts
}

fn visual_pieces(faces: &[FontFace], stack: &FontStack, text: &str, rtl: bool) -> Vec<Piece> {
    let mut pieces = Vec::new();
    let base = if rtl {
        BaseDirection::Rtl
    } else {
        BaseDirection::Ltr
    };
    for paragraph in bidi_paragraphs(text, base) {
        let levels: Vec<_> = paragraph.runs.iter().map(|run| run.level).collect();
        for index in visual_order_for_levels(&levels) {
            let run = paragraph.runs[index];
            let direction = if run.is_rtl() {
                ShapeDirection::Rtl
            } else {
                ShapeDirection::Ltr
            };
            let first = pieces.len();
            let mut start = run.start;
            for (face, part) in by_face(faces, stack, &text[run.start..run.end]) {
                let text = start..start + part.len();
                start = text.end;
                pieces.push(Piece {
                    face,
                    text,
                    direction,
                });
            }
            if run.is_rtl() {
                pieces[first..].reverse();
            }
        }
    }
    pieces
}

fn by_face<'a>(faces: &[FontFace], stack: &FontStack, text: &'a str) -> Vec<(usize, &'a str)> {
    let mut segments: Vec<(usize, &str)> = Vec::new();
    let mut start = 0;
    for (offset, cluster) in text.grapheme_indices(true) {
        let index = faces
            .iter()
            .position(|face| {
                cluster.chars().all(|ch| {
                    ch.is_control()
                        || ch.is_whitespace()
                        || matches!(ch as u32, 0x200b..=0x200f | 0xfe00..=0xfe0f)
                        || stack.store.glyph_id(face.id, ch).ok().flatten().is_some()
                })
            })
            .unwrap_or(usize::MAX);
        if let Some((previous, _)) = segments.last()
            && *previous == index
        {
            segments.last_mut().unwrap().1 = &text[start..offset + cluster.len()];
        } else {
            start = offset;
            segments.push((index, &text[offset..offset + cluster.len()]));
        }
    }
    segments
}

/// Runs `paint` with the face at `index` in `faces`, or with the embedded
/// carlito when no face there covers the text.
pub(crate) fn with_face<R>(
    faces: &[FontFace],
    stack: &FontStack,
    index: usize,
    paint: impl FnOnce(RunFace<'_>) -> R,
) -> R {
    match faces.get(index) {
        Some(face) => paint(RunFace {
            data: &face.data,
            store: &stack.store,
            id: face.id,
            info: face.info,
        }),
        None => with_embedded(paint),
    }
}

fn segment_width(face: RunFace<'_>, glyphs: &[ShapedGlyph], size: f32) -> f32 {
    total_advance(glyphs) as f32 * size * PX_PER_PT / face.units_per_em() as f32
}

pub(crate) fn measure_text_with_fonts(
    faces: &[FontFace],
    stack: &FontStack,
    text: &str,
    size: f32,
) -> f32 {
    measure_line(faces, stack, text, size, false)
}

fn measure_line(faces: &[FontFace], stack: &FontStack, text: &str, size: f32, rtl: bool) -> f32 {
    if faces.is_empty() {
        return measure_text(text, size);
    }
    segments(faces, stack, text, rtl)
        .into_iter()
        .map(|segment| {
            with_face(faces, stack, segment.face, |face| {
                segment_width(face, &segment.glyphs, size)
            })
        })
        .sum()
}

/// a single-line text run; `x`/`y` are the align anchor and alphabetic baseline.
#[derive(Clone, Copy)]
pub struct TextRun<'a> {
    pub faces: &'a [FontFace],
    pub stack: &'a FontStack,
    pub x: f32,
    pub y: f32,
    pub text: &'a str,
    pub font_size_pt: f32,
    pub color: Color,
    pub align: Align,
    pub clip: &'a DlRect,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    /// `underline` draws two lines.
    pub double_underline: bool,
    pub strike: bool,
    pub highlight: Option<Color>,
    pub dashed_underline: bool,
    /// The line runs from right to left.
    pub rtl: bool,
}

impl TextRun<'_> {
    /// What `text` measures as a line of this one's fonts and direction, as it is painted.
    pub(crate) fn measure(&self, text: &str) -> f32 {
        measure_line(self.faces, self.stack, text, self.font_size_pt, self.rtl)
    }
}

/// paint one shaped, single-line run, clipped strictly to the run's clip rect.
pub fn paint_text(pixmap: &mut impl TextTarget, run: &TextRun) {
    pixmap.line_begins();
    if run.faces.is_empty() {
        with_embedded(|face| paint_text_face(pixmap, run, &shape(face, run.text), face));
        return;
    }
    let segments = segments(run.faces, run.stack, run.text, run.rtl);
    let advances: Vec<f32> = segments
        .iter()
        .map(|segment| {
            with_face(run.faces, run.stack, segment.face, |face| {
                segment_width(face, &segment.glyphs, run.font_size_pt)
            })
        })
        .collect();
    let width: f32 = advances.iter().sum();
    let mut x = match run.align {
        Align::Left => run.x,
        Align::Center => run.x - width / 2.0,
        Align::Right => run.x - width,
    };
    for (segment, advance) in segments.iter().zip(advances) {
        pixmap.text_starts_at(segment.start);
        let selected = run.faces.get(segment.face);
        let part = TextRun {
            x,
            text: segment.text,
            align: Align::Left,
            bold: run.bold && selected.is_none_or(|face| !face.bold),
            italic: run.italic && selected.is_none_or(|face| !face.italic),
            ..*run
        };
        with_face(run.faces, run.stack, segment.face, |face| {
            paint_text_face(pixmap, &part, &segment.glyphs, face);
        });
        x += advance;
    }
}

fn paint_text_face(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    glyphs: &[ShapedGlyph],
    face: RunFace<'_>,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 {
        return;
    }

    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;

    let total = total_advance(glyphs);
    let pen = match run.align {
        Align::Left => run.x,
        Align::Center => run.x - total as f32 * scale / 2.0,
        Align::Right => run.x - total as f32 * scale,
    };

    let mut paint = Paint::default();
    paint.set_color(run.color);
    paint.anti_alias = true;

    // tiny-skia mask clipping costs O(pixmap) per run; runs inside the clip
    // paint directly, overflowing runs paint into a scratch and blit.
    let ascent = face.ascender() as f32 * scale;
    let descent = face.descender() as f32 * scale;
    let run_width = total as f32 * scale;
    let fully_inside = pen >= run.clip.x
        && pen + run_width <= run.clip.x + run.clip.w
        && run.y - ascent >= run.clip.y
        && run.y - descent <= run.clip.y + run.clip.h;

    if fully_inside {
        paint_run(
            pixmap, face, glyphs, pen, run, scale, &paint, run_width, 0.0, 0.0,
        );
        return;
    }

    pixmap.clipped(run.clip, |scratch, ox, oy| {
        paint_run(
            scratch, face, glyphs, pen, run, scale, &paint, run_width, ox, oy,
        );
    });
}

pub fn paint_rotated_text(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    deg: f32,
    cell: &DlRect,
    valign: TextValign,
    number_format: Option<&NumberFormatLayout>,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 || cell.w <= 0.0 || cell.h <= 0.0 {
        return;
    }
    with_face(run.faces, run.stack, 0, |face| {
        paint_rotated_text_with_face(pixmap, run, deg, cell, valign, number_format, face)
    });
}

fn paint_rotated_text_with_face(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    deg: f32,
    cell: &DlRect,
    valign: TextValign,
    number_format: Option<&NumberFormatLayout>,
    face: RunFace<'_>,
) {
    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;
    let (segments, run_width) = match number_format {
        Some(layout) => {
            let mut effective = layout.clone();
            effective.left = 0.0;
            effective.width = rotated_available_length(cell, deg, run.font_size_pt);
            let mut raw: Vec<(String, f32)> = Vec::new();
            let fits = xlsx_render::number_format::paint_number_format_with_limit(
                run.text,
                &effective,
                run.align,
                None,
                pixmap.fill_limit(),
                |literal| run.measure(literal),
                |literal, x| raw.push((literal.to_owned(), x)),
            );
            if !fits {
                pixmap.fill_limit_exceeded();
                return;
            }
            if raw.is_empty() {
                (vec![(run.text.to_owned(), 0.0)], run.measure(run.text))
            } else {
                let min_x = raw.iter().map(|(_, x)| *x).fold(f32::INFINITY, f32::min);
                let max_x = raw
                    .iter()
                    .map(|(text, x)| x + run.measure(text))
                    .fold(f32::NEG_INFINITY, f32::max);
                let segments = raw
                    .into_iter()
                    .map(|(text, x)| (text, x - min_x))
                    .collect::<Vec<_>>();
                (segments, (max_x - min_x).max(0.0))
            }
        }
        None => (vec![(run.text.to_owned(), 0.0)], run.measure(run.text)),
    };
    let ascent = face.ascender() as f32 * scale;
    let descent = -face.descender() as f32 * scale;
    let line_h = ascent + descent;
    let a = -deg.to_radians();
    let (sin, cos) = fmath::sin_cos(a);
    let bbox_w = (run_width * cos).abs() + (line_h * sin).abs();
    let bbox_h = (run_width * sin).abs() + (line_h * cos).abs();
    let bbox_left = match run.align {
        Align::Left => cell.x,
        Align::Center => cell.x + (cell.w - bbox_w) / 2.0,
        Align::Right => cell.x + cell.w - bbox_w,
    };
    let bbox_top = match valign {
        TextValign::Top => cell.y,
        TextValign::Center => cell.y + (cell.h - bbox_h) / 2.0,
        TextValign::Bottom => cell.y + cell.h - bbox_h,
    };
    let cx = bbox_left + bbox_w / 2.0;
    let cy = bbox_top + bbox_h / 2.0;
    let mut paint = Paint::default();
    paint.set_color(run.color);
    paint.anti_alias = true;
    let center_y_local = (-ascent + descent) / 2.0;
    pixmap.clipped(run.clip, |scratch, ox, oy| {
        let rotation = Rotation {
            cos,
            sin,
            cx,
            cy,
            ox,
            oy,
        };
        if let Some(color) = run.highlight {
            let mut hp = Paint::default();
            hp.set_color(color);
            if let Some(rect) = Rect::from_xywh(
                -run_width / 2.0 - 2.0,
                -ascent - center_y_local - 1.0,
                run_width + 4.0,
                line_h + 2.0,
            ) {
                let transform = Transform::from_row(cos, sin, -sin, cos, cx - ox, cy - oy);
                scratch.bar(rect, color, &hp, transform);
            }
        }
        for (segment, segment_offset) in &segments {
            let mut span_offset = *segment_offset;
            scratch.line_begins();
            for segment in self::segments(run.faces, run.stack, segment, run.rtl) {
                scratch.text_starts_at(segment.start);
                let selected = run.faces.get(segment.face);
                let advance = with_face(run.faces, run.stack, segment.face, |face| {
                    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;
                    let part = TextRun {
                        text: segment.text,
                        bold: run.bold && selected.is_none_or(|face| !face.bold),
                        italic: run.italic && selected.is_none_or(|face| !face.italic),
                        ..*run
                    };
                    let mut pen = 0.0_f32;
                    let positions = segment.glyphs.iter().map(|pos| {
                        let x = span_offset + pen + pos.x_offset * scale - run_width / 2.0;
                        let y = -pos.y_offset * scale - center_y_local;
                        pen += pos.x_advance * scale;
                        (pos, x, y)
                    });
                    scratch.glyphs(face, &part, scale, &paint, Some(rotation), positions);
                    pen
                });
                span_offset += advance;
            }
        }
        if run.underline || run.strike || run.dashed_underline {
            let em = face.units_per_em() as f32;
            let mut bar = |center_up: f32, thickness: f32| {
                let h = (thickness * scale).max(0.5);
                let y_local = -center_up * scale - center_y_local;
                if let Some(rect) =
                    Rect::from_xywh(-run_width / 2.0, y_local - h / 2.0, run_width, h)
                {
                    let transform = Transform::from_row(cos, sin, -sin, cos, cx - ox, cy - oy);
                    scratch.bar(rect, run.color, &paint, transform);
                }
            };
            if run.underline || run.dashed_underline {
                let m = face.underline_metrics();
                let pos = m.map(|m| m.0 as f32).unwrap_or(-0.1 * em);
                let thick = m.map(|m| m.1 as f32).unwrap_or(0.05 * em);
                bar(pos, thick);
                if run.underline && run.double_underline {
                    bar(second_underline(pos, thick, scale), thick);
                }
            }
            if run.strike {
                let m = face.strikeout_metrics();
                bar(
                    m.map(|m| m.0 as f32).unwrap_or(0.26 * em),
                    m.map(|m| m.1 as f32).unwrap_or(0.05 * em),
                );
            }
        }
    });
}

pub fn paint_stacked_text(
    pixmap: &mut impl TextTarget,
    run: &TextRun,
    cell: &DlRect,
    valign: TextValign,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 {
        return;
    }
    let line_h = stacked_line_height(run.font_size_pt);
    let ascent = run.font_size_pt * PX_PER_PT * STACKED_ASCENT_RATIO;
    let count = run.text.graphemes(true).count();
    let total_h = count as f32 * line_h;
    let top = match valign {
        TextValign::Top => cell.y,
        TextValign::Center => cell.y + (cell.h - total_h) / 2.0,
        TextValign::Bottom => cell.y + cell.h - total_h,
    };
    let clip_top = run.clip.y;
    let clip_bottom = run.clip.y + run.clip.h;
    for (i, cluster) in run.text.graphemes(true).enumerate() {
        let line_top = top + i as f32 * line_h;
        if line_top + line_h <= clip_top || line_top >= clip_bottom {
            continue;
        }
        let w = measure_text_with_fonts(run.faces, run.stack, cluster, run.font_size_pt);
        let x = match run.align {
            Align::Left => cell.x,
            Align::Center => cell.x + (cell.w - w) / 2.0,
            Align::Right => cell.x + cell.w - w,
        };
        if x + w <= run.clip.x || x >= run.clip.x + run.clip.w {
            continue;
        }
        let sub = TextRun {
            faces: run.faces,
            stack: run.stack,
            x,
            y: line_top + ascent,
            text: cluster,
            font_size_pt: run.font_size_pt,
            color: run.color,
            align: Align::Left,
            clip: run.clip,
            bold: run.bold,
            italic: run.italic,
            underline: run.underline,
            double_underline: run.double_underline,
            strike: run.strike,
            highlight: run.highlight,
            dashed_underline: run.dashed_underline,
            rtl: false,
        };
        paint_text(pixmap, &sub);
    }
}
