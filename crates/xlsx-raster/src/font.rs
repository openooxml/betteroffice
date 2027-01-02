//! embedded font stack: shapes and rasterizes single-line text runs with a
//! bundled carlito regular (metric-compatible with calibri). deterministic.

use std::cell::RefCell;

use ooxml_raster::{CachedGlyph, GlyphCache};
use ooxml_text::embolden::EMBOLDEN_EM_PER_SIDE;
use ooxml_text::shape::{ShapeContext, shape_in_context};
use ooxml_text::{FontId, FontStore, ShapeDirection, ShapedGlyph};
use skrifa::instance::{LocationRef, Size};
use skrifa::raw::TableProvider;
use skrifa::raw::tables::os2::SelectionFlags;
use skrifa::raw::types::Version16Dot16;
use skrifa::{FontRef, MetadataProvider};
use tiny_skia::{Color, FillRule, IntRect, Paint, Pixmap, Rect, Transform};

use unicode_segmentation::UnicodeSegmentation;
use xlsx_render::{Align, NumberFormatLayout, Rect as DlRect, TextValign};

use crate::fmath;

pub(crate) const ITALIC_SHEAR: f32 = 0.21;
/// How far aside a letter that cannot be widened is painted a second time.
const BOLD_ASIDE_PX: f32 = 0.35;

pub(crate) const FONT_BYTES: &[u8] = include_bytes!("../assets/Carlito-Regular.ttf");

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
    #[cfg(feature = "pdf")]
    pub(crate) data: &'a std::sync::Arc<[u8]>,
    pub(crate) store: &'a FontStore,
    pub(crate) id: FontId,
    pub(crate) info: FaceInfo,
    pub(crate) cache: &'a RefCell<GlyphCache>,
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

thread_local! {
    static EMBEDDED: EmbeddedFont = EmbeddedFont::new();
}

/// The bundled carlito in a store of its own, one per thread.
struct EmbeddedFont {
    store: FontStore,
    id: FontId,
    info: FaceInfo,
    cache: RefCell<GlyphCache>,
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
            cache: RefCell::new(GlyphCache::default()),
        }
    }
}

/// Runs `paint` with the embedded carlito.
pub(crate) fn with_embedded<R>(paint: impl FnOnce(RunFace<'_>) -> R) -> R {
    EMBEDDED.with(|font| {
        #[cfg(feature = "pdf")]
        static DATA: std::sync::OnceLock<std::sync::Arc<[u8]>> = std::sync::OnceLock::new();
        paint(RunFace {
            #[cfg(feature = "pdf")]
            data: DATA.get_or_init(|| FONT_BYTES.into()),
            store: &font.store,
            id: font.id,
            info: font.info,
            cache: &font.cache,
        })
    })
}

pub(crate) const PX_PER_PT: f32 = 96.0 / 72.0;
pub const STACKED_LINE_HEIGHT_RATIO: f32 = 1.2;
const STACKED_ASCENT_RATIO: f32 = 0.8;

pub fn stacked_line_height(font_size_pt: f32) -> f32 {
    font_size_pt * PX_PER_PT * STACKED_LINE_HEIGHT_RATIO
}

fn rotated_available_length(cell: &DlRect, deg: f32, font_size_pt: f32) -> f32 {
    xlsx_render::rotated_available_length(cell.w, cell.h, deg, font_size_pt)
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

#[cfg(test)]
thread_local! {
    static FULL_SCRATCH: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

fn text_scratch(target: &Pixmap, clip: &DlRect) -> Option<(Pixmap, f32, f32)> {
    let ox = clip.x.floor();
    let oy = clip.y.floor();
    let sw = ((clip.x + clip.w).ceil() - ox).max(1.0) as u32;
    let sh = ((clip.y + clip.h).ceil() - oy).max(1.0) as u32;
    #[cfg(test)]
    if FULL_SCRATCH.get() {
        return Some((Pixmap::new(sw, sh)?, ox, oy));
    }

    // Intersect the integer blit, including its one-pixel minimum.
    let rect = IntRect::from_xywh(ox as i32, oy as i32, sw, sh)?;
    let left = rect.left().max(0);
    let top = rect.top().max(0);
    let right = rect.right().min(target.width() as i32);
    let bottom = rect.bottom().min(target.height() as i32);
    let visible = IntRect::from_ltrb(left, top, right, bottom)?;

    // tiny-skia splits curves at surface edges. Keep a margin around visible
    // pixels within a fixed memory budget, even for thin strips.
    let long = visible.width().max(visible.height());
    let pad = (262_144 / long).min(512) as i32;
    let x = rect.left().max(left - pad);
    let y = rect.top().max(top - pad);
    let right = rect.right().min(right.saturating_add(pad));
    let bottom = rect.bottom().min(bottom.saturating_add(pad));
    let bounds = IntRect::from_ltrb(x, y, right, bottom)?;
    let scratch = Pixmap::new(bounds.width(), bounds.height())?;
    let ox = if x == rect.left() { ox } else { x as f32 };
    let oy = if y == rect.top() { oy } else { y as f32 };
    Some((scratch, ox, oy))
}

#[cfg(not(feature = "fonts"))]
/// a single-line text run; `x`/`y` are the align anchor and alphabetic baseline.
pub struct TextRun<'a> {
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
}
#[cfg(not(feature = "fonts"))]
/// paint one shaped, single-line run, clipped strictly to the run's clip rect.
pub fn paint_text(pixmap: &mut Pixmap, run: &TextRun) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 {
        return;
    }
    with_embedded(|face| paint_text_with_face(pixmap, run, face));
}

#[cfg(not(feature = "fonts"))]
fn paint_text_with_face(pixmap: &mut Pixmap, run: &TextRun, face: RunFace<'_>) {
    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;
    let glyphs = shape(face, run.text);

    let total = total_advance(&glyphs);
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
    // Made bold, the outlines reach past the letters' own box.
    let reach = if run.bold {
        run.font_size_pt * PX_PER_PT * EMBOLDEN_EM_PER_SIDE
    } else {
        0.0
    };
    let fully_inside = pen - reach >= run.clip.x
        && pen + run_width + reach <= run.clip.x + run.clip.w
        && run.y - ascent - reach >= run.clip.y
        && run.y - descent + reach <= run.clip.y + run.clip.h;

    if fully_inside {
        paint_run(
            pixmap, face, &glyphs, pen, run, scale, &paint, run_width, 0.0, 0.0,
        );
        return;
    }

    let Some((mut scratch, ox, oy)) = text_scratch(pixmap, run.clip) else {
        return;
    };
    paint_run(
        &mut scratch,
        face,
        &glyphs,
        pen,
        run,
        scale,
        &paint,
        run_width,
        ox,
        oy,
    );
    pixmap.draw_pixmap(
        ox as i32,
        oy as i32,
        scratch.as_ref(),
        &tiny_skia::PixmapPaint::default(),
        Transform::identity(),
        None,
    );
}

#[derive(Clone, Copy)]
pub(crate) struct Rotation {
    pub cos: f32,
    pub sin: f32,
    pub cx: f32,
    pub cy: f32,
    pub ox: f32,
    pub oy: f32,
}

pub(crate) trait TextTarget {
    #[cfg(feature = "fonts")]
    fn fill_limit(&self) -> usize {
        usize::MAX
    }

    #[cfg(feature = "fonts")]
    fn fill_limit_exceeded(&mut self) {}

    /// A line of a cell, or a piece of it in its own style, begins.
    #[cfg(feature = "fonts")]
    fn line_begins(&mut self) {}

    /// Where in its line's text the glyphs that follow begin.
    #[cfg(feature = "fonts")]
    fn text_starts_at(&mut self, _: usize) {}

    /// Whether a number uses its cell's padding before it turns into `####`.
    #[cfg(feature = "fonts")]
    fn numbers_use_padding(&self) -> bool {
        false
    }

    #[cfg(feature = "fonts")]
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

impl TextTarget for Pixmap {
    #[cfg(feature = "fonts")]
    fn clipped(&mut self, clip: &DlRect, draw: impl FnOnce(&mut Self, f32, f32)) {
        let Some((mut scratch, ox, oy)) = text_scratch(self, clip) else {
            return;
        };
        draw(&mut scratch, ox, oy);
        self.draw_pixmap(
            ox as i32,
            oy as i32,
            scratch.as_ref(),
            &tiny_skia::PixmapPaint::default(),
            Transform::identity(),
            None,
        );
    }

    fn bar(&mut self, rect: Rect, _: Color, paint: &Paint, transform: Transform) {
        self.fill_rect(rect, paint, transform, None);
    }

    fn glyphs<'a>(
        &mut self,
        face: RunFace<'_>,
        run: &TextRun,
        scale: f32,
        paint: &Paint,
        rotation: Option<Rotation>,
        positions: impl Iterator<Item = (&'a ShapedGlyph, f32, f32)>,
    ) {
        let shear = if run.italic {
            ITALIC_SHEAR * scale
        } else {
            0.0
        };
        let mut cache = face.cache.borrow_mut();
        for (pos, x, y) in positions {
            let Some((path, aside)) = glyph_path(face, &mut cache, pos.glyph_id, run.bold) else {
                continue;
            };
            let transform = match rotation {
                None => Transform::from_row(scale, 0.0, shear, -scale, x, y),
                Some(t) => Transform::from_row(
                    t.cos * scale,
                    t.sin * scale,
                    t.cos * shear + t.sin * scale,
                    t.sin * shear - t.cos * scale,
                    t.cos * x - t.sin * y + t.cx - t.ox,
                    t.sin * x + t.cos * y + t.cy - t.oy,
                ),
            };
            self.fill_path(path, paint, FillRule::Winding, transform, None);
            if aside > 0.0 {
                let (cos, sin) = rotation.map_or((1.0, 0.0), |t| (t.cos, t.sin));
                let second = transform.post_translate(cos * aside, sin * aside);
                self.fill_path(path, paint, FillRule::Winding, second, None);
            }
        }
    }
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
#[cfg(not(feature = "fonts"))]
pub fn paint_rotated_text(
    pixmap: &mut Pixmap,
    run: &TextRun,
    deg: f32,
    cell: &DlRect,
    valign: TextValign,
    number_format: Option<&NumberFormatLayout>,
) {
    if run.clip.w <= 0.0 || run.clip.h <= 0.0 || cell.w <= 0.0 || cell.h <= 0.0 {
        return;
    }
    with_embedded(|face| {
        paint_rotated_text_with_face(pixmap, run, deg, cell, valign, number_format, face)
    });
}

#[cfg(not(feature = "fonts"))]
fn paint_rotated_text_with_face(
    pixmap: &mut Pixmap,
    run: &TextRun,
    deg: f32,
    cell: &DlRect,
    valign: TextValign,
    number_format: Option<&NumberFormatLayout>,
    face: RunFace<'_>,
) {
    let Some((mut scratch, ox, oy)) = text_scratch(pixmap, run.clip) else {
        return;
    };
    let scale = run.font_size_pt * PX_PER_PT / face.units_per_em() as f32;
    let (segments, run_width) = match number_format {
        Some(layout) => {
            let mut effective = layout.clone();
            effective.left = 0.0;
            effective.width = rotated_available_length(cell, deg, run.font_size_pt);
            let mut raw: Vec<(String, f32)> = Vec::new();
            xlsx_render::paint_number_format(
                run.text,
                &effective,
                run.align,
                |literal| measure_text(literal, run.font_size_pt),
                |literal, x| raw.push((literal.to_owned(), x)),
            );
            if raw.is_empty() {
                (
                    vec![(run.text.to_owned(), 0.0)],
                    measure_text(run.text, run.font_size_pt),
                )
            } else {
                let min_x = raw.iter().map(|(_, x)| *x).fold(f32::INFINITY, f32::min);
                let max_x = raw
                    .iter()
                    .map(|(text, x)| x + measure_text(text, run.font_size_pt))
                    .fold(f32::NEG_INFINITY, f32::max);
                let segments = raw
                    .into_iter()
                    .map(|(text, x)| (text, x - min_x))
                    .collect::<Vec<_>>();
                (segments, (max_x - min_x).max(0.0))
            }
        }
        None => (
            vec![(run.text.to_owned(), 0.0)],
            measure_text(run.text, run.font_size_pt),
        ),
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
            scratch.fill_rect(rect, &hp, transform, None);
        }
    }
    let shear = if run.italic {
        ITALIC_SHEAR * scale
    } else {
        0.0
    };
    let mut cache = face.cache.borrow_mut();
    for (segment, segment_offset) in &segments {
        let glyphs = shape(face, segment);
        let mut pen = 0.0_f32;
        for pos in &glyphs {
            if let Some((path, aside)) = glyph_path(face, &mut cache, pos.glyph_id, run.bold) {
                let tx0 = segment_offset + pen + pos.x_offset * scale - run_width / 2.0;
                let ty0 = -pos.y_offset * scale - center_y_local;
                let e = cos * tx0 - sin * ty0 + cx - ox;
                let f = sin * tx0 + cos * ty0 + cy - oy;
                let transform = Transform::from_row(
                    cos * scale,
                    sin * scale,
                    cos * shear + sin * scale,
                    sin * shear - cos * scale,
                    e,
                    f,
                );
                scratch.fill_path(path, &paint, FillRule::Winding, transform, None);
                if aside > 0.0 {
                    let second = transform.post_translate(cos * aside, sin * aside);
                    scratch.fill_path(path, &paint, FillRule::Winding, second, None);
                }
            }
            pen += pos.x_advance * scale;
        }
    }
    drop(cache);
    if run.underline || run.strike || run.dashed_underline {
        let em = face.units_per_em() as f32;
        let mut bar = |center_up: f32, thickness: f32| {
            let h = (thickness * scale).max(0.5);
            let y_local = -center_up * scale - center_y_local;
            if let Some(rect) = Rect::from_xywh(-run_width / 2.0, y_local - h / 2.0, run_width, h) {
                let transform = Transform::from_row(cos, sin, -sin, cos, cx - ox, cy - oy);
                scratch.fill_rect(rect, &paint, transform, None);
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
    pixmap.draw_pixmap(
        ox as i32,
        oy as i32,
        scratch.as_ref(),
        &tiny_skia::PixmapPaint::default(),
        Transform::identity(),
        None,
    );
}
#[cfg(not(feature = "fonts"))]
pub fn paint_stacked_text(pixmap: &mut Pixmap, run: &TextRun, cell: &DlRect, valign: TextValign) {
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
        let w = measure_text(cluster, run.font_size_pt);
        let x = match run.align {
            Align::Left => cell.x,
            Align::Center => cell.x + (cell.w - w) / 2.0,
            Align::Right => cell.x + cell.w - w,
        };
        if x + w <= run.clip.x || x >= run.clip.x + run.clip.w {
            continue;
        }
        let sub = TextRun {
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
        };
        paint_text(pixmap, &sub);
    }
}

/// `text` shaped at the face's units per em, so advances and offsets come
/// back as exact font units.
pub(crate) fn shape(face: RunFace<'_>, text: &str) -> Vec<ShapedGlyph> {
    shape_towards(face, text, ShapeDirection::Auto, ShapeContext::default())
}

/// [`shape`] for a piece of a line whose writing direction is known, and the letters it joins with.
pub(crate) fn shape_towards(
    face: RunFace<'_>,
    text: &str,
    direction: ShapeDirection,
    around: ShapeContext<'_>,
) -> Vec<ShapedGlyph> {
    let (store, size) = (face.store, face.units_per_em() as f32);
    shape_in_context(store, face.id, text, size, &[], direction, None, around).unwrap_or_default()
}

/// The summed advances of `glyphs`, in font units, added as integers.
pub(crate) fn total_advance(glyphs: &[ShapedGlyph]) -> i32 {
    glyphs.iter().fold(0i32, |total, glyph| {
        total.saturating_add(glyph.x_advance as i32)
    })
}

/// The outline of `glyph_id`, built once per face and kept in the cache.
pub(crate) fn glyph_path<'a>(
    face: RunFace<'_>,
    cache: &'a mut GlyphCache,
    glyph_id: u32,
    made_bold: bool,
) -> Option<(&'a tiny_skia::Path, f32)> {
    let cached = if made_bold {
        cache.lookup_emboldened(
            face.store,
            face.id,
            glyph_id,
            || u16::try_from(glyph_id).map_err(|error| error.to_string()),
            |cmds| Ok(ooxml_raster::outline_path(cmds)),
        )
    } else {
        cache.lookup(
            face.store,
            face.id,
            glyph_id,
            || u16::try_from(glyph_id).map_err(|error| error.to_string()),
            |cmds| Ok(ooxml_raster::outline_path(cmds)),
        )
    }
    .ok()?;
    ink(cached, made_bold)
}

/// The outline a letter is filled with, and how far aside it is filled once more.
fn ink(cached: &CachedGlyph, made_bold: bool) -> Option<(&tiny_skia::Path, f32)> {
    match &cached.bold_path {
        Some(widened) if made_bold => Some((widened, 0.0)),
        _ => {
            let aside = if made_bold { BOLD_ASIDE_PX } else { 0.0 };
            cached.path.as_ref().map(|path| (path, aside))
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dashed_underline_stops_when_the_step_rounds_to_zero() {
        let clip = DlRect {
            x: -512.0,
            y: 0.0,
            w: 592.0,
            h: 16.0,
        };
        let mut pixels = Pixmap::new(80, 16).unwrap();
        for x in [-134_217_984.0, -134_218_496.0] {
            let run = TextRun {
                #[cfg(feature = "fonts")]
                faces: &[],
                #[cfg(feature = "fonts")]
                stack: &FontStack::default(),
                x,
                y: 12.0,
                text: "                ",
                font_size_pt: 11.0,
                color: Color::BLACK,
                align: Align::Left,
                clip: &clip,
                bold: false,
                italic: false,
                underline: false,
                double_underline: false,
                strike: false,
                highlight: None,
                dashed_underline: true,
                #[cfg(feature = "fonts")]
                rtl: false,
            };
            paint_text(&mut pixels, &run);
        }
        assert!(pixels.data().iter().all(|&byte| byte == 0));
    }

    #[test]
    fn wide_clips_preserve_highlight_and_underline_pixels() {
        let cell = DlRect {
            x: 8.25,
            y: 4.5,
            w: 72.0,
            h: 40.0,
        };
        for rotated in [false, true] {
            let render = |w| {
                let clip = DlRect { w, ..cell };
                let run = TextRun {
                    #[cfg(feature = "fonts")]
                    faces: &[],
                    #[cfg(feature = "fonts")]
                    stack: &FontStack::default(),
                    x: 8.25,
                    y: 15.75,
                    text: "Merged",
                    font_size_pt: 16.0,
                    color: Color::BLACK,
                    align: Align::Left,
                    clip: &clip,
                    bold: false,
                    italic: false,
                    underline: true,
                    double_underline: false,
                    strike: false,
                    highlight: Some(Color::from_rgba8(252, 216, 32, 127)),
                    dashed_underline: false,
                    #[cfg(feature = "fonts")]
                    rtl: false,
                };
                let mut pixels = Pixmap::new(80, 48).unwrap();
                if rotated {
                    paint_rotated_text(&mut pixels, &run, 30.0, &cell, TextValign::Top, None);
                } else {
                    paint_text(&mut pixels, &run);
                }
                pixels
            };
            let narrow = render(1_000.0);
            let wide = render(10_000.0);
            assert!(narrow.data().iter().any(|&byte| byte != 0));
            assert!(narrow.data() == wide.data(), "rotated={rotated}");
        }
    }

    #[test]
    fn text_pixels_match_full_scratch() {
        #[cfg(feature = "fonts")]
        let fonts = {
            let mut fonts = crate::RasterFonts::default();
            fonts
                .register_font("Carlito", false, false, FONT_BYTES.to_vec(), false, false)
                .unwrap();
            fonts
        };
        #[cfg(feature = "fonts")]
        let (faces, stack) = fonts.chain_with_stack("Carlito", false, false);

        let mut seed = 0x7d92_40e6_u32;
        let mut next = || {
            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            seed >> 8
        };
        for i in 0..256 {
            let (x, y, w, h) = match i {
                0 => (-12.5, -8.25, 2300.0, 3000.0),
                1 => (f32::NAN, 0.0, 36.0, 40.0),
                2 => (4.25, 0.0, f32::NAN, 25.0),
                3 => (f32::INFINITY, 0.0, 24.0, 20.0),
                4 => (0.0, f32::NEG_INFINITY, 24.0, 20.0),
                5 => (f32::MAX, 0.0, 24.0, 20.0),
                6 => (-50.25, -2.0, 50.25, 30.0),
                7 => (0.0, -21.75, 38.0, 22.0),
                8 => (-511.75, -257.25, 640.0, 350.0),
                _ => (
                    (next() % 560) as f32 / 4.0 - 48.0,
                    (next() % 360) as f32 / 4.0 - 32.0,
                    (next() % 1600 + 1) as f32 / 4.0,
                    (next() % 1000 + 1) as f32 / 4.0,
                ),
            };
            let clip = DlRect { x, y, w, h };
            let cell = DlRect {
                x: (next() % 160) as f32 / 4.0 - 18.0,
                y: (next() % 96) as f32 / 4.0 - 12.0,
                w: 70.5,
                h: 49.25,
            };
            let flags = next();
            let run = TextRun {
                #[cfg(feature = "fonts")]
                faces,
                #[cfg(feature = "fonts")]
                stack,
                x: (next() % 320) as f32 / 4.0,
                y: (next() % 216) as f32 / 4.0,
                text: ["AV", "gyp", "A B", "office"][i % 4],
                font_size_pt: (next() % 64 + 24) as f32 / 4.0,
                color: Color::from_rgba8(33, 72, 131, 197),
                align: [Align::Left, Align::Center, Align::Right][i % 3],
                clip: &clip,
                bold: flags & 1 != 0,
                italic: flags & 2 != 0,
                underline: flags & 4 != 0,
                double_underline: flags & 8 != 0,
                strike: flags & 16 != 0,
                highlight: (flags & 32 != 0).then_some(Color::from_rgba8(252, 216, 32, 127)),
                dashed_underline: flags & 64 != 0,
                #[cfg(feature = "fonts")]
                rtl: false,
            };
            let valign = [TextValign::Top, TextValign::Center, TextValign::Bottom][i / 3 % 3];
            let angle = [-34.5, 45.0, 90.0][i / 9 % 3];
            check_text_pixels((80, 48), &run, &cell, angle, valign, false);
        }

        for (size, w, h, x, y) in [
            ((80, 48), 800.0, 48.0, -12.25, 52.5),
            ((1664, 20), 1664.0, 700.0, 1612.25, 32.5),
            ((3, 900), 700.0, 900.0, -32.25, 912.5),
            ((65_537, 1), 65_537.0, 4.0, 8.25, 32.5),
        ] {
            let clip = DlRect {
                x: 0.0,
                y: 0.0,
                w,
                h,
            };
            let cell = DlRect {
                x,
                y: y - 72.0,
                w: 70.5,
                h: 96.0,
            };
            let run = TextRun {
                #[cfg(feature = "fonts")]
                faces,
                #[cfg(feature = "fonts")]
                stack,
                x,
                y,
                text: "O",
                font_size_pt: 72.0,
                color: Color::BLACK,
                align: Align::Left,
                clip: &clip,
                bold: false,
                italic: false,
                underline: true,
                double_underline: false,
                strike: false,
                highlight: None,
                dashed_underline: false,
                #[cfg(feature = "fonts")]
                rtl: false,
            };
            check_text_pixels(size, &run, &cell, 45.0, TextValign::Top, false);
        }

        for (x, y) in [(-2000.25, 0.0), (0.0, -1980.5), (-2000.25, -1980.5)] {
            let clip = DlRect {
                x,
                y,
                w: 84.0 - x,
                h: 50.0 - y,
            };
            let cell = DlRect {
                x: 16.25,
                y: 28.5,
                w: 64.0,
                h: 48.0,
            };
            let run = TextRun {
                #[cfg(feature = "fonts")]
                faces,
                #[cfg(feature = "fonts")]
                stack,
                x: cell.x,
                y: 60.5,
                text: "H",
                font_size_pt: 30.0,
                color: Color::BLACK,
                align: Align::Left,
                clip: &clip,
                bold: false,
                italic: false,
                underline: true,
                double_underline: false,
                strike: false,
                highlight: None,
                dashed_underline: false,
                #[cfg(feature = "fonts")]
                rtl: false,
            };
            check_text_pixels((80, 48), &run, &cell, 90.0, TextValign::Top, true);
        }
    }

    fn check_text_pixels(
        (width, height): (u32, u32),
        run: &TextRun,
        cell: &DlRect,
        angle: f32,
        valign: TextValign,
        expect_ink: bool,
    ) {
        let clip = run.clip;
        let DlRect { x, y, w, h } = *clip;
        let ox = x.floor();
        let oy = y.floor();
        let sw = ((x + w).ceil() - ox).max(1.0) as u32;
        let sh = ((y + h).ceil() - oy).max(1.0) as u32;
        let full_blit = IntRect::from_xywh(ox as i32, oy as i32, sw, sh);
        for mode in 0..3 {
            let render = |full| {
                FULL_SCRATCH.set(full);
                let mut pixels = Pixmap::new(width, height).unwrap();
                pixels.fill(Color::WHITE);
                match mode {
                    0 => paint_text(&mut pixels, run),
                    1 => paint_rotated_text(&mut pixels, run, angle, cell, valign, None),
                    _ => paint_stacked_text(&mut pixels, run, cell, valign),
                }
                pixels
            };
            let expected = full_blit.as_ref().map(|_| render(true));
            let actual = render(false);
            if expect_ink {
                assert!(
                    actual.data().iter().any(|&byte| byte != 255),
                    "blank {width}x{height} mode {mode} {clip:?}"
                );
            }
            let matches = match expected {
                Some(pixels) => pixels.data() == actual.data(),
                None => actual.data().iter().all(|&byte| byte == 255),
            };
            assert!(matches, "{width}x{height} mode {mode} {clip:?}");
        }
    }

    #[test]
    fn measure_is_positive_and_scales() {
        let small = measure_text("Hello", 11.0);
        let big = measure_text("Hello", 22.0);
        assert!(small > 0.0);
        assert!((big - small * 2.0).abs() < 0.01);
    }

    #[test]
    fn empty_string_has_zero_width() {
        assert_eq!(measure_text("", 11.0), 0.0);
    }

    #[test]
    fn wider_text_measures_wider() {
        assert!(measure_text("mmmm", 11.0) > measure_text("ii", 11.0));
    }

    const TEXTS: [&str; 9] = [
        "",
        "Hello, world!",
        "   ",
        "AV To ffi office",
        "e\u{301} A\u{30a}",
        "مرحبا بالعالم",
        "אבג 123",
        "中文",
        "1,234.50 $ (12%)",
    ];
    const SIZES: [f32; 8] = [-11.0, -0.0, 0.0, 1.0, 8.5, 11.0, 22.0, 72.0];

    /// The bundled font's shaped advance sums, in font units, for `TEXTS`.
    const ADVANCES: [i32; 9] = [0, 10704, 1389, 11816, 2667, 12919, 6691, 2076, 14002];

    /// The shared stack shapes the bundled font to these advance sums.
    #[test]
    fn shaped_advances_are_pinned() {
        with_embedded(|face| {
            let totals: Vec<i32> = TEXTS
                .iter()
                .map(|text| total_advance(&shape(face, text)))
                .collect();
            assert_eq!(totals, ADVANCES);
        });
    }

    /// The shared stack scales the shaped advances by this formula, bit for
    /// bit, including a run long enough to overflow an f32 sum of font units.
    #[test]
    fn measure_text_matches_the_shaped_advances() {
        let long = "a".repeat(32_767);
        with_embedded(|face| {
            for text in TEXTS.iter().copied().chain(std::iter::once(long.as_str())) {
                let total = total_advance(&shape(face, text));
                for size in SIZES {
                    let expected = total as f32 * (size * PX_PER_PT / face.units_per_em() as f32);
                    assert_eq!(
                        measure_text(text, size).to_bits(),
                        expected.to_bits(),
                        "{text:?} at {size}pt"
                    );
                }
            }
        });
    }

    /// The metrics taken at registration are the bundled Carlito's own:
    /// 2048 upem, hhea 1950/-550, post underline -103/194, OS/2 strikeout
    /// 512/134.
    #[test]
    fn face_info_matches_the_font() {
        with_embedded(|font| {
            assert_eq!(font.units_per_em(), 2048);
            assert_eq!(font.ascender(), 1950);
            assert_eq!(font.descender(), -550);
            assert_eq!(font.underline_metrics(), Some((-103, 194)));
            assert_eq!(font.strikeout_metrics(), Some((512, 134)));
        });
    }

    /// `FONT_BYTES` with one 16-bit field of a table replaced.
    fn patched(edits: &[(&[u8; 4], usize, u16)]) -> Vec<u8> {
        let mut bytes = FONT_BYTES.to_vec();
        for &(tag, at, value) in edits {
            let entry = (12..bytes.len())
                .step_by(16)
                .find(|&entry| &bytes[entry..entry + 4] == tag)
                .unwrap();
            let start = u32::from_be_bytes(bytes[entry + 8..entry + 12].try_into().unwrap());
            let at = start as usize + at;
            bytes[at..at + 2].copy_from_slice(&value.to_be_bytes());
        }
        bytes
    }

    #[test]
    fn fonts_without_a_usable_em_or_glyph_count_are_refused() {
        for edit in [
            (b"head", 18, 0),
            (b"head", 18, 16_385),
            (b"head", 50, 2),
            (b"maxp", 2, 1),
            (b"maxp", 4, 0),
        ] {
            assert!(FaceInfo::read(&patched(&[edit])).is_none());
        }
    }

    /// `hhea` holds the ascender at 4 and the descender at 6; `OS/2` holds its
    /// version at 0, `fsSelection` at 62, the typographic pair at 68 and 70 and
    /// the Windows pair at 74 and 76.
    #[test]
    fn line_metrics_keep_their_sign_and_fall_back_one_by_one() {
        let line = |edits: &[(&[u8; 4], usize, u16)]| {
            let info = FaceInfo::read(&patched(edits)).unwrap();
            (info.ascender, info.descender)
        };
        let typo = [(b"OS/2", 68, 1500), (b"OS/2", 70, -400i16 as u16)];
        let windows = [(b"OS/2", 74, 1700), (b"OS/2", 76, 600)];
        let tables: Vec<_> = typo.iter().chain(&windows).copied().collect();
        let with = |more: &[(&'static [u8; 4], usize, u16)]| line(&[&tables[..], more].concat());
        assert_eq!(with(&[]), (1950, -550));
        assert_eq!(with(&[(b"hhea", 6, 0)]), (1950, -400));
        assert_eq!(with(&[(b"hhea", 6, 0), (b"OS/2", 70, 0)]), (1950, -600));
        assert_eq!(with(&[(b"hhea", 6, 200)]), (1950, 200));
        let flag = (b"OS/2", 62, 1 << 7);
        assert_eq!(with(&[flag, (b"OS/2", 0, 4)]), (1500, -400));
        assert_eq!(with(&[flag, (b"OS/2", 0, 3)]), (1950, -550));
        assert_eq!(with(&[(b"hhea", 6, 0), (b"OS/2", 0, 6)]), (1950, 0));
    }

    #[test]
    fn a_letter_that_cannot_be_widened_is_painted_a_second_time_aside() {
        with_embedded(|font| {
            let glyph = shape(font, "a")[0].glyph_id;
            let built = std::cell::Cell::new(0);
            let cached = |cache: &mut GlyphCache, refuses: bool| {
                built.set(0);
                let build = |cmds: &[ooxml_text::PathCmd]| {
                    built.set(built.get() + 1);
                    match refuses && built.get() == 2 {
                        true => Err("too large".to_owned()),
                        false => Ok(ooxml_raster::outline_path(cmds)),
                    }
                };
                let cached =
                    cache.lookup_emboldened(font.store, font.id, glyph, || Ok(glyph as u16), build);
                let cached = cached.unwrap();
                let (path, aside) = ink(cached, true).unwrap();
                (Some(path) == cached.path.as_ref(), aside)
            };
            let widened = cached(&mut GlyphCache::default(), false);
            assert_eq!(widened, (false, 0.0));
            let refused = cached(&mut GlyphCache::default(), true);
            assert_eq!(refused, (true, BOLD_ASIDE_PX));
        });
    }

    /// A glyph's outline is built once and then served from the cache.
    #[test]
    fn glyph_outlines_are_cached() {
        with_embedded(|font| {
            let glyphs = shape(font, "aa");
            let mut cache = font.cache.borrow_mut();
            let first = glyph_path(font, &mut cache, glyphs[0].glyph_id, false)
                .map(|(path, _)| path.clone());
            let again = glyph_path(font, &mut cache, glyphs[1].glyph_id, false)
                .map(|(path, _)| path.clone());
            assert!(first.is_some());
            assert_eq!(first, again);
        });
    }

    /// Through a registered face, the bundled-font path measures the same
    /// advances the embedded face does on the same bytes.
    #[cfg(feature = "fonts")]
    #[test]
    fn measure_with_registered_faces_matches_the_embedded_font() {
        let mut fonts = crate::RasterFonts::default();
        fonts
            .register_font("Carlito", false, false, FONT_BYTES.to_vec(), false, false)
            .unwrap();
        let (faces, stack) = fonts.chain_with_stack("Carlito", false, false);
        for text in [
            "Hello, world!",
            "AV To ffi office",
            "e\u{301} A\u{30a}",
            "1,234.50 $ (12%)",
        ] {
            let mut total = 0;
            with_embedded(|face| total = total_advance(&shape(face, text)));
            for size in SIZES {
                let expected = total as f32 * size * PX_PER_PT / 2048.0;
                assert_eq!(
                    measure_text_with_fonts(faces, stack, text, size).to_bits(),
                    expected.to_bits(),
                    "{text:?} at {size}pt"
                );
            }
        }
    }
}

#[cfg(feature = "fonts")]
#[path = "font_native.rs"]
mod native;
#[cfg(feature = "fonts")]
pub use native::FontStack;
#[cfg(feature = "fonts")]
pub(crate) use native::{FontFace, InLine, measure_piece, measure_text_with_fonts, paint_piece};
#[cfg(feature = "fonts")]
pub use native::{TextRun, paint_rotated_text, paint_stacked_text, paint_text};
