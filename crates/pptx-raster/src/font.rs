//! Glyph rasterization for the pre-shaped runs the display list carries.

use ooxml_text::{FontId, FontStore, PathCmd, shape};
use pptx_render::fitted::fitted_run;
use pptx_render::{PositionedTextLine, PositionedTextRun};
use tiny_skia::{Color, FillRule, Mask, Paint, Path, PathBuilder, Pixmap, Rect, Transform};

use crate::{RenderResources, parse_color};

/// The most points of widened letters that are filled as one shape; letters past it are filled one
/// by one.
const MAX_JOINED_POINTS: usize = 1 << 20;

/// Store-bound glyph outlines reusable across slides.
#[derive(Default)]
pub struct GlyphCache {
    inner: ooxml_raster::GlyphCache,
}

/// Paint one text box's positioned lines. Nothing is shaped here: the layout
/// pass already placed every glyph in slide coordinates.
pub(crate) fn paint_lines(
    pixmap: &mut Pixmap,
    resources: &RenderResources<'_>,
    cache: &mut GlyphCache,
    lines: &[PositionedTextLine],
    transform: Transform,
    clip: Option<&Mask>,
) -> Result<(), String> {
    for line in lines {
        for run in &line.runs {
            paint_run(
                pixmap,
                resources,
                cache,
                run,
                line.baseline,
                transform,
                clip,
            )?;
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn paint_run(
    pixmap: &mut Pixmap,
    resources: &RenderResources<'_>,
    cache: &mut GlyphCache,
    run: &PositionedTextRun,
    baseline: f32,
    transform: Transform,
    clip: Option<&Mask>,
) -> Result<(), String> {
    if !run.font_size_px.is_finite() || run.font_size_px <= 0.0 {
        return Err("run font size must be finite and positive".to_string());
    }
    let color = parse_color(&run.color)?;
    let mut paint = Paint::default();
    paint.set_color(color);
    paint.anti_alias = true;

    let font = FontId::from_u32(run.font_id);
    let synthetic_bold = run.bold && !resources.fonts.face_is_bold(font).unwrap_or(false);
    let glyphs: Box<dyn Iterator<Item = _>> = match fitted_run(resources.fonts, run, baseline) {
        Some(fitted) => Box::new(
            fitted
                .into_iter()
                .map(|g| (g.glyph_id, g.x, g.y, g.stretch)),
        ),
        None => Box::new(
            run.glyphs
                .iter()
                .map(|g| (g.glyph_id, g.x + g.x_offset, g.y_offset, 1.0)),
        ),
    };
    // Widened letters reach into each other, which shows in a translucent color.
    let mut as_one = (synthetic_bold && color.alpha() < 1.0).then(PathBuilder::new);
    let mut points = 0;
    for (glyph_id, x, y, stretch) in glyphs {
        if !x.is_finite() || !y.is_finite() {
            return Err("glyph position must be finite".to_string());
        }
        let fit = Transform::from_row(stretch, 0.0, 0.0, 1.0, x - x * stretch, 0.0);
        if let Some(as_one) = &mut as_one {
            let cached = cached_glyph(cache, resources.fonts, font, glyph_id, true)?;
            if let Some(path) = cached
                .bold_path
                .as_ref()
                .filter(|path| joins(path, &mut points))
            {
                let scale = run.font_size_px / cached.upem;
                let place = fit.pre_concat(Transform::from_row(scale, 0.0, 0.0, -scale, x, y));
                if let Some(path) = path.clone().transform(place) {
                    as_one.push_path(&path);
                }
                continue;
            }
        }
        paint_glyph(
            pixmap,
            resources.fonts,
            cache,
            font,
            glyph_id,
            run.font_size_px,
            x,
            y,
            synthetic_bold,
            &paint,
            transform.pre_concat(fit),
            clip,
        )?;
    }
    if let Some(path) = as_one.and_then(PathBuilder::finish) {
        pixmap.fill_path(&path, &paint, FillRule::Winding, transform, clip);
    }

    if run.underline {
        paint_underline(
            pixmap,
            run,
            baseline - run.baseline_offset_px,
            &paint,
            transform,
            clip,
        );
    }
    let strike_y = baseline - run.baseline_offset_px - run.font_size_px * 0.3;
    let thickness = 1.0_f32.max(run.font_size_px * 0.05);
    let offsets: &[f32] = match run.strike.as_deref() {
        Some("sngStrike") => &[0.0],
        Some("dblStrike") => &[-thickness, thickness],
        _ => &[],
    };
    for offset in offsets {
        if let Some(rect) = Rect::from_xywh(run.x, strike_y + offset, run.width, thickness) {
            pixmap.fill_rect(rect, &paint, transform, clip);
        }
    }
    Ok(())
}

/// Whether `path` still fits into the one shape, which has `points` so far.
fn joins(path: &Path, points: &mut usize) -> bool {
    let joined = points.saturating_add(path.points().len());
    let fits = joined <= MAX_JOINED_POINTS;
    if fits {
        *points = joined;
    }
    fits
}

/// The underline geometry the canvas backend draws, so raster and browser
/// underline at the same offset and weight.
fn paint_underline(
    pixmap: &mut Pixmap,
    run: &PositionedTextRun,
    baseline: f32,
    paint: &Paint<'_>,
    transform: Transform,
    clip: Option<&Mask>,
) {
    let Some(rect) = Rect::from_xywh(
        run.x,
        baseline + run.font_size_px * 0.08,
        run.width,
        1.0_f32.max(run.font_size_px * 0.05),
    ) else {
        return;
    };
    pixmap.fill_rect(rect, paint, transform, clip);
}

/// Shape and centre one short label inside `rect`, for the fallback boxes the
/// layout pass emits in place of tables and empty placeholders.
#[allow(clippy::too_many_arguments)]
pub(crate) fn paint_centered_label(
    pixmap: &mut Pixmap,
    fonts: &FontStore,
    cache: &mut GlyphCache,
    font: FontId,
    label: &str,
    size_px: f32,
    color: Color,
    rect: Rect,
    transform: Transform,
    clip: Option<&Mask>,
) -> Result<(), String> {
    let glyphs = shape(fonts, font, label, size_px, &[]).map_err(|error| error.to_string())?;
    let width: f32 = glyphs.iter().map(|glyph| glyph.x_advance).sum();
    let metrics = fonts.metrics(font).map_err(|error| error.to_string())?;
    let upem = f32::from(metrics.units_per_em);
    if upem <= 0.0 {
        return Err("font has no units per em".to_string());
    }
    let ascent = f32::from(metrics.hhea_ascender) / upem * size_px;
    let descent = f32::from(metrics.hhea_descender) / upem * size_px;
    let baseline = rect.y() + rect.height() / 2.0 + (ascent + descent) / 2.0;

    let mut paint = Paint::default();
    paint.set_color(color);
    paint.anti_alias = true;

    let mut pen = rect.x() + (rect.width() - width) / 2.0;
    for glyph in &glyphs {
        paint_glyph(
            pixmap,
            fonts,
            cache,
            font,
            glyph.glyph_id,
            size_px,
            pen + glyph.x_offset,
            baseline - glyph.y_offset,
            false,
            &paint,
            transform,
            clip,
        )?;
        pen += glyph.x_advance;
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn paint_glyph(
    pixmap: &mut Pixmap,
    fonts: &FontStore,
    cache: &mut GlyphCache,
    font: FontId,
    glyph_id: u32,
    size_px: f32,
    x: f32,
    y: f32,
    synthetic_bold: bool,
    paint: &Paint<'_>,
    transform: Transform,
    clip: Option<&Mask>,
) -> Result<(), String> {
    let cached = cached_glyph(cache, fonts, font, glyph_id, synthetic_bold)?;
    let Some(path) = outline(cached, synthetic_bold) else {
        return Ok(());
    };
    let scale = size_px / cached.upem;
    ooxml_raster::fill_glyph(pixmap, path, scale, x, y, transform, paint, clip);
    Ok(())
}

fn outline(cached: &ooxml_raster::CachedGlyph, synthetic_bold: bool) -> Option<&Path> {
    let bold = cached.bold_path.as_ref().filter(|_| synthetic_bold);
    bold.or(cached.path.as_ref())
}

fn cached_glyph<'a>(
    cache: &'a mut GlyphCache,
    fonts: &FontStore,
    font: FontId,
    glyph_id: u32,
    synthetic_bold: bool,
) -> Result<&'a ooxml_raster::CachedGlyph, String> {
    let outline_id = || {
        u16::try_from(glyph_id)
            .map_err(|_| format!("glyph id {glyph_id} exceeds the font outline range"))
    };
    if synthetic_bold {
        cache
            .inner
            .lookup_emboldened(fonts, font, glyph_id, outline_id, outline_path)
    } else {
        cache
            .inner
            .lookup(fonts, font, glyph_id, outline_id, outline_path)
    }
}

fn outline_path(commands: &[PathCmd]) -> Result<Option<Path>, String> {
    Ok(ooxml_raster::outline_path(commands))
}

#[cfg(test)]
mod tests {
    use super::*;

    const CARLITO: &[u8] = include_bytes!("../tests/assets/Carlito-Regular.ttf");
    const CARLITO_BOLD: &[u8] = include_bytes!("../../../packages/fonts/assets/Carlito-Bold.ttf");

    #[test]
    fn a_glyph_cache_is_bound_to_the_store_that_filled_it() {
        let mut first = FontStore::new();
        let font = first.register(CARLITO.to_vec()).expect("register");
        let mut cache = GlyphCache::default();
        let glyph = first.glyph_id(font, 'A').expect("lookup").expect("covered");
        cached_glyph(&mut cache, &first, font, u32::from(glyph), false).expect("fill");

        let mut second = FontStore::new();
        let other = second.register(CARLITO.to_vec()).expect("register");
        let error = cached_glyph(&mut cache, &second, other, u32::from(glyph), false)
            .expect_err("refuse a foreign store");
        assert!(error.contains("bound to another font store"), "{error}");
    }

    #[test]
    fn bold_without_a_bold_face_paints_more_ink_in_the_same_place() {
        let black = |font, bold| painted_run(font, bold, "#000000", 1.0);
        let (plain, bold) = (black(CARLITO, false), black(CARLITO, true));
        let (plain_ink, bold_ink) = (ink(&plain), ink(&bold));
        assert!(
            bold_ink.len() * 100 >= plain_ink.len() * 112,
            "bold paints {} pixels, plain paints {}",
            bold_ink.len(),
            plain_ink.len()
        );
        // The outlines grow by one pixel at this size.
        for column in 0..plain.width() {
            let near = |ink: &[(u32, u32)]| ink.iter().any(|&(x, _)| x.abs_diff(column) <= 2);
            if bold_ink.iter().any(|&(x, _)| x == column) {
                assert!(near(&plain_ink), "ink away from its letter at {column}");
            }
        }
        assert_eq!(black(CARLITO_BOLD, true), black(CARLITO_BOLD, false));
    }

    #[test]
    fn translucent_bold_letters_that_touch_are_one_shape() {
        let touching = painted_run(CARLITO, true, "#00000080", 0.65);
        let darkest = touching.pixels().iter().map(|pixel| pixel.alpha()).max();
        assert_eq!(darkest, Some(128));
        let solid = painted_run(CARLITO, true, "#000000", 0.65);
        let apart = ink(&painted_run(CARLITO, true, "#000000", 1.0)).len();
        assert!(ink(&solid).len() < apart, "the letters do not touch");
        assert_eq!(ink(&touching).len(), ink(&solid).len());
    }

    #[test]
    fn letters_past_the_limit_are_not_joined() {
        let square = PathBuilder::from_rect(Rect::from_xywh(0.0, 0.0, 10.0, 10.0).unwrap());
        let mut points = MAX_JOINED_POINTS - square.points().len();
        assert!(joins(&square, &mut points));
        assert!(!joins(&square, &mut points));
        assert_eq!(points, MAX_JOINED_POINTS);
    }

    fn ink(pixmap: &Pixmap) -> Vec<(u32, u32)> {
        let pixels = pixmap.pixels().iter().zip(0..);
        pixels
            .filter(|(pixel, _)| pixel.alpha() > 0)
            .map(|(_, at)| (at % pixmap.width(), at / pixmap.width()))
            .collect()
    }

    fn painted_run(font_bytes: &[u8], bold: bool, color: &str, spacing: f32) -> Pixmap {
        let mut fonts = FontStore::new();
        let font = fonts.register(font_bytes.to_vec()).expect("register");
        let text = "HHHH";
        let size_px = 64.0;
        let shaped = shape(&fonts, font, text, size_px, &[]).expect("shape");
        let mut pen = 4.0;
        let mut glyphs = Vec::new();
        for (index, glyph) in shaped.iter().enumerate() {
            glyphs.push(pptx_render::PositionedGlyph {
                glyph_id: glyph.glyph_id,
                cluster: index as u32,
                x: pen,
                advance: glyph.x_advance * spacing,
                x_offset: glyph.x_offset,
                y_offset: 52.0,
            });
            pen += glyph.x_advance * spacing;
        }
        let width = pen - 4.0;
        let run = PositionedTextRun {
            text: text.to_owned(),
            start: 0,
            end: 4,
            x: 4.0,
            width,
            font_id: font.to_u32(),
            font_family: "Carlito".into(),
            font_size_px: size_px,
            bold,
            italic: false,
            underline: false,
            strike: None,
            color: color.into(),
            letter_spacing_px: 0.0,
            baseline_offset_px: 0.0,
            kerning: true,
            glyphs,
        };
        let line = PositionedTextLine {
            column_offset: 0.0,
            x: 0.0,
            y: 0.0,
            width,
            height: 64.0,
            baseline: 52.0,
            start: 0,
            end: 4,
            runs: vec![run],
            caret_stops: Vec::new(),
        };
        let images = std::collections::HashMap::new();
        let resources = RenderResources::new(&fonts, &images);
        let mut cache = GlyphCache::default();
        let mut pixmap = Pixmap::new(220, 80).expect("pixmap");
        paint_lines(
            &mut pixmap,
            &resources,
            &mut cache,
            &[line],
            Transform::identity(),
            None,
        )
        .expect("paint");
        pixmap
    }
}

#[cfg(test)]
mod shared_helper_tests {
    use super::*;

    #[test]
    fn outline_keeps_empty_and_undrawable_results() {
        assert!(outline_path(&[]).unwrap().is_none());
        assert!(
            outline_path(&[PathCmd::MoveTo { x: 0.0, y: 0.0 }])
                .unwrap()
                .is_none()
        );
    }
}
