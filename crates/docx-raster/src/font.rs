//! Shared-store glyph rasterization.

use std::collections::BTreeMap;

use docx_layout::display_list::{ClipRect, GlyphRunPrimitive, TextRunPrimitive};
use docx_layout::text_placement::{
    FontSpecCache, PlacementEvent, PlacementGlyph, PreparedGlyphRun, PreparedText, place_glyph_run,
    place_text,
};
use ooxml_text::{FontId, FontStore, PathCmd, SYNTHETIC_ITALIC_SHEAR, shape};
use tiny_skia::{Color, FillRule, Mask, Paint, Path, PathBuilder, Pixmap, Rect, Transform};

use crate::shadow::{self, Shadow, TextShadow};
use crate::{
    FRect, PageBudget, RenderResources, color_with_opacity, mask_bytes, number_f32,
    primitive_visual_transform, skip_effect,
};

/// Widens a text shadow's scratch rect so synthetic-italic shear overhang is not clipped.
fn italic_shadow_rect(rect: FRect, size: f32) -> FRect {
    let left = size * 0.4 * SYNTHETIC_ITALIC_SHEAR;
    let right = size * SYNTHETIC_ITALIC_SHEAR;
    FRect {
        x: rect.x - left,
        y: rect.y,
        w: rect.w + left + right,
        h: rect.h,
    }
}

/// Measures one font run in pixels.
pub fn measure_text(
    fonts: &FontStore,
    font: FontId,
    text: &str,
    size_px: f32,
) -> Result<f32, String> {
    if !size_px.is_finite() || size_px <= 0.0 {
        return Err("font size must be finite and positive".to_string());
    }
    let glyphs = shape(fonts, font, text, size_px, &[]).map_err(|error| error.to_string())?;
    Ok(glyphs.iter().map(|glyph| glyph.x_advance).sum())
}

/// Store-bound glyph outlines reusable across pages.
#[derive(Default)]
pub struct GlyphCache {
    inner: ooxml_raster::GlyphCache,
}

pub(crate) struct PaintContext<'a, 'b> {
    pub pixmap: &'a mut Pixmap,
    pub resources: &'a RenderResources<'b>,
    pub cache: &'a mut GlyphCache,
    pub specs: &'a mut FontSpecCache,
    pub budget: &'a mut PageBudget,
    pub base_transform: Transform,
    pub mask: Option<&'a Mask>,
    pub retained_mask_bytes: u64,
    pub opacity: f32,
    pub skipped: &'a mut BTreeMap<String, usize>,
}

impl<'a, 'b> PaintContext<'a, 'b> {
    fn reborrow_with_mask<'c>(&'c mut self, mask: &'c Mask) -> PaintContext<'c, 'b> {
        PaintContext {
            pixmap: self.pixmap,
            resources: self.resources,
            cache: self.cache,
            specs: self.specs,
            budget: self.budget,
            base_transform: self.base_transform,
            mask: Some(mask),
            retained_mask_bytes: self.retained_mask_bytes,
            opacity: self.opacity,
            skipped: self.skipped,
        }
    }

    /// The same resources, painting into `surface` without a clip.
    fn on_surface<'c>(&'c mut self, surface: &'c mut Pixmap) -> PaintContext<'c, 'b> {
        PaintContext {
            pixmap: surface,
            resources: self.resources,
            cache: self.cache,
            specs: self.specs,
            budget: self.budget,
            base_transform: self.base_transform,
            mask: None,
            retained_mask_bytes: self.retained_mask_bytes,
            opacity: self.opacity,
            skipped: self.skipped,
        }
    }

    /// Paints `shadow` under what `draw` paints, by running `draw` once into a
    /// scratch surface around `rect` (in `transform`'s space).
    fn paint_shadow(
        &mut self,
        shadow: Option<Shadow>,
        rect: FRect,
        transform: Transform,
        draw: impl FnOnce(&mut PaintContext<'_, 'b>, Transform) -> Result<(), String>,
    ) -> Result<(), String> {
        let Some(shadow) = shadow else {
            return Ok(());
        };
        let Some(bounds) = Rect::from_xywh(rect.x, rect.y, rect.w.max(1.0), rect.h.max(1.0))
            .and_then(|rect| rect.transform(transform))
        else {
            return Ok(());
        };
        let page = (self.pixmap.width(), self.pixmap.height());
        let clip = self
            .mask
            .map_or(0, |mask| mask_bytes(mask.width(), mask.height()));
        let retained = self.retained_mask_bytes.saturating_add(clip);
        let Some(mut surface) =
            shadow::shadow_surface(page, bounds, &shadow, self.budget, retained)?
        else {
            return Ok(());
        };
        let offset = surface.offset;
        draw(
            &mut self.on_surface(&mut surface.pixmap),
            offset.pre_concat(transform),
        )?;
        shadow::composite_shadow(self.pixmap, self.mask, surface, &shadow);
        Ok(())
    }
}

pub(crate) fn paint_text(
    context: &mut PaintContext<'_, '_>,
    run: &TextRunPrimitive,
) -> Result<(), String> {
    let mask = paint_clip_mask(context, run.paint_clip.as_ref())?;
    if let Some(mask) = &mask {
        paint_text_core(&mut context.reborrow_with_mask(mask), run)
    } else {
        paint_text_core(context, run)
    }
}

fn paint_text_core(
    context: &mut PaintContext<'_, '_>,
    run: &TextRunPrimitive,
) -> Result<(), String> {
    skip_text_effects(
        context.skipped,
        "text",
        run.text_outline,
        run.emphasis_mark.is_some(),
        run.text_effect.is_some(),
        run.attrs.modern_effects.is_some(),
    );
    if run.text.is_empty() {
        return Ok(());
    }
    let parsed = context.specs.font(&run.font)?;
    let rect = text_rect(run, parsed.size())?;
    let visual = primitive_visual_transform(
        rect,
        run.rotation_deg.as_ref(),
        run.horizontal_scale.as_ref(),
    )?;
    let transform = context.base_transform.pre_concat(visual);
    let color = color_with_opacity(&run.color, context.opacity)?;
    let prepared = PreparedText::new(run, &parsed, |event| {
        charge_placement(context.budget, event)
    })?;
    let resources = context.resources;
    let draw = |context: &mut PaintContext<'_, '_>, transform: Transform| {
        let mut painter = PlacementPainter::new(context, color, transform);
        place_text(&prepared, resources.fonts, resources.font_chains, |event| {
            painter.emit(event)
        })
    };
    if prepared.is_leader() {
        return draw(context, transform);
    }
    let shadow = drawn_text_shadow(
        context.skipped,
        "text",
        run.text_shadow.as_deref(),
        parsed.size(),
    );
    let shadow_rect = if parsed.italic() {
        italic_shadow_rect(rect, parsed.size())
    } else {
        rect
    };
    context.paint_shadow(shadow, shadow_rect, transform, draw)?;
    draw(context, transform)
}

/// The shadow a `textShadow` value draws, counting a value no backend draws yet.
fn drawn_text_shadow(
    skipped: &mut BTreeMap<String, usize>,
    primitive: &str,
    value: Option<&str>,
    size: f32,
) -> Option<Shadow> {
    match shadow::text_shadow(value, size) {
        TextShadow::Drawn(shadow) => Some(shadow),
        TextShadow::Undrawn => {
            skip_effect(skipped, &format!("{primitive}.textShadow"));
            None
        }
        TextShadow::None => None,
    }
}

/// Counts the text effects this backend leaves out; the web canvas draws them.
fn skip_text_effects(
    skipped: &mut BTreeMap<String, usize>,
    primitive: &str,
    outline: bool,
    emphasis_mark: bool,
    text_effect: bool,
    modern_effects: bool,
) {
    for (present, field) in [
        (outline, "textOutline"),
        (emphasis_mark, "emphasisMark"),
        (text_effect, "textEffect"),
        (modern_effects, "modernEffects"),
    ] {
        if present {
            skip_effect(skipped, &format!("{primitive}.{field}"));
        }
    }
}

pub(crate) fn paint_glyph_run(
    context: &mut PaintContext<'_, '_>,
    run: &GlyphRunPrimitive,
) -> Result<(), String> {
    let mask = paint_clip_mask(context, run.paint_clip.as_ref())?;
    if let Some(mask) = &mask {
        paint_glyph_run_core(&mut context.reborrow_with_mask(mask), run)
    } else {
        paint_glyph_run_core(context, run)
    }
}

fn paint_glyph_run_core(
    context: &mut PaintContext<'_, '_>,
    run: &GlyphRunPrimitive,
) -> Result<(), String> {
    skip_text_effects(
        context.skipped,
        "glyphRun",
        run.text_outline,
        run.emphasis_mark.is_some(),
        run.text_effect.is_some(),
        run.attrs.modern_effects.is_some(),
    );
    if run.attrs.leader_glyphs.is_some() {
        skip_effect(context.skipped, "glyphRun.leaderGlyphs");
    }
    let Some(prepared) =
        PreparedGlyphRun::new(run, |event| charge_placement(context.budget, event))?
    else {
        return Ok(());
    };
    let rect = glyph_rect(run)?;
    let visual = primitive_visual_transform(
        rect,
        run.rotation_deg.as_ref(),
        run.horizontal_scale.as_ref(),
    )?;
    let transform = context.base_transform.pre_concat(visual);
    let color = color_with_opacity(&run.color, context.opacity)?;
    let draw = |context: &mut PaintContext<'_, '_>, transform: Transform| {
        let mut painter = PlacementPainter::new(context, color, transform);
        place_glyph_run(&prepared, |event| painter.emit(event))
    };
    let shadow = drawn_text_shadow(
        context.skipped,
        "glyphRun",
        run.text_shadow.as_deref(),
        run.size as f32,
    );
    let shadow_rect = if run.synthetic_italic {
        italic_shadow_rect(rect, run.size as f32)
    } else {
        rect
    };
    context.paint_shadow(shadow, shadow_rect, transform, draw)?;
    draw(context, transform)
}

fn paint_clip_mask(
    context: &mut PaintContext<'_, '_>,
    clip: Option<&ClipRect>,
) -> Result<Option<Mask>, String> {
    let Some(clip) = clip else {
        return Ok(None);
    };
    debug_assert!(context.base_transform.kx == 0.0 && context.base_transform.ky == 0.0);
    let width = context.pixmap.width();
    let height = context.pixmap.height();
    let bytes = mask_bytes(width, height);
    context
        .budget
        .charge_masks(context.retained_mask_bytes.saturating_add(bytes))?;
    let mut mask =
        Mask::new(width, height).ok_or_else(|| "invalid text paint mask size".to_string())?;
    let x = clip.x.as_ref().map(number_f32).transpose()?.unwrap_or(0.0);
    let slot_width = clip
        .w
        .as_ref()
        .map(number_f32)
        .transpose()?
        .unwrap_or(0.0)
        .max(0.0);
    let scale = f64::from(context.base_transform.sx);
    let offset = f64::from(context.base_transform.tx);
    let left = (f64::from(x) * scale + offset).clamp(0.0, f64::from(width));
    let right =
        ((f64::from(x) + f64::from(slot_width)) * scale + offset).clamp(0.0, f64::from(width));
    if right > left {
        let rect = Rect::from_xywh(left as f32, 0.0, (right - left) as f32, height as f32)
            .ok_or_else(|| "invalid text paint clip rectangle".to_string())?;
        mask.fill_path(
            &PathBuilder::from_rect(rect),
            FillRule::Winding,
            true,
            Transform::identity(),
        );
    }
    if let Some(outer) = context.mask {
        for (value, clip) in mask.data_mut().iter_mut().zip(outer.data()) {
            *value = ((u16::from(*value) * u16::from(*clip) + 127) / 255) as u8;
        }
    }
    Ok(Some(mask))
}

fn charge_placement(budget: &mut PageBudget, event: PlacementEvent<'_>) -> Result<(), String> {
    if let PlacementEvent::Charge(glyphs) = event {
        budget.charge_glyphs(glyphs)?;
    }
    Ok(())
}

#[derive(Clone, Copy)]
struct SegmentStyle {
    font: FontId,
    size: f32,
    synthetic_bold: bool,
    synthetic_italic: bool,
}

struct PlacementPainter<'a, 'b, 'c> {
    context: &'a mut PaintContext<'b, 'c>,
    paint: Paint<'static>,
    transform: Transform,
    segment: Option<SegmentStyle>,
}

impl<'a, 'b, 'c> PlacementPainter<'a, 'b, 'c> {
    fn new(context: &'a mut PaintContext<'b, 'c>, color: Color, transform: Transform) -> Self {
        let mut paint = Paint::default();
        paint.set_color(color);
        paint.anti_alias = true;
        Self {
            context,
            paint,
            transform,
            segment: None,
        }
    }

    fn emit(&mut self, event: PlacementEvent<'_>) -> Result<(), String> {
        match event {
            PlacementEvent::Charge(glyphs) => self.context.budget.charge_glyphs(glyphs),
            PlacementEvent::LeaderFill(fill) => {
                self.paint
                    .set_color(color_with_opacity(fill, self.context.opacity)?);
                Ok(())
            }
            PlacementEvent::Segment(segment) => {
                self.segment = Some(SegmentStyle {
                    font: segment.font,
                    size: segment.size,
                    synthetic_bold: segment.synthetic_bold,
                    synthetic_italic: segment.skew,
                });
                Ok(())
            }
            PlacementEvent::Glyph(glyph) => {
                let style = self
                    .segment
                    .ok_or_else(|| "glyph placement requires a segment".to_string())?;
                paint_placed_glyph(self.context, style, &glyph, &self.paint, self.transform)
            }
        }
    }
}

fn paint_placed_glyph(
    context: &mut PaintContext<'_, '_>,
    style: SegmentStyle,
    glyph: &PlacementGlyph,
    paint: &Paint<'_>,
    transform: Transform,
) -> Result<(), String> {
    let cached = cached_glyph(
        context.cache,
        context.resources.fonts,
        style.font,
        glyph.id,
        style.synthetic_bold,
    )?;
    let path = if style.synthetic_bold {
        cached.bold_path.as_ref().or(cached.path.as_ref())
    } else {
        cached.path.as_ref()
    };
    let Some(path) = path else {
        return Ok(());
    };
    let scale = style.size / cached.upem;
    let x = checked_coordinate(glyph.x, "glyph x")?;
    let y = checked_coordinate(glyph.y, "glyph y")?;
    let transform = if style.synthetic_italic {
        transform.pre_concat(Transform::from_row(
            1.0,
            0.0,
            -SYNTHETIC_ITALIC_SHEAR,
            1.0,
            SYNTHETIC_ITALIC_SHEAR * y,
            0.0,
        ))
    } else {
        transform
    };
    ooxml_raster::fill_glyph(
        context.pixmap,
        path,
        scale,
        x,
        y,
        transform,
        paint,
        context.mask,
    );
    Ok(())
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
    if commands.is_empty() {
        return Ok(None);
    }
    ooxml_raster::outline_path(commands)
        .map(Some)
        .ok_or_else(|| "glyph outline has no drawable commands".to_string())
}

fn text_rect(run: &TextRunPrimitive, size: f32) -> Result<FRect, String> {
    Ok(FRect {
        x: number_f32(&run.x)?,
        y: number_f32(&run.baseline_y)? - size * 0.8,
        w: number_f32(&run.width)?.max(0.0),
        h: size * 1.2,
    })
}

fn glyph_rect(run: &GlyphRunPrimitive) -> Result<FRect, String> {
    let first = run
        .glyphs
        .first()
        .ok_or_else(|| "glyph run is empty".to_string())?;
    let mut left = f32::INFINITY;
    let mut right = f32::NEG_INFINITY;
    for glyph in &run.glyphs {
        let x = f64_to_f32(glyph.x, "glyph x")?;
        let advance = f64_to_f32(glyph.advance, "glyph advance")?;
        left = left.min(x);
        right = right.max(x + advance);
    }
    let size = run.size as f32;
    Ok(FRect {
        x: left,
        y: f64_to_f32(first.y, "glyph y")? - size * 0.8,
        w: (right - left).max(0.0),
        h: size * 1.2,
    })
}

fn f64_to_f32(value: f64, field: &str) -> Result<f32, String> {
    checked_coordinate(value as f32, field)
}

fn checked_coordinate(value: f32, field: &str) -> Result<f32, String> {
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| format!("{field} is outside the raster coordinate range"))
}

#[cfg(test)]
mod shared_helper_tests {
    use super::*;

    #[test]
    fn outline_keeps_empty_and_undrawable_results() {
        assert!(outline_path(&[]).unwrap().is_none());
        assert_eq!(
            outline_path(&[PathCmd::MoveTo { x: 0.0, y: 0.0 }]).unwrap_err(),
            "glyph outline has no drawable commands"
        );
    }
}
