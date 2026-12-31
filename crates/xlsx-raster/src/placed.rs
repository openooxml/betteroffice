use std::ops::Range;
use std::sync::Arc;

use ooxml_text::ShapedGlyph;
use tiny_skia::{Color, Paint, Rect, Transform};
use xlsx_render::{DrawCmd, Rect as DlRect};

use crate::font::{
    BOLD_OFFSET_PX, ITALIC_SHEAR, PX_PER_PT, Rotation, RunFace, TextRun, TextTarget,
};
use crate::{RasterFonts, native};

#[derive(Debug)]
pub struct PlacedText {
    pub parts: Vec<TextPart>,
    pub cost: usize,
    limit: usize,
}

#[derive(Debug)]
pub enum TextPart {
    Glyphs(PlacedGlyphs),
    Decoration {
        rect: Rect,
        color: Color,
        transform: Transform,
    },
}

#[derive(Debug)]
pub struct PlacedGlyphs {
    pub face: Arc<[u8]>,
    pub size_px: f32,
    pub color: Color,
    pub text: String,
    pub glyphs: Vec<PlacedGlyph>,
    pub transform: Transform,
    pub shear: f32,
    pub bold_offset: f32,
}

#[derive(Debug)]
pub struct PlacedGlyph {
    pub id: u32,
    pub x: f32,
    pub y: f32,
    pub advance: f32,
    pub source: Range<u32>,
}

pub fn place_text(
    fonts: &RasterFonts,
    command: &DrawCmd,
    width: u32,
    height: u32,
    limit: usize,
) -> Result<PlacedText, String> {
    let DrawCmd::Text { text, .. } = command else {
        return Err("expected a text command".into());
    };
    if text.chars().count() > limit {
        return Err("PDF glyph limit exceeded".into());
    }
    let mut placed = PlacedText {
        parts: Vec::new(),
        cost: 0,
        limit,
    };
    native::paint_label(&mut placed, fonts, command, width, height)?;
    if placed.cost > limit {
        return Err("PDF glyph limit exceeded".into());
    }
    Ok(placed)
}

impl TextTarget for PlacedText {
    fn fill_limit(&self) -> usize {
        self.limit.saturating_sub(self.cost).min(32_767)
    }

    fn fill_limit_exceeded(&mut self) {
        self.cost = usize::MAX;
    }

    fn numbers_use_padding(&self) -> bool {
        true
    }

    fn clipped(&mut self, _: &DlRect, draw: impl FnOnce(&mut Self, f32, f32)) {
        draw(self, 0.0, 0.0);
    }

    fn bar(&mut self, rect: Rect, color: Color, _: &Paint, transform: Transform) {
        self.cost = self.cost.saturating_add(1);
        if self.cost > self.limit {
            return;
        }
        self.parts.push(TextPart::Decoration {
            rect,
            color,
            transform,
        });
    }

    fn glyphs<'a>(
        &mut self,
        face: RunFace<'_>,
        run: &TextRun,
        scale: f32,
        _: &Paint,
        rotation: Option<Rotation>,
        positions: impl Iterator<Item = (&'a ShapedGlyph, f32, f32)>,
    ) {
        // a file may give a font no size; the writer would refuse the document
        if !run.font_size_pt.is_finite() || run.font_size_pt <= 0.0 {
            return;
        }
        let count = positions.size_hint().1.unwrap_or(usize::MAX);
        let cost = count.saturating_mul(if run.bold { 2 } else { 1 });
        self.cost = self.cost.saturating_add(cost);
        if self.cost > self.limit {
            return;
        }
        let mut glyphs: Vec<_> = positions
            .map(|(pos, x, y)| PlacedGlyph {
                id: pos.glyph_id,
                x,
                y,
                advance: pos.x_advance * scale,
                source: pos.cluster..run.text.len() as u32,
            })
            .collect();
        if glyphs.is_empty() {
            return;
        }
        let mut starts: Vec<_> = glyphs.iter().map(|g| g.source.start).collect();
        starts.sort_unstable();
        starts.dedup();
        for glyph in &mut glyphs {
            let next = starts.partition_point(|&start| start <= glyph.source.start);
            if let Some(&end) = starts.get(next) {
                glyph.source.end = end;
            }
        }
        let transform = rotation.map_or_else(Transform::identity, |t| {
            Transform::from_row(t.cos, t.sin, -t.sin, t.cos, t.cx, t.cy)
        });
        self.parts.push(TextPart::Glyphs(PlacedGlyphs {
            face: Arc::clone(face.data),
            size_px: run.font_size_pt * PX_PER_PT,
            color: run.color,
            text: run.text.to_owned(),
            glyphs,
            transform,
            shear: if run.italic { ITALIC_SHEAR } else { 0.0 },
            bold_offset: if run.bold { BOLD_OFFSET_PX } else { 0.0 },
        }));
    }
}
