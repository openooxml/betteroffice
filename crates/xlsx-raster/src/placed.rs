use std::collections::BTreeMap;
use std::ops::Range;
use std::sync::Arc;

use ooxml_text::ShapedGlyph;
use tiny_skia::{Color, Paint, Path, Rect, Transform};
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
    spill_edges: Option<[f32; 2]>,
    /// The line, or piece of a line in its own style, and the place in its text.
    place: (usize, usize),
}

#[derive(Debug)]
pub enum TextPart {
    Glyphs(PlacedGlyphs),
    /// Letters whose text is on the neighbouring page.
    Outline {
        path: Path,
        color: Color,
    },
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
    /// Where in the cell this part begins: its line, and the place in the line's text.
    pub place: (usize, usize),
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
    spill_edges: Option<[f32; 2]>,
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
        spill_edges,
        place: (0, 0),
    };
    if spill_edges.is_some() {
        let mut local = command.clone();
        let DrawCmd::Text {
            x,
            clip,
            number_format,
            ..
        } = &mut local
        else {
            unreachable!()
        };
        let offset = std::mem::take(x);
        clip.x -= offset;
        if let Some(layout) = number_format {
            layout.left -= offset;
        }
        native::paint_label(&mut placed, fonts, &local, width, height)?;
        let place = Transform::from_translate(offset, 0.0);
        for part in &mut placed.parts {
            match part {
                TextPart::Outline { path, .. } => {
                    *path = path.clone().transform(place).ok_or("invalid outline")?;
                }
                TextPart::Glyphs(run) => {
                    for glyph in &mut run.glyphs {
                        glyph.x += offset;
                    }
                }
                TextPart::Decoration { transform, .. } => {
                    *transform = transform.post_translate(offset, 0.0);
                }
            }
        }
    } else {
        native::paint_label(&mut placed, fonts, command, width, height)?;
    }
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

    fn line_begins(&mut self) {
        self.place = (self.place.0 + 1, 0);
    }

    fn text_starts_at(&mut self, start: usize) {
        self.place.1 = start;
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
        let cost = |count: usize| count.saturating_mul(if run.bold { 2 } else { 1 });
        if self.cost.saturating_add(cost(count)) > self.limit {
            self.cost = usize::MAX;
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
        let (text, halves) = match self.spill_edges {
            Some(edges) => text_between(edges, face, run, scale, &mut glyphs),
            None => (run.text.to_owned(), Vec::new()),
        };
        let shown = cost(glyphs.len()).saturating_add(halves.len());
        self.cost = self.cost.saturating_add(shown);
        let color = run.color;
        self.parts.extend(
            halves
                .into_iter()
                .map(|path| TextPart::Outline { path, color }),
        );
        if glyphs.is_empty() {
            return;
        }
        let transform = rotation.map_or_else(Transform::identity, |t| {
            Transform::from_row(t.cos, t.sin, -t.sin, t.cos, t.cx, t.cy)
        });
        self.parts.push(TextPart::Glyphs(PlacedGlyphs {
            face: Arc::clone(face.data),
            size_px: run.font_size_pt * PX_PER_PT,
            color: run.color,
            text,
            place: self.place,
            glyphs,
            transform,
            shear: if run.italic { ITALIC_SHEAR } else { 0.0 },
            bold_offset: if run.bold { BOLD_OFFSET_PX } else { 0.0 },
        }));
    }
}

/// Keeps the letters whose middle lies between the edges, with their text. What reaches over an
/// edge from the other page comes back as outlines: a reader finds every letter once.
fn text_between(
    [left, right]: [f32; 2],
    face: RunFace<'_>,
    run: &TextRun,
    scale: f32,
    glyphs: &mut Vec<PlacedGlyph>,
) -> (String, Vec<Path>) {
    let owns = |cluster: &[PlacedGlyph]| {
        let middle = cluster[0].x + cluster.iter().map(|g| g.advance).sum::<f32>() * 0.5;
        (left..right).contains(&middle)
    };
    if glyphs.chunk_by(|a, b| a.source == b.source).all(owns) {
        return (run.text.to_owned(), Vec::new());
    }
    let shear = if run.italic { ITALIC_SHEAR } else { 0.0 };
    let bold = if run.bold { BOLD_OFFSET_PX } else { 0.0 };
    let mut cache = face.cache.borrow_mut();
    let mut ranges = BTreeMap::new();
    let mut halves = Vec::new();
    for cluster in glyphs.chunk_by(|a, b| a.source == b.source) {
        let source = &cluster[0].source;
        if owns(cluster) {
            ranges.insert(source.start, source.clone());
            continue;
        }
        for g in cluster {
            let Some(path) = crate::font::glyph_path(face, &mut cache, g.id) else {
                continue;
            };
            for x in [Some(g.x), (bold != 0.0).then_some(g.x + bold)] {
                let place = |x| Transform::from_row(scale, 0.0, shear * scale, -scale, x, g.y);
                let half = x.and_then(|x| path.clone().transform(place(x)));
                halves.extend(half.filter(|half| {
                    let bounds = half.bounds();
                    bounds.left() < right && bounds.right() > left
                }));
            }
        }
    }
    let mut text = String::new();
    for source in ranges.values_mut() {
        let start = text.len() as u32;
        text.push_str(&run.text[source.start as usize..source.end as usize]);
        *source = start..text.len() as u32;
    }
    glyphs.retain_mut(|glyph| {
        let Some(source) = ranges.get(&glyph.source.start) else {
            return false;
        };
        glyph.source = source.clone();
        true
    });
    (text, halves)
}
