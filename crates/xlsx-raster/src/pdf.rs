use std::collections::HashMap;
use std::sync::Arc;

use image::ImageFormat;
use ooxml_drawingml::camera::QuarterTurn;
use ooxml_pdf::{
    Affine, Artifact, ArtifactKind, Cluster, Color, Dash, Document, FillRule, Font, FontId, Glyph,
    GlyphRun, ImageData, ImageId, ImageSource, LineCap, LineJoin, LinkTarget, Op, Page, Paint,
    Path, PathSeg, Point, Rect, Stroke, TextMode,
};
use tiny_skia::{PathSegment, Transform};
use xlsx_render::{DisplayList, DrawCmd, Rect as DlRect};

use crate::placed::{PlacedGlyphs, TextPart, place_text};
use crate::{ImageMap, RasterFonts, build_path, line_segments, parse_color, pattern_tile};

mod warning;
pub use warning::{PdfWarning, PdfWarningKind, pdf_warning_kind_name};

const MAX_PAGE_COMMANDS: usize = 100_000;
const MAX_COMMANDS: usize = 5_000_000;
const MAX_GLYPHS: usize = 20_000_000;
const MAX_PAGE_GLYPHS: usize = 250_000;
const MAX_PICTURE_BYTES: u64 = 1024 * 1024 * 1024;
/// A pattern is one picture of many tiles, so that most cells show no seam between two.
const PATTERN_SIZE: u32 = 256;
const MAX_PAGE_TEXT_BYTES: usize = 2_000_000;
const MAX_TEXT_BYTES: usize = 131_072;

#[derive(Default)]
struct PageBudget {
    commands: usize,
    text: usize,
}

impl PageBudget {
    fn charge(&mut self, commands: &[DrawCmd], links: usize) -> Result<(), String> {
        self.commands = self
            .commands
            .saturating_add(commands.len())
            .saturating_add(links);
        if self.commands > MAX_PAGE_COMMANDS {
            return Err("PDF page command limit exceeded".into());
        }
        for cmd in commands {
            match cmd {
                DrawCmd::Text { text, runs, .. } => {
                    self.text = self
                        .text
                        .saturating_add(text.len())
                        .saturating_add(runs.len());
                    if text.len() > MAX_TEXT_BYTES || self.text > MAX_PAGE_TEXT_BYTES {
                        return Err("PDF page text limit exceeded".into());
                    }
                }
                DrawCmd::Path { commands, .. } => {
                    self.commands = self.commands.saturating_add(commands.len());
                    if self.commands > MAX_PAGE_COMMANDS {
                        return Err("PDF page command limit exceeded".into());
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }
}

#[doc(hidden)]
pub fn check_bands(bands: &xlsx_render::PrintPageBands) -> Result<(), String> {
    let mut budget = PageBudget::default();
    budget.charge(&bands.header_footer, 1)?;
    for band in [
        &bands.corner,
        &bands.title_rows,
        &bands.title_cols,
        &bands.body,
    ]
    .into_iter()
    .flatten()
    {
        budget.charge(&band.commands, band.hyperlinks.len())?;
    }
    Ok(())
}

#[derive(Clone, Copy, Debug)]
pub struct PageGeometry {
    pub width_pt: f32,
    pub height_pt: f32,
    pub px_per_pt: f32,
    pub black_and_white: bool,
}

#[derive(PartialEq, Eq, Hash)]
struct PatternKey {
    pattern: xlsx_render::PatternType,
    black_and_white: bool,
    fg: Arc<str>,
    bg: Arc<str>,
}

#[derive(Default)]
pub struct SheetPdfPainter {
    document: Document,
    assets: HashMap<(Arc<str>, bool), Option<ImageId>>,
    patterns: HashMap<PatternKey, ImageId>,
    warnings: Vec<PdfWarning>,
    commands: usize,
    glyphs: usize,
    page_glyphs: usize,
    spill_edges: xlsx_render::print_spill::Cuts,
    black_and_white: bool,
    picture_bytes: u64,
}

impl SheetPdfPainter {
    #[doc(hidden)]
    pub fn set_spill_edges(&mut self, edges: xlsx_render::print_spill::Cuts) {
        self.spill_edges = edges;
    }

    pub fn finish(self) -> (Document, Vec<PdfWarning>) {
        (self.document, self.warnings)
    }

    pub fn paint_print_page(
        &mut self,
        frame: &DisplayList,
        geometry: PageGeometry,
        links: &[Option<DlRect>],
        header_footer: usize,
        fonts: &RasterFonts,
        images: &ImageMap<'_>,
    ) -> Result<(), String> {
        let mut budget = PageBudget::default();
        budget.charge(&frame.commands, frame.hyperlinks.len())?;
        self.page_glyphs = 0;
        self.black_and_white = geometry.black_and_white;
        self.commands = self.commands.saturating_add(budget.commands);
        if self.commands > MAX_COMMANDS {
            return Err("PDF document command limit exceeded".into());
        }
        let scale = geometry.px_per_pt.recip();
        if !scale.is_finite() || scale <= 0.0 {
            return Err("invalid print scale".into());
        }
        let mut page = Page {
            width: geometry.width_pt,
            height: geometry.height_pt,
            label: None,
            ops: Vec::new(),
            artifacts: Vec::new(),
        };
        let ops = &mut page.ops;
        if scale != 1.0 {
            ops.push(Op::PushState);
            ops.push(Op::Transform(Affine([scale, 0.0, 0.0, scale, 0.0, 0.0])));
        }
        if frame.truncated {
            self.warn(PdfWarningKind::OpUnsupported);
        }
        let mut spill_edges = std::mem::take(&mut self.spill_edges).into_iter().peekable();
        let mut artifact_start = None;
        for (index, cmd) in frame.commands.iter().enumerate() {
            let edges = spill_edges.next_if(|&(at, _)| at == index);
            let edges = edges.map(|(_, edges)| edges);
            if index == frame.commands.len().saturating_sub(header_footer) {
                artifact_start = Some(ops.len());
            }
            let clip = match cmd {
                DrawCmd::Text { clip, .. } => Some(*clip),
                DrawCmd::Line { clip, .. }
                | DrawCmd::FillRect { clip, .. }
                | DrawCmd::PatternFill { clip, .. }
                | DrawCmd::Path { clip, .. }
                | DrawCmd::Image { clip, .. } => *clip,
            };
            if let Some(rect) = clip {
                if rect.w <= 0.0 || rect.h <= 0.0 {
                    continue;
                }
                ops.push(Op::PushState);
                ops.push(clip_rect(rect));
            }
            self.command(ops, frame, cmd, fonts, images, edges)?;
            if clip.is_some() {
                ops.push(Op::PopState);
            }
        }
        if let Some(start) = artifact_start {
            page.artifacts.push(Artifact {
                ops: start..ops.len(),
                kind: ArtifactKind::Other,
            });
        }
        for (i, link) in frame.hyperlinks.iter().enumerate() {
            let Some(rect) = links
                .get(i)
                .copied()
                .unwrap_or_else(|| xlsx_render::hyperlink_rect(&frame.grid, link))
            else {
                continue;
            };
            let Some(uri) = link.external_target.as_ref().filter(|uri| {
                !uri.chars().any(char::is_control)
                    && uri.split_once(':').is_some_and(|(scheme, _)| {
                        ["http", "https", "mailto"]
                            .iter()
                            .any(|value| scheme.eq_ignore_ascii_case(value))
                    })
            }) else {
                self.warn(PdfWarningKind::LinkSchemeRejected);
                continue;
            };
            ops.push(Op::Link {
                rects: vec![pdf_rect(rect)],
                target: LinkTarget::Uri(uri.clone()),
            });
        }
        if scale != 1.0 {
            ops.push(Op::PopState);
        }
        self.document.pages.push(page);
        Ok(())
    }

    pub fn warn(&mut self, kind: PdfWarningKind) {
        let page = Some(self.document.pages.len() as u32);
        if !self
            .warnings
            .iter()
            .rev()
            .take_while(|warning| warning.page == page)
            .any(|warning| warning.kind == kind)
        {
            self.warnings.push(PdfWarning { page, kind });
        }
    }

    fn command(
        &mut self,
        ops: &mut Vec<Op>,
        frame: &DisplayList,
        cmd: &DrawCmd,
        fonts: &RasterFonts,
        images: &ImageMap<'_>,
        edges: Option<[f32; 2]>,
    ) -> Result<(), String> {
        let black_and_white = self.black_and_white;
        let paint_color = |color| solid(color, black_and_white);
        match *cmd {
            DrawCmd::FillRect {
                x,
                y,
                w,
                h,
                ref color,
                ..
            } => {
                ops.push(fill(
                    rectangle(x, y, w, h),
                    paint_color(parse_color(color)?),
                ));
            }
            DrawCmd::Line {
                x1,
                y1,
                x2,
                y2,
                width,
                ref color,
                ref style,
                rail,
                ..
            } => {
                let paint = paint_color(parse_color(color)?);
                line_segments(
                    (x1, y1, x2, y2),
                    width,
                    style.as_deref(),
                    rail,
                    false,
                    |x1, y1, x2, y2, width, dash| {
                        ops.push(Op::StrokePath {
                            path: Path(vec![
                                PathSeg::MoveTo(Point { x: x1, y: y1 }),
                                PathSeg::LineTo(Point { x: x2, y: y2 }),
                            ]),
                            stroke: stroke(width, dash),
                            paint: paint.clone(),
                        });
                    },
                );
            }
            DrawCmd::Path {
                ref commands,
                fill: ref color,
                stroke: ref pen,
                ..
            } => {
                let path = pdf_path(&build_path(commands)?);
                ops.push(fill(path.clone(), paint_color(parse_color(color)?)));
                if let Some(pen) = pen {
                    ops.push(Op::StrokePath {
                        path,
                        stroke: stroke(pen.width, None),
                        paint: paint_color(parse_color(&pen.color)?),
                    });
                }
            }
            DrawCmd::Text { .. } => {
                let width = (frame.width.ceil() as u32).max(1);
                let height = (frame.height.ceil() as u32).max(1);
                let limit = (MAX_GLYPHS - self.glyphs).min(MAX_PAGE_GLYPHS - self.page_glyphs);
                let placed = place_text(fonts, cmd, width, height, limit, edges)?;
                self.glyphs += placed.cost;
                self.page_glyphs += placed.cost;
                let mut runs = Vec::new();
                for part in placed.parts {
                    match part {
                        TextPart::Glyphs(run) => {
                            runs.push((run.place, ops.len()));
                            self.text(ops, run)?;
                        }
                        TextPart::Outline { path, color } => {
                            ops.push(fill(pdf_path(&path), paint_color(color)));
                        }
                        TextPart::Decoration {
                            rect,
                            color,
                            transform,
                        } => {
                            transformed(ops, transform, |ops| {
                                let path =
                                    rectangle(rect.left(), rect.top(), rect.width(), rect.height());
                                ops.push(fill(path, paint_color(color)));
                            });
                        }
                    }
                }
                read_by_text(ops, &runs);
            }
            DrawCmd::Image {
                x,
                y,
                w,
                h,
                ref asset_id,
                crop,
                turn,
                ..
            } => {
                let kept_w = 1.0 - crop.left - crop.right;
                let kept_h = 1.0 - crop.top - crop.bottom;
                if kept_w <= 0.0 || kept_h <= 0.0 || w <= 0.0 || h <= 0.0 {
                    return Ok(());
                }
                let Some(image) = self.asset(asset_id, images)? else {
                    self.warn(PdfWarningKind::ImageUndecodable);
                    return Ok(());
                };
                let width = w / kept_w;
                let height = h / kept_h;
                let (shown, placed) = crate::picture::turned(turn, DlRect { x, y, w, h });
                transformed(ops, placed, |ops| {
                    if !crop.is_whole() {
                        ops.push(Op::PushState);
                        ops.push(clip_rect(shown));
                    }
                    let rect = Rect {
                        x: shown.x - crop.left * width,
                        y: shown.y - crop.top * height,
                        width,
                        height,
                    };
                    let upright = images
                        .get(asset_id.as_ref())
                        .and_then(|bytes| QuarterTurn::read(bytes))
                        .and_then(|turn| {
                            turn.upright([rect.x, rect.y, rect.width, rect.height], [0.0; 4])
                        });
                    if let Some(photo) = upright {
                        let [x, y, width, height] = photo.rect;
                        ops.push(Op::PushState);
                        ops.push(Op::Transform(Affine(photo.matrix)));
                        ops.push(picture(
                            image,
                            Rect {
                                x,
                                y,
                                width,
                                height,
                            },
                        ));
                        ops.push(Op::PopState);
                    } else {
                        ops.push(picture(image, rect));
                    }
                    if !crop.is_whole() {
                        ops.push(Op::PopState);
                    }
                });
            }
            DrawCmd::PatternFill {
                x,
                y,
                w,
                h,
                pattern,
                ref fg,
                ref bg,
                origin_x,
                origin_y,
                clip,
            } => {
                let bounds = DlRect { x, y, w, h };
                let paper = DlRect {
                    w: frame.width,
                    h: frame.height,
                    ..DlRect::default()
                };
                let Some(visible) = intersect(bounds, paper)
                    .and_then(|rect| intersect(rect, clip.unwrap_or(paper)))
                else {
                    return Ok(());
                };
                let left = visible.x - (visible.x - origin_x).rem_euclid(8.0);
                let top = visible.y - (visible.y - origin_y).rem_euclid(8.0);
                let size = PATTERN_SIZE as f32;
                let cols = ((visible.x + visible.w - left) / size).ceil() as u32;
                let rows = ((visible.y + visible.h - top) / size).ceil() as u32;
                if cols == 0 || rows == 0 {
                    return Err("invalid pattern dimensions".into());
                }
                let count = u64::from(cols) * u64::from(rows);
                self.charge_picture(count.saturating_mul(size_of::<Op>() as u64))?;
                let image = self.pattern(PatternKey {
                    pattern,
                    black_and_white,
                    fg: Arc::clone(fg),
                    bg: Arc::clone(bg),
                })?;
                ops.push(Op::PushState);
                ops.push(clip_rect(visible));
                for row in 0..rows {
                    for col in 0..cols {
                        let rect = Rect {
                            x: left + col as f32 * size,
                            y: top + row as f32 * size,
                            width: size,
                            height: size,
                        };
                        ops.push(picture(image, rect));
                    }
                }
                ops.push(Op::PopState);
            }
        }
        Ok(())
    }

    fn charge_picture(&mut self, bytes: u64) -> Result<(), String> {
        let total = self.picture_bytes.saturating_add(bytes);
        if total > MAX_PICTURE_BYTES {
            return Err("PDF picture memory limit exceeded".into());
        }
        self.picture_bytes = total;
        Ok(())
    }

    fn asset(&mut self, name: &Arc<str>, images: &ImageMap<'_>) -> Result<Option<ImageId>, String> {
        let key = (Arc::clone(name), self.black_and_white);
        if let Some(&id) = self.assets.get(&key) {
            return Ok(id);
        }
        let Some(&bytes) = images.get(name.as_ref()) else {
            return Ok(None);
        };
        self.charge_picture((name.len() + size_of::<ImageData>()) as u64)?;
        let id = if !self.black_and_white && pass_through(bytes) {
            self.charge_picture(bytes.len() as u64)?;
            let repaired = ooxml_raster::png_with_end(bytes);
            self.charge_picture((repaired.len() - bytes.len()) as u64)?;
            Some(self.image(ImageSource::Encoded(repaired.as_ref().into())))
        } else {
            match crate::picture::decode_rgba(bytes, &mut 0, &mut 0, 65_535) {
                Ok(mut rgba) => {
                    if self.black_and_white {
                        grayscale(&mut rgba);
                    }
                    self.charge_picture(rgba.as_raw().len() as u64)?;
                    Some(self.image(ImageSource::Rgba8 {
                        width: rgba.width(),
                        height: rgba.height(),
                        pixels: rgba.into_raw().into(),
                    }))
                }
                Err(image::ImageError::Limits(_)) => {
                    return Err("PDF picture limit exceeded".into());
                }
                Err(_) => None,
            }
        };
        self.assets.insert(key, id);
        Ok(id)
    }

    fn pattern(&mut self, key: PatternKey) -> Result<ImageId, String> {
        if let Some(&id) = self.patterns.get(&key) {
            return Ok(id);
        }
        let mut tile = pattern_tile(key.pattern, &key.fg, &key.bg)?.take_demultiplied();
        if key.black_and_white {
            grayscale(&mut tile);
        }
        let repeat = PATTERN_SIZE as usize / 8;
        let rows = tile
            .as_chunks::<32>()
            .0
            .iter()
            .map(|row| row.repeat(repeat));
        let pixels = rows.collect::<Vec<_>>().concat().repeat(repeat);
        let cost = pixels.len() + size_of::<PatternKey>() + size_of::<ImageData>();
        self.charge_picture(cost as u64)?;
        let id = self.image(ImageSource::Rgba8 {
            width: PATTERN_SIZE,
            height: PATTERN_SIZE,
            pixels: pixels.into(),
        });
        self.patterns.insert(key, id);
        Ok(id)
    }

    fn image(&mut self, source: ImageSource) -> ImageId {
        let image = ImageId(self.document.images.len() as u32);
        self.document.images.push(ImageData { source });
        image
    }

    fn text(&mut self, ops: &mut Vec<Op>, placed: PlacedGlyphs) -> Result<(), String> {
        let fonts = &mut self.document.fonts;
        let index = fonts
            .iter()
            .position(|font| Arc::ptr_eq(&font.data, &placed.face));
        let font = FontId(index.unwrap_or_else(|| {
            fonts.push(Font {
                data: placed.face,
                index: 0,
                coords: Vec::new(),
            });
            fonts.len() - 1
        }) as u32);
        let mut glyphs = Vec::with_capacity(placed.glyphs.len());
        let mut clusters: Vec<Cluster> = Vec::new();
        let shear = placed.shear;
        let Some(baseline) = placed.glyphs.first().map(|glyph| glyph.y) else {
            return Ok(());
        };
        for g in placed.glyphs {
            let index = glyphs.len() as u32;
            glyphs.push(Glyph {
                id: u16::try_from(g.id).map_err(|error| error.to_string())?,
                x: g.x + shear * (g.y - baseline),
                y: g.y - baseline,
                advance: g.advance,
            });
            if let Some(last) = clusters.last_mut()
                && last.text == g.source
            {
                last.glyphs.end += 1;
            } else {
                clusters.push(Cluster {
                    glyphs: index..index + 1,
                    text: g.source,
                });
            }
        }
        // A line that mixes directions keeps its letters one by one, in the order they are seen.
        let rtl = clusters.len() > 1
            && clusters
                .windows(2)
                .all(|pair| pair[0].text.start > pair[1].text.start);
        let mut run = GlyphRun {
            font,
            size: placed.size_px,
            origin: Point {
                x: 0.0,
                y: baseline,
            },
            glyphs,
            clusters,
            text: placed.text,
            level: u8::from(rtl),
            paint: solid(placed.color, self.black_and_white),
            mode: TextMode::Fill,
            reading_index: ops.len() as u32,
        };
        transformed(ops, placed.transform, |ops| {
            if shear != 0.0 {
                ops.push(Op::PushState);
                let slant = Affine([1.0, 0.0, -shear, 1.0, shear * baseline, 0.0]);
                ops.push(Op::Transform(slant));
            }
            if placed.bold_offset != 0.0 {
                ops.push(Op::GlyphRun(run.clone()));
                run.origin.x += placed.bold_offset;
                run.text.clear();
                run.clusters = vec![Cluster {
                    glyphs: 0..run.glyphs.len() as u32,
                    text: 0..0,
                }];
            }
            ops.push(Op::GlyphRun(run));
            if shear != 0.0 {
                ops.push(Op::PopState);
            }
        });
        Ok(())
    }
}

/// Orders the runs of a cell, each given as its place in the cell and its first operation, by the
/// cell's text, whatever order they are painted in.
fn read_by_text(ops: &mut [Op], runs: &[((usize, usize), usize)]) {
    let mut reading: Vec<_> = (0..runs.len()).collect();
    reading.sort_by_key(|&index| runs[index].0);
    for (rank, &index) in reading.iter().enumerate() {
        let end = runs.get(index + 1).map_or(ops.len(), |next| next.1);
        for op in &mut ops[runs[index].1..end] {
            if let Op::GlyphRun(run) = op {
                run.reading_index = runs[rank].1 as u32;
            }
        }
    }
}

fn pass_through(bytes: &[u8]) -> bool {
    match image::guess_format(bytes) {
        Ok(ImageFormat::Bmp | ImageFormat::Gif | ImageFormat::Jpeg | ImageFormat::Tiff) => true,
        // The writer applies EXIF for JPEG, PNG and TIFF only.
        Ok(ImageFormat::WebP) => {
            bytes.get(12..16) != Some(b"VP8X") || bytes.get(20).is_none_or(|flags| flags & 8 == 0)
        }
        Ok(ImageFormat::Png) => !has_apng_poster(bytes),
        _ => false,
    }
}

// The writer skips a separate APNG poster, while the sheet displays it.
fn has_apng_poster(bytes: &[u8]) -> bool {
    let mut chunks = &bytes[8..];
    let mut animated = false;
    while let Some((header, rest)) = chunks.split_first_chunk::<8>() {
        match &header[4..] {
            b"acTL" => animated = true,
            b"fcTL" => return false,
            b"IDAT" => return animated,
            _ => {}
        }
        let length = u32::from_be_bytes([header[0], header[1], header[2], header[3]]) as usize;
        let Some(next) = rest.get(length.saturating_add(4)..) else {
            break;
        };
        chunks = next;
    }
    false
}

fn transformed(ops: &mut Vec<Op>, t: Transform, draw: impl FnOnce(&mut Vec<Op>)) {
    if t.is_identity() {
        draw(ops);
    } else {
        ops.push(Op::PushState);
        ops.push(Op::Transform(Affine([t.sx, t.ky, t.kx, t.sy, t.tx, t.ty])));
        draw(ops);
        ops.push(Op::PopState);
    }
}

fn luma(r: u8, g: u8, b: u8) -> u8 {
    ((299 * u32::from(r) + 587 * u32::from(g) + 114 * u32::from(b) + 500) / 1000) as u8
}

fn grayscale(rgba: &mut [u8]) {
    for pixel in rgba.as_chunks_mut::<4>().0 {
        let gray = luma(pixel[0], pixel[1], pixel[2]);
        pixel[..3].fill(gray);
    }
}

fn solid(color: tiny_skia::Color, black_and_white: bool) -> Paint {
    let c = color.to_color_u8();
    let [r, g, b] = if black_and_white {
        [luma(c.red(), c.green(), c.blue()); 3]
    } else {
        [c.red(), c.green(), c.blue()]
    };
    Paint::Solid(Color {
        r,
        g,
        b,
        a: c.alpha(),
    })
}

fn stroke(width: f32, dash: Option<Vec<f32>>) -> Stroke {
    Stroke {
        width,
        cap: LineCap::Butt,
        join: LineJoin::Miter,
        miter_limit: 4.0,
        dash: dash.map(|array| Dash { array, offset: 0.0 }),
    }
}

fn intersect(a: DlRect, b: DlRect) -> Option<DlRect> {
    let x = a.x.max(b.x);
    let y = a.y.max(b.y);
    let w = (a.x + a.w).min(b.x + b.w) - x;
    let h = (a.y + a.h).min(b.y + b.h) - y;
    (w > 0.0 && h > 0.0).then_some(DlRect { x, y, w, h })
}

fn pdf_rect(r: DlRect) -> Rect {
    Rect {
        x: r.x,
        y: r.y,
        width: r.w,
        height: r.h,
    }
}

fn picture(image: ImageId, rect: Rect) -> Op {
    Op::Image {
        image,
        rect,
        opacity: 1.0,
        alt: None,
    }
}

fn clip_rect(r: DlRect) -> Op {
    Op::Clip {
        path: rectangle(r.x, r.y, r.w, r.h),
        rule: FillRule::NonZero,
    }
}

fn fill(path: Path, paint: Paint) -> Op {
    Op::FillPath {
        path,
        paint,
        rule: FillRule::NonZero,
    }
}

fn rectangle(x: f32, y: f32, w: f32, h: f32) -> Path {
    Path(vec![
        PathSeg::MoveTo(Point { x, y }),
        PathSeg::LineTo(Point { x: x + w, y }),
        PathSeg::LineTo(Point { x: x + w, y: y + h }),
        PathSeg::LineTo(Point { x, y: y + h }),
        PathSeg::Close,
    ])
}

fn pdf_path(path: &tiny_skia::Path) -> Path {
    let point = |p: tiny_skia::Point| Point { x: p.x, y: p.y };
    let control = |a: Point, b: Point| Point {
        x: a.x + (b.x - a.x) * (2.0 / 3.0),
        y: a.y + (b.y - a.y) * (2.0 / 3.0),
    };
    let mut segments = Vec::new();
    let mut last = Point { x: 0.0, y: 0.0 };
    let mut start = last;
    for segment in path.segments() {
        segments.push(match segment {
            PathSegment::MoveTo(p) => {
                start = point(p);
                last = start;
                PathSeg::MoveTo(last)
            }
            PathSegment::LineTo(p) => {
                last = point(p);
                PathSeg::LineTo(last)
            }
            PathSegment::QuadTo(c, p) => {
                let first = control(last, point(c));
                last = point(p);
                PathSeg::CubicTo(first, control(last, point(c)), last)
            }
            PathSegment::CubicTo(a, b, p) => {
                last = point(p);
                PathSeg::CubicTo(point(a), point(b), last)
            }
            PathSegment::Close => {
                last = start;
                PathSeg::Close
            }
        });
    }
    Path(segments)
}

#[cfg(test)]
mod tests;
