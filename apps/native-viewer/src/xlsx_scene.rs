use std::collections::HashMap;
use std::sync::{Arc, LazyLock};

use anyhow::{Result, bail};
use harfrust::{Buffer, Font, ShapeOptions, ShaperFont};
use skrifa::instance::{LocationRef, Size};
use skrifa::{FontRef, MetadataProvider};
use vello::kurbo::{Affine, BezPath, Join, Line, Rect, Stroke};
use vello::peniko::{
    Blob, Color, Extend, Fill, FontData, ImageAlphaType, ImageBrush, ImageData, ImageFormat,
    ImageQuality,
};
use vello::{Glyph, Scene};
use xlsx_render::{
    Align, DisplayList, DrawCmd, GeometryPathCommand, PatternType, Rect as DisplayRect,
    RunUnderline, border_dash,
};

use crate::scene_shared::{
    PageScene, SkipStats, draw_placeholder, strict_color, with_clip_layers, with_dashes,
};

const ITALIC_SHEAR: f64 = 0.21;
const PX_PER_PT: f32 = 96.0 / 72.0;
const FONT_BYTES: &[u8] = include_bytes!("../../../crates/xlsx-raster/assets/Carlito-Regular.ttf");

static FACE: LazyLock<Font> =
    LazyLock::new(|| Font::new(FONT_BYTES, 0).expect("embedded Carlito is a valid font"));

/// The embedded Carlito's style metrics, in font units.
struct FaceMetrics {
    ascender: f32,
    descender: f32,
    underline: Option<(f32, f32)>,
    strikeout: Option<(f32, f32)>,
}

static FACE_METRICS: LazyLock<FaceMetrics> = LazyLock::new(|| {
    let font = FontRef::new(FONT_BYTES).expect("embedded Carlito is a valid font");
    let metrics = font.metrics(Size::unscaled(), LocationRef::default());
    FaceMetrics {
        ascender: metrics.ascent,
        descender: metrics.descent,
        underline: metrics
            .underline
            .map(|decoration| (decoration.offset, decoration.thickness)),
        strikeout: metrics
            .strikeout
            .map(|decoration| (decoration.offset, decoration.thickness)),
    }
});

pub fn translate_sheet(display_list: &DisplayList) -> Result<PageScene> {
    let width = frame_dimension(display_list.width, "width")?;
    let height = frame_dimension(display_list.height, "height")?;
    let font = FontData::new(Blob::from(FONT_BYTES.to_vec()), 0);
    let mut scene = Scene::new();
    scene.fill(
        Fill::NonZero,
        Affine::IDENTITY,
        Color::WHITE,
        None,
        &Rect::new(0.0, 0.0, width, height),
    );
    let mut skipped = SkipStats::default();
    let mut tiles = PatternTiles::default();
    for command in &display_list.commands {
        translate_or_placeholder(&mut scene, command, &font, &mut tiles, &mut skipped);
    }
    Ok(PageScene {
        background: Scene::new(),
        scene,
        width,
        height,
        skipped,
    })
}

pub fn paint_cell_editor(scene: &mut Scene, rect: DisplayRect, value: &str) -> Result<()> {
    let bounds =
        rectangle(rect.x, rect.y, rect.w, rect.h, "cell editor").map_err(anyhow::Error::msg)?;
    scene.fill(Fill::NonZero, Affine::IDENTITY, Color::WHITE, None, &bounds);
    let font = FontData::new(Blob::from(FONT_BYTES.to_vec()), 0);
    let text = PreparedText::new(
        rect.x + 2.0,
        rect.y + (rect.h + 11.0 * 0.7) / 2.0,
        value,
        11.0,
        "#000000",
        Align::Left,
        false,
        false,
        false,
        false,
        false,
        None,
        false,
    )
    .map_err(anyhow::Error::msg)?;
    paint_clipped(scene, Some(&rect), |scene| text.paint(scene, &font)).map_err(anyhow::Error::msg)
}

fn translate_or_placeholder(
    scene: &mut Scene,
    command: &DrawCmd,
    font: &FontData,
    tiles: &mut PatternTiles,
    skipped: &mut SkipStats,
) {
    if let Err(reason) = translate_command(scene, command, font, tiles) {
        skipped.record(command_kind(command), reason);
        draw_placeholder(scene, command_bounds(command));
    }
}

/// One 8x8 tile per pattern and color pair, shared by every cell that uses it.
#[derive(Default)]
struct PatternTiles(HashMap<(PatternType, Arc<str>, Arc<str>), ImageData>);

impl PatternTiles {
    fn tile(
        &mut self,
        pattern: PatternType,
        fg: &Arc<str>,
        bg: &Arc<str>,
    ) -> Result<ImageData, String> {
        let key = (pattern, fg.clone(), bg.clone());
        if let Some(tile) = self.0.get(&key) {
            return Ok(tile.clone());
        }
        let fg = strict_color(fg)?.to_rgba8();
        let bg = strict_color(bg)?.to_rgba8();
        let mut pixels = Vec::with_capacity(8 * 8 * 4);
        for row in pattern.mask() {
            for x in 0..8 {
                let color = if row & (1 << x) != 0 { fg } else { bg };
                pixels.extend([color.r, color.g, color.b, color.a]);
            }
        }
        let tile = ImageData {
            data: Blob::from(pixels),
            format: ImageFormat::Rgba8,
            alpha_type: ImageAlphaType::Alpha,
            width: 8,
            height: 8,
        };
        self.0.insert(key, tile.clone());
        Ok(tile)
    }
}

fn translate_command(
    scene: &mut Scene,
    command: &DrawCmd,
    font: &FontData,
    tiles: &mut PatternTiles,
) -> Result<(), String> {
    match command {
        DrawCmd::Image { .. } => Err("pictures are not translated".into()),
        DrawCmd::PatternFill {
            x,
            y,
            w,
            h,
            pattern,
            fg,
            bg,
            origin_x,
            origin_y,
            clip,
        } => {
            let rect = rectangle(*x, *y, *w, *h, "pattern fill")?;
            let origin = Affine::translate((
                f64::from(finite(*origin_x, "pattern origin x")?),
                f64::from(finite(*origin_y, "pattern origin y")?),
            ));
            let brush = ImageBrush::new(tiles.tile(*pattern, fg, bg)?)
                .with_extend(Extend::Repeat)
                .with_quality(ImageQuality::Low);
            paint_clipped(scene, clip.as_ref(), |scene| {
                scene.fill(Fill::NonZero, Affine::IDENTITY, &brush, Some(origin), &rect);
            })
        }
        DrawCmd::FillRect {
            x,
            y,
            w,
            h,
            color,
            clip,
        } => {
            let rect = rectangle(*x, *y, *w, *h, "fill rectangle")?;
            let color = strict_color(color)?;
            paint_clipped(scene, clip.as_ref(), |scene| {
                scene.fill(Fill::NonZero, Affine::IDENTITY, color, None, &rect);
            })
        }
        DrawCmd::Line {
            x1,
            y1,
            x2,
            y2,
            width,
            color,
            style,
            rail,
            clip,
        } => {
            let line =
                PreparedLine::new(*x1, *y1, *x2, *y2, *width, color, style.as_deref(), *rail)?;
            paint_clipped(scene, clip.as_ref(), |scene| line.paint(scene))
        }
        DrawCmd::Path {
            commands,
            fill,
            stroke,
            clip,
        } => {
            let path = build_path(commands)?;
            let fill = strict_color(fill)?;
            let stroke = stroke
                .as_ref()
                .map(|stroke| -> Result<_, String> {
                    Ok((
                        Stroke::new(nonnegative(stroke.width, "path stroke width")?),
                        strict_color(&stroke.color)?,
                    ))
                })
                .transpose()?;
            paint_clipped(scene, clip.as_ref(), |scene| {
                scene.fill(Fill::NonZero, Affine::IDENTITY, fill, None, &path);
                if let Some((stroke, color)) = &stroke {
                    scene.stroke(stroke, Affine::IDENTITY, *color, None, &path);
                }
            })
        }
        DrawCmd::Text {
            x,
            y,
            text,
            font_size,
            color,
            clip,
            align,
            bold,
            italic,
            underline,
            underline_style,
            strike,
            highlight,
            dashed_underline,
            font_family: _,
            number_format,
            ghost: _,
            chart: _,
            rotation_deg,
            rotation_box: _,
            rotation_valign: _,
            stacked,
            rtl: _,
            reading_order: _,
            explicit_align: _,
            wrap,
            runs: text_runs,
        } => {
            if *stacked {
                return Err("stacked text is not translated".to_owned());
            }
            if let Some(degrees) = rotation_deg {
                return Err(format!("text rotated {degrees} degrees is not translated"));
            }
            let prepare = |x: f32, y: f32, text: &str, align: Align| {
                PreparedText::new(
                    x,
                    y,
                    text,
                    *font_size,
                    color,
                    align,
                    *bold,
                    *italic,
                    *underline,
                    double_underline(*underline_style),
                    *strike,
                    highlight.as_deref(),
                    *dashed_underline,
                )
            };
            let runs = if let Some(layout) = number_format {
                let mut runs = Vec::new();
                xlsx_render::paint_number_format(
                    text,
                    layout,
                    *align,
                    |literal| measure_text(literal, *font_size),
                    |literal, x| runs.push(prepare(x, *y, literal, Align::Left)),
                );
                runs.into_iter().collect::<Result<Vec<_>, _>>()?
            } else if !text_runs.is_empty()
                && let Some(pieces) = xlsx_render::run_pieces(command)
            {
                match wrap {
                    Some(wrap) => prepare_wrapped_pieces(*x, *y, *align, wrap, text, &pieces)?,
                    None => prepare_pieces(*x, *y, *align, text, &pieces)?,
                }
            } else if let Some(wrap) = wrap {
                let lines = xlsx_render::wrap::wrap_lines(text, wrap.width, |line| {
                    measure_text(line, *font_size)
                });
                let count = xlsx_render::wrap::wrapped_lines_kept(lines.len(), wrap);
                lines
                    .iter()
                    .take(count)
                    .enumerate()
                    .map(|(index, line)| {
                        let y = xlsx_render::wrap::wrapped_line_y(*y, index, count, wrap);
                        prepare(*x, y, line, *align)
                    })
                    .collect::<Result<Vec<_>, _>>()?
            } else {
                vec![prepare(*x, *y, text, *align)?]
            };
            paint_clipped(scene, Some(clip), |scene| {
                for run in &runs {
                    run.paint(scene, font);
                }
            })
        }
    }
}

fn prepare_wrapped_pieces(
    x: f32,
    y: f32,
    align: Align,
    wrap: &xlsx_render::TextWrap,
    text: &str,
    pieces: &[xlsx_render::TextPiece],
) -> Result<Vec<PreparedText>, String> {
    let lines = xlsx_render::wrap_run_lines(text, pieces, wrap.width, |piece, part| {
        measure_text(part, piece.font_size)
    });
    let count = xlsx_render::wrap::wrapped_lines_kept(lines.len(), wrap);
    let mut prepared = Vec::new();
    for (index, line) in lines.iter().take(count).enumerate() {
        let y = xlsx_render::wrap::wrapped_line_y(y, index, count, wrap);
        prepared.extend(prepare_pieces(x, y, align, text, line)?);
    }
    Ok(prepared)
}

fn prepare_pieces(
    x: f32,
    y: f32,
    align: Align,
    text: &str,
    pieces: &[xlsx_render::TextPiece],
) -> Result<Vec<PreparedText>, String> {
    let widths: Vec<f32> = pieces
        .iter()
        .map(|piece| measure_text(&text[piece.range.clone()], piece.font_size))
        .collect();
    let total: f32 = widths.iter().sum();
    let left = match align {
        Align::Left => x,
        Align::Center => x - total / 2.0,
        Align::Right => x - total,
    };
    let places = xlsx_render::piece_places(pieces, &widths, left);
    let mut prepared = Vec::with_capacity(pieces.len());
    for (piece, x) in pieces.iter().zip(places) {
        prepared.push(PreparedText::new(
            x,
            y,
            &text[piece.range.clone()],
            piece.font_size,
            &piece.color,
            Align::Left,
            piece.bold,
            piece.italic,
            piece.underline,
            double_underline(piece.underline_style),
            piece.strike,
            None,
            false,
        )?);
    }
    Ok(prepared)
}

fn double_underline(style: Option<RunUnderline>) -> bool {
    matches!(
        style,
        Some(RunUnderline::Double | RunUnderline::DoubleAccounting)
    )
}

fn paint_clipped(
    scene: &mut Scene,
    clip: Option<&DisplayRect>,
    paint: impl FnOnce(&mut Scene),
) -> Result<(), String> {
    let Some(clip) = clip else {
        paint(scene);
        return Ok(());
    };
    let Some(rect) = clip_rectangle(*clip)? else {
        return Ok(());
    };
    with_clip_layers(scene, &[(Affine::IDENTITY, rect)], |scene| {
        paint(scene);
        Ok(())
    })
}

struct PreparedLine {
    x1: f32,
    y1: f32,
    x2: f32,
    y2: f32,
    width: f32,
    color: Color,
    style: Option<String>,
    rail: Option<f32>,
}

impl PreparedLine {
    #[allow(clippy::too_many_arguments)]
    fn new(
        x1: f32,
        y1: f32,
        x2: f32,
        y2: f32,
        width: f32,
        color: &str,
        style: Option<&str>,
        rail: Option<f32>,
    ) -> Result<Self, String> {
        if !matches!(style, None | Some("solid" | "double"))
            && border_dash(style.unwrap_or_default()).is_empty()
        {
            return Err(format!(
                "line style {} is not translated",
                style.unwrap_or_default()
            ));
        }
        Ok(Self {
            x1: finite(x1, "line x1")?,
            y1: finite(y1, "line y1")?,
            x2: finite(x2, "line x2")?,
            y2: finite(y2, "line y2")?,
            width: nonnegative_f32(width, "line width")?,
            color: strict_color(color)?,
            style: style.map(str::to_owned),
            rail: rail
                .map(|rail| nonnegative_f32(rail, "line rail"))
                .transpose()?,
        })
    }

    fn paint(&self, scene: &mut Scene) {
        match self.style.as_deref() {
            Some("double") => {
                let (offset, width) = match self.rail {
                    Some(rail) => ((self.width - rail) / 2.0, rail),
                    None => ((self.width * 0.8).max(0.8), (self.width * 0.6).max(0.5)),
                };
                let horizontal = (self.y1 - self.y2).abs() <= (self.x1 - self.x2).abs();
                let (dx, dy) = if horizontal {
                    (0.0, offset)
                } else {
                    (offset, 0.0)
                };
                stroke_segment(
                    scene,
                    self.x1 - dx,
                    self.y1 - dy,
                    self.x2 - dx,
                    self.y2 - dy,
                    Stroke::new(f64::from(width)),
                    self.color,
                );
                stroke_segment(
                    scene,
                    self.x1 + dx,
                    self.y1 + dy,
                    self.x2 + dx,
                    self.y2 + dy,
                    Stroke::new(f64::from(width)),
                    self.color,
                );
            }
            Some(style) if !border_dash(style).is_empty() => {
                let scale = if style.starts_with("medium") {
                    self.width / 2.0
                } else {
                    self.width
                };
                stroke_segment(
                    scene,
                    self.x1,
                    self.y1,
                    self.x2,
                    self.y2,
                    with_dashes(
                        Stroke::new(f64::from(self.width)),
                        border_dash(style).iter().map(|run| f64::from(run * scale)),
                    ),
                    self.color,
                );
            }
            None | Some("solid") => stroke_segment(
                scene,
                self.x1,
                self.y1,
                self.x2,
                self.y2,
                Stroke::new(f64::from(self.width)),
                self.color,
            ),
            Some(_) => unreachable!(),
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn stroke_segment(
    scene: &mut Scene,
    x1: f32,
    y1: f32,
    x2: f32,
    y2: f32,
    stroke: Stroke,
    color: Color,
) {
    scene.stroke(
        &stroke,
        Affine::IDENTITY,
        color,
        None,
        &Line::new(
            (f64::from(x1), f64::from(y1)),
            (f64::from(x2), f64::from(y2)),
        ),
    );
}

struct PreparedText {
    baseline: f32,
    pen: f32,
    font_size_px: f32,
    scale: f32,
    run_width: f32,
    glyphs: Vec<Glyph>,
    color: Color,
    highlight: Option<Color>,
    bold: bool,
    italic: bool,
    underline: bool,
    double_underline: bool,
    strike: bool,
    dashed_underline: bool,
}

impl PreparedText {
    #[allow(clippy::too_many_arguments)]
    fn new(
        x: f32,
        y: f32,
        text: &str,
        font_size_pt: f32,
        color: &str,
        align: Align,
        bold: bool,
        italic: bool,
        underline: bool,
        double_underline: bool,
        strike: bool,
        highlight: Option<&str>,
        dashed_underline: bool,
    ) -> Result<Self, String> {
        let x = finite(x, "text x")?;
        let baseline = finite(y, "text y")?;
        let font_size_pt = positive_f32(font_size_pt, "text font size")?;
        let font_size_px = font_size_pt * PX_PER_PT;
        let scale = font_size_px / FACE.units_per_em() as f32;
        let shaped = shape(text);
        let total: i32 = shaped
            .glyph_positions()
            .iter()
            .map(|position| position.x_advance)
            .sum();
        let run_width = total as f32 * scale;
        let pen = match align {
            Align::Left => x,
            Align::Center => x - run_width / 2.0,
            Align::Right => x - run_width,
        };
        let mut glyph_pen = 0.0;
        let glyphs = shaped
            .glyph_infos()
            .iter()
            .zip(shaped.glyph_positions())
            .map(|(info, position)| {
                let glyph = Glyph {
                    id: info.glyph_id,
                    x: glyph_pen + position.x_offset as f32 * scale,
                    y: -(position.y_offset as f32) * scale,
                };
                glyph_pen += position.x_advance as f32 * scale;
                glyph
            })
            .collect();
        Ok(Self {
            baseline,
            pen,
            font_size_px,
            scale,
            run_width,
            glyphs,
            color: strict_color(color)?,
            highlight: highlight.map(strict_color).transpose()?,
            bold,
            italic,
            underline,
            double_underline,
            strike,
            dashed_underline,
        })
    }

    fn paint(&self, scene: &mut Scene, font: &FontData) {
        self.paint_highlight(scene);
        self.paint_glyphs(scene, font, self.pen);
        self.paint_decorations(scene);
    }

    fn paint_highlight(&self, scene: &mut Scene) {
        let Some(color) = self.highlight else {
            return;
        };
        let ascent = FACE_METRICS.ascender * self.scale;
        let descent = -FACE_METRICS.descender * self.scale;
        let rect = Rect::new(
            f64::from(self.pen - 2.0),
            f64::from(self.baseline - ascent - 1.0),
            f64::from(self.pen + self.run_width + 2.0),
            f64::from(self.baseline + descent + 1.0),
        );
        scene.fill(Fill::NonZero, Affine::IDENTITY, color, None, &rect);
    }

    fn paint_glyphs(&self, scene: &mut Scene, font: &FontData, pen: f32) {
        let glyph_transform = self.italic.then_some(Affine::skew(ITALIC_SHEAR, 0.0));
        let transform = Affine::translate((f64::from(pen), f64::from(self.baseline)));
        scene
            .draw_glyphs(font)
            .font_size(self.font_size_px)
            .brush(self.color)
            .glyph_transform(glyph_transform)
            .transform(transform)
            .draw(Fill::NonZero, self.glyphs.iter().copied());
        if self.bold {
            let mut stroke = Stroke::new(f64::from(self.font_size_px) / 32.0);
            stroke.join = Join::Round;
            scene
                .draw_glyphs(font)
                .font_size(self.font_size_px)
                .brush(self.color)
                .glyph_transform(glyph_transform)
                .transform(transform)
                .draw(&stroke, self.glyphs.iter().copied());
        }
    }

    fn paint_decorations(&self, scene: &mut Scene) {
        if self.run_width <= 0.0 {
            return;
        }
        let em = FACE.units_per_em() as f32;
        if self.underline {
            let metrics = FACE_METRICS.underline;
            let position = metrics.map(|(offset, _)| offset).unwrap_or(-0.1 * em);
            let thickness = metrics.map(|(_, thickness)| thickness).unwrap_or(0.05 * em);
            self.paint_bar(scene, position, thickness);
            if self.double_underline {
                let line = (thickness * self.scale).max(0.5);
                let second = position - (line + line.max(1.0)) / self.scale;
                self.paint_bar(scene, second, thickness);
            }
        }
        if self.strike {
            let metrics = FACE_METRICS.strikeout;
            let position = metrics.map(|(offset, _)| offset).unwrap_or(0.26 * em);
            let thickness = metrics.map(|(_, thickness)| thickness).unwrap_or(0.05 * em);
            self.paint_bar(scene, position, thickness);
        }
        if self.dashed_underline {
            let metrics = FACE_METRICS.underline;
            let position = metrics.map(|(offset, _)| offset).unwrap_or(-0.1 * em);
            let thickness = metrics.map(|(_, thickness)| thickness).unwrap_or(0.05 * em);
            let height = (thickness * self.scale).max(0.5);
            let y = self.baseline - position * self.scale - height / 2.0;
            let dash = 3.0_f32.max(height * 2.0);
            let gap = 2.0_f32.max(height);
            let mut x = self.pen;
            let end = x + self.run_width;
            while x < end {
                let right = x + dash.min(end - x);
                let rect = Rect::new(
                    f64::from(x),
                    f64::from(y),
                    f64::from(right),
                    f64::from(y + height),
                );
                scene.fill(Fill::NonZero, Affine::IDENTITY, self.color, None, &rect);
                x += dash + gap;
            }
        }
    }

    fn paint_bar(&self, scene: &mut Scene, center_up: f32, thickness: f32) {
        let height = (thickness * self.scale).max(0.5);
        let center = self.baseline - center_up * self.scale;
        let rect = Rect::new(
            f64::from(self.pen),
            f64::from(center - height / 2.0),
            f64::from(self.pen + self.run_width),
            f64::from(center + height / 2.0),
        );
        scene.fill(Fill::NonZero, Affine::IDENTITY, self.color, None, &rect);
    }
}

fn measure_text(text: &str, font_size_pt: f32) -> f32 {
    let advance: i32 = shape(text)
        .glyph_positions()
        .iter()
        .map(|position| position.x_advance)
        .sum();
    advance as f32 * font_size_pt * PX_PER_PT / FACE.units_per_em() as f32
}

fn shape(text: &str) -> Buffer {
    let shaper = ShaperFont::new(&FACE);
    let mut buffer = Buffer::new();
    buffer.push_str(text);
    buffer.guess_segment_properties();
    harfrust::shape(&shaper, &mut buffer, ShapeOptions::new())
        .expect("the embedded Carlito font shapes");
    buffer
}

fn build_path(commands: &[GeometryPathCommand]) -> Result<BezPath, String> {
    if commands.is_empty() {
        return Err("path has no drawable commands".to_owned());
    }
    let mut path = BezPath::new();
    for command in commands {
        match command {
            GeometryPathCommand::Move { x, y } => {
                path.move_to((path_coord(*x)?, path_coord(*y)?));
            }
            GeometryPathCommand::Line { x, y } => {
                path.line_to((path_coord(*x)?, path_coord(*y)?));
            }
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                path.quad_to(
                    (path_coord(*cpx)?, path_coord(*cpy)?),
                    (path_coord(*x)?, path_coord(*y)?),
                );
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                path.curve_to(
                    (path_coord(*cp1x)?, path_coord(*cp1y)?),
                    (path_coord(*cp2x)?, path_coord(*cp2y)?),
                    (path_coord(*x)?, path_coord(*y)?),
                );
            }
            GeometryPathCommand::Close => path.close_path(),
        }
    }
    Ok(path)
}

fn path_coord(value: f64) -> Result<f64, String> {
    let value = value as f32;
    finite(value, "path coordinate").map(f64::from)
}

fn rectangle(x: f32, y: f32, w: f32, h: f32, name: &str) -> Result<Rect, String> {
    let x = finite(x, name)?;
    let y = finite(y, name)?;
    let w = positive_f32(w, name)?;
    let h = positive_f32(h, name)?;
    let right = finite(x + w, name)?;
    let bottom = finite(y + h, name)?;
    Ok(Rect::new(
        f64::from(x),
        f64::from(y),
        f64::from(right),
        f64::from(bottom),
    ))
}

fn clip_rectangle(rect: DisplayRect) -> Result<Option<Rect>, String> {
    let x = finite(rect.x, "clip x")?;
    let y = finite(rect.y, "clip y")?;
    let w = finite(rect.w, "clip width")?;
    let h = finite(rect.h, "clip height")?;
    if w <= 0.0 || h <= 0.0 {
        return Ok(None);
    }
    let right = finite(x + w, "clip right")?;
    let bottom = finite(y + h, "clip bottom")?;
    Ok(Some(Rect::new(
        f64::from(x),
        f64::from(y),
        f64::from(right),
        f64::from(bottom),
    )))
}

fn frame_dimension(value: f32, name: &str) -> Result<f64> {
    if !value.is_finite() || value <= 0.0 {
        bail!("XLSX display-list {name} is invalid");
    }
    Ok(f64::from(value))
}

fn finite(value: f32, name: &str) -> Result<f32, String> {
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| format!("{name} is not finite"))
}

fn positive_f32(value: f32, name: &str) -> Result<f32, String> {
    let value = finite(value, name)?;
    (value > 0.0)
        .then_some(value)
        .ok_or_else(|| format!("{name} is not positive"))
}

fn nonnegative_f32(value: f32, name: &str) -> Result<f32, String> {
    let value = finite(value, name)?;
    (value >= 0.0)
        .then_some(value)
        .ok_or_else(|| format!("{name} is negative"))
}

fn nonnegative(value: f32, name: &str) -> Result<f64, String> {
    nonnegative_f32(value, name).map(f64::from)
}

fn command_kind(command: &DrawCmd) -> &'static str {
    match command {
        DrawCmd::FillRect { .. } => "fillRect",
        DrawCmd::PatternFill { .. } => "patternFill",
        DrawCmd::Line { .. } => "line",
        DrawCmd::Path { .. } => "path",
        DrawCmd::Text { .. } => "text",
        DrawCmd::Image { .. } => "image",
    }
}

fn command_bounds(command: &DrawCmd) -> Option<Rect> {
    match command {
        DrawCmd::FillRect { x, y, w, h, .. } | DrawCmd::PatternFill { x, y, w, h, .. } => {
            loose_rectangle(*x, *y, *w, *h)
        }
        DrawCmd::Image {
            x, y, w, h, turn, ..
        } => {
            let (x, y, w, h) = (*x, *y, *w, *h);
            let around = turn.bounds(xlsx_render::Rect { x, y, w, h });
            loose_rectangle(around.x, around.y, around.w, around.h)
        }
        DrawCmd::Line { x1, y1, x2, y2, .. } => loose_extents(*x1, *y1, *x2, *y2),
        DrawCmd::Path { commands, .. } => path_bounds(commands),
        DrawCmd::Text { clip, .. } => loose_rectangle(clip.x, clip.y, clip.w, clip.h),
    }
}

fn path_bounds(commands: &[GeometryPathCommand]) -> Option<Rect> {
    let mut points = Vec::new();
    for command in commands {
        match command {
            GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => {
                points.push((*x, *y));
            }
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                points.extend([(*cpx, *cpy), (*x, *y)]);
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                points.extend([(*cp1x, *cp1y), (*cp2x, *cp2y), (*x, *y)]);
            }
            GeometryPathCommand::Close => {}
        }
    }
    let mut points = points
        .into_iter()
        .filter(|(x, y)| x.is_finite() && y.is_finite());
    let (first_x, first_y) = points.next()?;
    let (mut left, mut top, mut right, mut bottom) = (first_x, first_y, first_x, first_y);
    for (x, y) in points {
        left = left.min(x);
        top = top.min(y);
        right = right.max(x);
        bottom = bottom.max(y);
    }
    Some(Rect::new(left, top, right, bottom))
}

fn loose_rectangle(x: f32, y: f32, w: f32, h: f32) -> Option<Rect> {
    let (right, bottom) = (x + w, y + h);
    if [x, y, right, bottom].iter().any(|value| !value.is_finite()) {
        return None;
    }
    Some(Rect::new(
        f64::from(x.min(right)),
        f64::from(y.min(bottom)),
        f64::from(x.max(right)),
        f64::from(y.max(bottom)),
    ))
}

fn loose_extents(x1: f32, y1: f32, x2: f32, y2: f32) -> Option<Rect> {
    if [x1, y1, x2, y2].iter().any(|value| !value.is_finite()) {
        return None;
    }
    Some(Rect::new(
        f64::from(x1.min(x2)),
        f64::from(y1.min(y2)),
        f64::from(x1.max(x2)),
        f64::from(y1.max(y2)),
    ))
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx_render::{
        GridMeta, NumberFormatLayout, PathStroke, RunUnderline, TextRun, TextRunBaseline,
        TextValign, TextWrap,
    };

    fn display_list(commands: Vec<DrawCmd>) -> DisplayList {
        DisplayList {
            width: 100.0,
            height: 60.0,
            commands,
            grid: GridMeta::default(),
            hyperlinks: Vec::new(),
            charts: Vec::new(),
            pictures: Vec::new(),
            truncated: false,
        }
    }

    #[test]
    fn translates_every_command_and_line_style() {
        let clip = DisplayRect {
            x: 0.0,
            y: 0.0,
            w: 100.0,
            h: 60.0,
        };
        let mut commands = vec![
            DrawCmd::FillRect {
                x: 0.0,
                y: 0.0,
                w: 100.0,
                h: 60.0,
                color: "#ffffff".into(),
                clip: Some(clip),
            },
            DrawCmd::PatternFill {
                x: 0.0,
                y: 0.0,
                w: 100.0,
                h: 20.0,
                pattern: PatternType::LightUp,
                fg: "#123456".into(),
                bg: "#fedcba".into(),
                origin_x: -3.0,
                origin_y: -2.0,
                clip: Some(clip),
            },
        ];
        for (index, style) in [
            None,
            Some("dashed"),
            Some("dotted"),
            Some("double"),
            Some("mediumDashed"),
            Some("dashDot"),
            Some("mediumDashDot"),
            Some("dashDotDot"),
            Some("mediumDashDotDot"),
            Some("slantDashDot"),
        ]
        .into_iter()
        .enumerate()
        {
            commands.push(DrawCmd::Line {
                x1: 0.0,
                y1: 4.0 + index as f32 * 4.0,
                x2: 100.0,
                y2: 4.0 + index as f32 * 4.0,
                width: 1.0,
                color: "#123456".into(),
                style: style.map(Into::into),
                rail: None,
                clip: Some(clip),
            });
        }
        commands.push(DrawCmd::Path {
            commands: vec![
                GeometryPathCommand::Move { x: 2.0, y: 20.0 },
                GeometryPathCommand::Line { x: 20.0, y: 20.0 },
                GeometryPathCommand::Line { x: 20.0, y: 38.0 },
                GeometryPathCommand::Close,
            ],
            fill: "#abcdef80".into(),
            stroke: Some(PathStroke {
                color: "#102030".into(),
                width: 1.0,
            }),
            clip: Some(clip),
        });
        commands.push(DrawCmd::Text {
            x: 50.0,
            y: 48.0,
            text: "Styled".into(),
            font_size: 11.0,
            color: "#000000".into(),
            clip,
            align: Align::Center,
            bold: true,
            italic: true,
            underline: true,
            underline_style: None,
            strike: true,
            highlight: Some("#ffff0080".into()),
            dashed_underline: true,
            font_family: Some("Ignored like xlsx-raster".into()),
            number_format: None,
            ghost: true,
            chart: true,
            rotation_deg: None,
            rotation_box: None,
            rotation_valign: None,
            stacked: false,
            rtl: false,
            reading_order: None,
            explicit_align: false,
            wrap: None,
            runs: Vec::new(),
        });
        let page = translate_sheet(&display_list(commands)).unwrap();
        assert_eq!(page.skipped.total(), 0);
    }

    fn text(text: &str) -> DrawCmd {
        DrawCmd::Text {
            x: 4.0,
            y: 20.0,
            text: text.into(),
            font_size: 11.0,
            color: "#000000".into(),
            clip: DisplayRect {
                x: 0.0,
                y: 0.0,
                w: 100.0,
                h: 60.0,
            },
            align: Align::Left,
            bold: false,
            italic: false,
            underline: false,
            underline_style: None,
            strike: false,
            highlight: None,
            dashed_underline: false,
            font_family: None,
            number_format: None,
            ghost: false,
            chart: false,
            rotation_deg: None,
            rotation_box: None,
            rotation_valign: None,
            stacked: false,
            rtl: false,
            reading_order: None,
            explicit_align: false,
            wrap: None,
            runs: Vec::new(),
        }
    }

    #[test]
    fn wrapped_and_number_formatted_text_is_translated() {
        let mut wrapped = text("one two three four five six");
        let mut formatted = text("12345678");
        let mut overflowing = text("12345678");
        if let DrawCmd::Text { wrap, .. } = &mut wrapped {
            *wrap = Some(TextWrap {
                width: 30.0,
                line_height: 14.0,
                valign: TextValign::Top,
                max_lines: None,
            });
        }
        for (command, width, overflow) in
            [(&mut formatted, 90.0, false), (&mut overflowing, 8.0, true)]
        {
            if let DrawCmd::Text { number_format, .. } = command {
                *number_format = Some(NumberFormatLayout {
                    left: 2.0,
                    width,
                    parts: Vec::new(),
                    general: None,
                    overflow,
                });
            }
        }
        let page = translate_sheet(&display_list(vec![wrapped, formatted, overflowing])).unwrap();
        assert_eq!(page.skipped.total(), 0);
    }

    fn wrapped_glyph_runs(max_lines: Option<u32>, zoom: f32) -> usize {
        let wrap = serde_json::json!({
            "width": 100.0,
            "lineHeight": 12.0,
            "valign": "center",
            "maxLines": max_lines,
        });
        let mut wrapped = text("a\nb\nc\nd");
        if let DrawCmd::Text { y, wrap: slot, .. } = &mut wrapped {
            *y = 30.0;
            *slot = Some(serde_json::from_value(wrap).unwrap());
        }
        let dl = xlsx_render::scaled(display_list(vec![wrapped]), zoom);
        let page = translate_sheet(&dl).unwrap();
        page.scene.encoding().resources.glyph_runs.len()
    }

    #[test]
    fn wrapped_text_paints_at_most_the_lines_its_display_list_keeps() {
        let kept = [Some(1), Some(2), Some(u32::MAX), None].map(|max| wrapped_glyph_runs(max, 1.0));
        assert_eq!(kept, [1, 2, 4, 4]);
    }

    #[test]
    fn wrapped_text_keeps_the_same_lines_at_every_zoom() {
        let runs = [1.0, 2.0, 4.0].map(|zoom| wrapped_glyph_runs(Some(2), zoom));
        assert_eq!(runs, [2, 2, 2]);
    }

    #[test]
    fn underline_kinds_draw_one_or_two_bars() {
        let edges = |underline: bool, style: Option<RunUnderline>| {
            let mut command = text("Total");
            if let DrawCmd::Text {
                underline: set,
                underline_style,
                ..
            } = &mut command
            {
                *set = underline;
                *underline_style = style;
            }
            let page = translate_sheet(&display_list(vec![command])).unwrap();
            let points: Vec<(f32, f32)> = page
                .scene
                .encoding()
                .path_data
                .as_chunks::<2>()
                .0
                .iter()
                .map(|point| (f32::from_bits(point[0]), f32::from_bits(point[1])))
                .filter(|&(_, y)| y > 0.0 && y < 60.0)
                .collect();
            let mut xs: Vec<f32> = points.iter().map(|point| point.0).collect();
            let mut ys: Vec<f32> = points.iter().map(|point| point.1).collect();
            xs.sort_by(f32::total_cmp);
            xs.dedup();
            ys.sort_by(f32::total_cmp);
            ys.dedup();
            (xs, ys)
        };
        assert!(edges(false, None).1.is_empty());
        assert!(edges(false, Some(RunUnderline::Double)).1.is_empty());
        let single = edges(true, None);
        assert_eq!(single.1.len(), 2);
        assert_eq!(edges(true, Some(RunUnderline::SingleAccounting)), single);
        let double = edges(true, Some(RunUnderline::Double));
        assert_eq!(double.1.len(), 4);
        assert_eq!(edges(true, Some(RunUnderline::DoubleAccounting)), double);
    }

    #[test]
    fn rotated_and_stacked_text_become_counted_placeholders() {
        let mut rotated = text("Rotated");
        let mut stacked = text("Stacked");
        if let DrawCmd::Text { rotation_deg, .. } = &mut rotated {
            *rotation_deg = Some(45.0);
        }
        if let DrawCmd::Text { stacked: flag, .. } = &mut stacked {
            *flag = true;
        }
        let page = translate_sheet(&display_list(vec![rotated, stacked])).unwrap();
        assert_eq!(page.skipped.counts.get("text"), Some(&2));
        assert!(
            page.skipped
                .reasons
                .keys()
                .any(|reason| reason.contains("rotated 45 degrees"))
        );
        assert!(
            page.skipped
                .reasons
                .keys()
                .any(|reason| reason.contains("stacked text"))
        );
    }

    const RED: u32 = 0xff00_00ff;
    const BLACK: u32 = 0xff00_0000;

    fn span(start: u32, end: u32) -> TextRun {
        TextRun {
            start,
            end,
            ..TextRun::default()
        }
    }

    fn red_bold(start: u32, end: u32) -> TextRun {
        TextRun {
            bold: Some(true),
            color: Some("#ff0000".into()),
            ..span(start, end)
        }
    }

    fn with_runs(mut command: DrawCmd, runs: Vec<TextRun>) -> DrawCmd {
        if let DrawCmd::Text { runs: slot, .. } = &mut command {
            *slot = runs;
        }
        command
    }

    #[derive(Debug, PartialEq)]
    struct Painted {
        colors: Vec<u32>,
        pens: Vec<f32>,
        baselines: Vec<f32>,
        sizes: Vec<f32>,
        clips: u32,
        skipped: usize,
    }

    fn painted(command: DrawCmd) -> Painted {
        let page = translate_sheet(&display_list(vec![command])).unwrap();
        let encoding = page.scene.encoding();
        let runs = &encoding.resources.glyph_runs;
        Painted {
            colors: encoding
                .draw_data
                .iter()
                .copied()
                .filter(|word| [RED, BLACK].contains(word))
                .collect(),
            pens: runs
                .iter()
                .map(|run| run.transform.translation[0])
                .collect(),
            baselines: runs
                .iter()
                .map(|run| run.transform.translation[1])
                .collect(),
            sizes: runs.iter().map(|run| run.font_size).collect(),
            clips: encoding.n_clips,
            skipped: page.skipped.total(),
        }
    }

    #[test]
    fn runs_paint_a_glyph_run_per_piece_in_its_colour() {
        let plain = painted(text("ABCD"));
        assert_eq!(plain.colors, vec![BLACK]);
        let larger = TextRun {
            font_size: Some(14.0),
            ..span(2, 4)
        };
        let rich = painted(with_runs(text("ABCD"), vec![red_bold(0, 2), larger]));
        let ab = measure_text("AB", 11.0);
        assert_eq!(rich.colors, vec![RED, RED, BLACK]);
        assert_eq!(rich.pens, vec![4.0, 4.0, 4.0 + ab]);
        assert_eq!(
            rich.sizes,
            vec![11.0 * PX_PER_PT, 11.0 * PX_PER_PT, 14.0 * PX_PER_PT]
        );
        assert_eq!((rich.clips, rich.skipped), (plain.clips, 0));
    }

    #[test]
    fn text_without_runs_or_with_its_own_style_paints_as_before() {
        let plain = painted(text("ABCD"));
        assert_eq!(plain.pens, vec![4.0]);
        assert_eq!(painted(with_runs(text("ABCD"), Vec::new())), plain);
        assert_eq!(
            painted(with_runs(text("ABCD"), vec![span(0, 2), span(2, 4)])),
            plain
        );
    }

    #[test]
    fn a_superscript_run_paints_at_its_own_size_on_the_common_baseline() {
        let raised = TextRun {
            baseline: Some(TextRunBaseline::Superscript),
            ..red_bold(0, 2)
        };
        assert_eq!(
            painted(with_runs(text("ABCD"), vec![raised])),
            painted(with_runs(text("ABCD"), vec![red_bold(0, 2)]))
        );
    }

    #[test]
    fn a_wrapped_command_paints_each_line_s_pieces_in_their_own_colours_and_sizes() {
        let mut wrapped = text("AB CDE FG");
        if let DrawCmd::Text { wrap, .. } = &mut wrapped {
            *wrap = Some(TextWrap {
                width: measure_text("CDE", 14.0) + 1.0,
                line_height: 16.0,
                valign: TextValign::Top,
                max_lines: None,
            });
        }
        let larger = TextRun {
            font_size: Some(14.0),
            ..span(3, 9)
        };
        let rich = painted(with_runs(wrapped, vec![red_bold(0, 2), larger]));
        assert_eq!(rich.colors, vec![RED, RED, BLACK, BLACK]);
        assert_eq!(rich.pens, vec![4.0, 4.0, 4.0, 4.0]);
        assert_eq!(rich.baselines, vec![20.0, 20.0, 36.0, 52.0]);
        let (small, large) = (11.0 * PX_PER_PT, 14.0 * PX_PER_PT);
        assert_eq!(rich.sizes, vec![small, small, large, large]);
        assert_eq!(rich.skipped, 0);
    }

    #[test]
    fn rotated_and_stacked_text_paints_as_without_runs() {
        let mut rotated = text("ABCD");
        let mut stacked = text("ABCD");
        if let DrawCmd::Text { rotation_deg, .. } = &mut rotated {
            *rotation_deg = Some(90.0);
        }
        if let DrawCmd::Text { stacked: flag, .. } = &mut stacked {
            *flag = true;
        }
        for command in [rotated, stacked] {
            assert_eq!(
                painted(with_runs(command.clone(), vec![red_bold(0, 2)])),
                painted(command)
            );
        }
    }

    #[test]
    fn right_to_left_text_without_levels_paints_as_without_runs() {
        for whole in ["שלום עולם", "abc אבג 123", "مرحبا"] {
            assert_eq!(
                painted(with_runs(text(whole), vec![red_bold(0, 2)])),
                painted(text(whole)),
                "{whole:?}"
            );
        }
    }

    #[test]
    fn a_boundary_inside_a_combining_mark_or_surrogate_pair_paints_all_the_text() {
        let red = |start, end| TextRun {
            color: Some("#ff0000".into()),
            ..span(start, end)
        };
        let mark = painted(with_runs(text("e\u{301}x"), vec![red(1, 3)]));
        assert_eq!(mark.colors, vec![BLACK, RED]);
        assert_eq!(mark.pens, vec![4.0, 4.0 + measure_text("e", 11.0)]);
        let pair = painted(with_runs(text("A😀B"), vec![red(0, 2)]));
        assert_eq!(pair.colors, vec![RED, BLACK]);
        assert_eq!(pair.pens, vec![4.0, 4.0 + measure_text("A", 11.0)]);
        let ligature = painted(with_runs(text("office"), vec![red(0, 2)]));
        assert_eq!(ligature.pens, vec![4.0, 4.0 + measure_text("of", 11.0)]);
    }

    #[test]
    fn a_narrow_clip_wraps_every_piece_in_one_clip_layer() {
        let narrow = |mut command: DrawCmd| {
            if let DrawCmd::Text { clip, .. } = &mut command {
                clip.w = 12.0;
            }
            command
        };
        let runs = vec![red_bold(0, 2), span(2, 4)];
        let plain = painted(narrow(text("ABCD")));
        let rich = painted(narrow(with_runs(text("ABCD"), runs.clone())));
        assert_eq!(rich.clips, plain.clips);
        assert_eq!(rich, painted(with_runs(text("ABCD"), runs)));
    }

    #[test]
    fn malformed_color_becomes_a_counted_placeholder() {
        let page = translate_sheet(&display_list(vec![DrawCmd::FillRect {
            x: 2.0,
            y: 2.0,
            w: 20.0,
            h: 10.0,
            color: "red".into(),
            clip: None,
        }]))
        .unwrap();
        assert_eq!(page.skipped.total(), 1);
        assert_eq!(page.skipped.counts.get("fillRect"), Some(&1));
        assert!(
            page.skipped
                .reasons
                .keys()
                .any(|reason| reason.contains("invalid XLSX color"))
        );
    }

    #[test]
    fn unknown_line_style_becomes_a_counted_placeholder() {
        let page = translate_sheet(&display_list(vec![DrawCmd::Line {
            x1: 2.0,
            y1: 2.0,
            x2: 20.0,
            y2: 2.0,
            width: 1.0,
            color: "#000000".into(),
            style: Some("future-style".into()),
            rail: None,
            clip: None,
        }]))
        .unwrap();
        assert_eq!(page.skipped.total(), 1);
        assert_eq!(page.skipped.counts.get("line"), Some(&1));
        assert!(
            page.skipped
                .reasons
                .keys()
                .any(|reason| reason.contains("future-style"))
        );
    }
}
