//! Before and after renders joined into one image, and outlines drawn on one.

use crate::caption;

/// How a change is shown in one image.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum CompareView {
    /// The before image, a gutter, then the after image.
    SideBySide,
    /// The before image, a gutter, then the after image below it.
    Stacked,
    /// The after image with the changed areas outlined.
    Highlight,
}

/// What a comparison view adds around and on the compared images. `Highlight` always outlines
/// the changed areas, whatever `changes` says.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct CompareOptions {
    /// A "Before" and an "After" caption in a band above each half, an "After" caption on a
    /// highlight.
    pub labels: bool,
    /// A thin neutral frame around each half.
    pub borders: bool,
    /// The changed areas outlined on the after half of a side-by-side or stacked view.
    pub changes: bool,
}

impl Default for CompareOptions {
    fn default() -> Self {
        Self {
            labels: true,
            borders: true,
            changes: true,
        }
    }
}

impl CompareOptions {
    /// Nothing added: the images as they are, plus the outlines of a highlight.
    pub const PLAIN: Self = Self {
        labels: false,
        borders: false,
        changes: false,
    };
}

/// A rectangle of an image in pixels.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct PixelRect {
    pub x: u32,
    pub y: u32,
    pub width: u32,
    pub height: u32,
}

/// Where the halves of a composed view lie in its image, each without its frame and caption.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Compared {
    /// Absent on a highlight.
    pub before: Option<PixelRect>,
    pub after: PixelRect,
}

/// Pixels between the two images of a side-by-side or stacked view.
pub const GUTTER: u32 = 8;
/// Thickness in pixels of an outline, drawn along the inside edge of the area it marks.
pub const OUTLINE_WIDTH: u32 = 2;
/// The colour of an outline.
pub const OUTLINE: [u8; 4] = [255, 0, 0, 255];
/// The colour of the frame around a half.
pub const FRAME: [u8; 4] = [150, 150, 150, 255];
/// The colour of a caption.
pub const CAPTION: [u8; 4] = [51, 51, 51, 255];
const GUTTER_FILL: [u8; 4] = [224, 224, 224, 255];
const MAX_PIXELS: usize = 1 << 28;

struct Raster {
    width: u32,
    height: u32,
    pixels: Vec<u8>,
}

fn decode(bytes: &[u8]) -> Result<Raster, String> {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .map_err(|error| error.to_string())?;
    let (color, depth) = reader.output_color_type();
    if color != png::ColorType::Rgba || depth != png::BitDepth::Eight {
        return Err("a compared image must be an 8-bit RGBA PNG".to_owned());
    }
    let mut pixels = vec![0; reader.output_buffer_size().ok_or("image is too large")?];
    let info = reader
        .next_frame(&mut pixels)
        .map_err(|error| error.to_string())?;
    Ok(Raster {
        width: info.width,
        height: info.height,
        pixels,
    })
}

fn encode(raster: &Raster) -> Result<Vec<u8>, String> {
    let mut data = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut data, raster.width, raster.height);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        encoder.set_compression(png::Compression::Fast);
        let mut writer = encoder.write_header().map_err(|error| error.to_string())?;
        writer
            .write_image_data(&raster.pixels)
            .map_err(|error| error.to_string())?;
    }
    Ok(data)
}

fn blit(canvas: &mut Raster, source: &Raster, x: u32, y: u32) {
    let row = source.width as usize * 4;
    for line in 0..source.height as usize {
        let to = ((y as usize + line) * canvas.width as usize + x as usize) * 4;
        canvas.pixels[to..to + row].copy_from_slice(&source.pixels[line * row..(line + 1) * row]);
    }
}

/// `before` and `after` on one canvas, each unchanged, top-left aligned and [`GUTTER`] apart:
/// `before` first, `after` to its right or, when `stacked`, below it.
pub fn compose_png(before: &[u8], after: &[u8], stacked: bool) -> Result<Vec<u8>, String> {
    let (before, after) = (decode(before)?, decode(after)?);
    let (width, height) = if stacked {
        (
            Some(before.width.max(after.width)),
            before
                .height
                .checked_add(GUTTER)
                .and_then(|height| height.checked_add(after.height)),
        )
    } else {
        (
            before
                .width
                .checked_add(GUTTER)
                .and_then(|width| width.checked_add(after.width)),
            Some(before.height.max(after.height)),
        )
    };
    let (Some(width), Some(height)) = (width, height) else {
        return Err("the compared images are too large".to_owned());
    };
    if (width as usize).saturating_mul(height as usize) > MAX_PIXELS {
        return Err("the compared images are too large".to_owned());
    }
    let mut canvas = Raster {
        width,
        height,
        pixels: GUTTER_FILL.repeat(width as usize * height as usize),
    };
    blit(&mut canvas, &before, 0, 0);
    if stacked {
        blit(&mut canvas, &after, 0, before.height + GUTTER);
    } else {
        blit(&mut canvas, &after, before.width + GUTTER, 0);
    }
    encode(&canvas)
}

fn draw_outlines(raster: &mut Raster, areas: &[[u32; 4]]) {
    let (width, height) = (u64::from(raster.width), u64::from(raster.height));
    let edge = u64::from(OUTLINE_WIDTH);
    for [x, y, w, h] in areas.iter().map(|area| area.map(u64::from)) {
        for row in y..(y + h).min(height) {
            for column in x..(x + w).min(width) {
                let inside = column >= x + edge
                    && column + edge < x + w
                    && row >= y + edge
                    && row + edge < y + h;
                if !inside {
                    let at = (row * width + column) as usize * 4;
                    raster.pixels[at..at + 4].copy_from_slice(&OUTLINE);
                }
            }
        }
    }
}

/// `bytes` with a [`OUTLINE_WIDTH`] frame in [`OUTLINE`] drawn along the inside edge of each of
/// `areas` (`[x, y, width, height]` in pixels), clipped to the image.
pub fn outline_png(bytes: &[u8], areas: &[[u32; 4]]) -> Result<Vec<u8>, String> {
    let mut raster = decode(bytes)?;
    draw_outlines(&mut raster, areas);
    encode(&raster)
}

fn fill(canvas: &mut Raster, [x, y, width, height]: [u32; 4], color: [u8; 4]) {
    for row in y..(y + height).min(canvas.height) {
        for column in x..(x + width).min(canvas.width) {
            let at = (row * canvas.width + column) as usize * 4;
            canvas.pixels[at..at + 4].copy_from_slice(&color);
        }
    }
}

struct Cell {
    caption: &'static str,
    crop: Raster,
}

/// `before` and `after` composed as `view` and `options` ask, with the changed areas `changed`
/// of `after` (`[x, y, width, height]` in its pixels) outlined on its half; `scale` sizes the
/// captions and frames. Each half keeps its pixels: the caption band lies above its frame and
/// the frame around it, never over it. A highlight shows `after` alone and ignores `before`.
pub fn compose_view(
    before: &[u8],
    after: &[u8],
    view: CompareView,
    changed: &[[u32; 4]],
    scale: f32,
    options: &CompareOptions,
) -> Result<(Vec<u8>, Compared), String> {
    let scale = if scale.is_finite() && scale > 0.0 {
        scale
    } else {
        1.0
    };
    let unit = ((2.0 * scale).round() as u32).clamp(1, 8);
    let edge = if options.borders {
        (scale.round() as u32).clamp(1, 8)
    } else {
        0
    };
    let band = if options.labels {
        (caption::GLYPH_HEIGHT + 4) * unit
    } else {
        0
    };
    let highlight = matches!(view, CompareView::Highlight);
    let mut after = decode(after)?;
    if highlight || options.changes {
        draw_outlines(&mut after, changed);
    }
    let mut cells = Vec::new();
    if !highlight {
        cells.push(Cell {
            caption: "Before",
            crop: decode(before)?,
        });
    }
    cells.push(Cell {
        caption: "After",
        crop: after,
    });
    let stacked = matches!(view, CompareView::Stacked);
    let (mut width, mut height) = (0u64, 0u64);
    let mut places = Vec::new();
    let caption_width = |caption: &str| -> u64 {
        if !options.labels {
            return 0;
        }
        let columns = caption::dots(caption)
            .iter()
            .map(|(column, _)| column + 1)
            .max()
            .unwrap_or(0);
        u64::from((columns + 4) * unit)
    };
    let mut widths = Vec::new();
    for cell in &cells {
        let cell_width =
            (u64::from(cell.crop.width) + 2 * u64::from(edge)).max(caption_width(cell.caption));
        widths.push(cell_width);
        let cell_height = u64::from(cell.crop.height) + 2 * u64::from(edge) + u64::from(band);
        let (x, y) = if stacked {
            (
                0,
                if places.is_empty() {
                    0
                } else {
                    height + u64::from(GUTTER)
                },
            )
        } else {
            (
                if places.is_empty() {
                    0
                } else {
                    width + u64::from(GUTTER)
                },
                0,
            )
        };
        places.push((x, y));
        width = width.max(x + cell_width);
        height = height.max(y + cell_height);
    }
    if width > u64::from(u32::MAX)
        || height > u64::from(u32::MAX)
        || width.saturating_mul(height) > MAX_PIXELS as u64
    {
        return Err("the compared images are too large".to_owned());
    }
    let mut canvas = Raster {
        width: width as u32,
        height: height as u32,
        pixels: GUTTER_FILL.repeat((width * height) as usize),
    };
    let mut rects = Vec::new();
    for ((cell, (x, y)), cell_width) in cells.iter().zip(places).zip(widths) {
        let (x, y) = (x as u32, y as u32);
        let crop = [x + edge, y + band + edge, cell.crop.width, cell.crop.height];
        if options.borders {
            fill(
                &mut canvas,
                [
                    x,
                    y + band,
                    cell.crop.width + 2 * edge,
                    cell.crop.height + 2 * edge,
                ],
                FRAME,
            );
        }
        blit(&mut canvas, &cell.crop, crop[0], crop[1]);
        if options.labels {
            let right = x + cell_width as u32;
            for (column, row) in caption::dots(cell.caption) {
                let left = x + 2 * unit + column * unit;
                let top = y + 2 * unit + row * unit;
                fill(
                    &mut canvas,
                    [left, top, unit.min(right.saturating_sub(left)), unit],
                    CAPTION,
                );
            }
        }
        rects.push(PixelRect {
            x: crop[0],
            y: crop[1],
            width: crop[2],
            height: crop[3],
        });
    }
    let compared = Compared {
        after: rects.pop().expect("an after half"),
        before: rects.pop(),
    };
    Ok((encode(&canvas)?, compared))
}

/// A `width` x `height` image of the gutter colour, standing in for a side that does not exist.
pub fn blank_png(width: u32, height: u32) -> Result<Vec<u8>, String> {
    if width == 0 || height == 0 || (width as usize).saturating_mul(height as usize) > MAX_PIXELS {
        return Err("a blank image needs a size within the image limits".to_owned());
    }
    encode(&Raster {
        width,
        height,
        pixels: GUTTER_FILL.repeat(width as usize * height as usize),
    })
}

const TILE: u32 = 8;

/// The rectangles of `after` (`[x, y, width, height]` in pixels) that differ from `before`, laid
/// over each other from the top left; what `before` does not cover counts as different.
/// Differing pixels in touching 8-pixel tiles share one rectangle.
pub fn changed_areas(before: &[u8], after: &[u8]) -> Result<Vec<[u32; 4]>, String> {
    let (before, after) = (decode(before)?, decode(after)?);
    let (columns, rows) = (after.width.div_ceil(TILE), after.height.div_ceil(TILE));
    let mut tiles: Vec<Option<[u32; 4]>> = vec![None; columns as usize * rows as usize];
    for y in 0..after.height {
        for x in 0..after.width {
            let at = (y * after.width + x) as usize * 4;
            let same = x < before.width && y < before.height && {
                let there = (y * before.width + x) as usize * 4;
                before.pixels[there..there + 4] == after.pixels[at..at + 4]
            };
            if same {
                continue;
            }
            let tile = &mut tiles[((y / TILE) * columns + x / TILE) as usize];
            let [left, top, right, bottom] = tile.get_or_insert([x, y, x, y]);
            *left = (*left).min(x);
            *top = (*top).min(y);
            *right = (*right).max(x);
            *bottom = (*bottom).max(y);
        }
    }
    let mut seen = vec![false; tiles.len()];
    let mut areas = Vec::new();
    for start in 0..tiles.len() {
        if seen[start] || tiles[start].is_none() {
            continue;
        }
        let mut stack = vec![start];
        seen[start] = true;
        let mut hull = tiles[start].unwrap();
        while let Some(tile) = stack.pop() {
            let (column, row) = (
                (tile as u32 % columns) as i64,
                (tile as u32 / columns) as i64,
            );
            for (dx, dy) in (-1..=1).flat_map(|dx| (-1..=1).map(move |dy| (dx, dy))) {
                let (next_column, next_row) = (column + dx, row + dy);
                if next_column < 0
                    || next_row < 0
                    || next_column >= i64::from(columns)
                    || next_row >= i64::from(rows)
                {
                    continue;
                }
                let next = (next_row * i64::from(columns) + next_column) as usize;
                if seen[next] {
                    continue;
                }
                if let Some([left, top, right, bottom]) = tiles[next] {
                    seen[next] = true;
                    hull = [
                        hull[0].min(left),
                        hull[1].min(top),
                        hull[2].max(right),
                        hull[3].max(bottom),
                    ];
                    stack.push(next);
                }
            }
        }
        areas.push([
            hull[0],
            hull[1],
            hull[2] - hull[0] + 1,
            hull[3] - hull[1] + 1,
        ]);
    }
    Ok(areas)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn solid(width: u32, height: u32, rgba: [u8; 4]) -> Vec<u8> {
        encode(&Raster {
            width,
            height,
            pixels: rgba.repeat(width as usize * height as usize),
        })
        .unwrap()
    }

    #[test]
    fn side_by_side_keeps_each_image_whole() {
        let (red, blue) = ([255, 0, 0, 255], [0, 0, 255, 255]);
        let composed =
            decode(&compose_png(&solid(4, 3, red), &solid(2, 5, blue), false).unwrap()).unwrap();
        assert_eq!((composed.width, composed.height), (4 + GUTTER + 2, 5));
        let at = |x: u32, y: u32| {
            let at = (y * composed.width + x) as usize * 4;
            composed.pixels[at..at + 4].to_vec()
        };
        assert_eq!(at(3, 2), red);
        assert_eq!(at(4, 0), GUTTER_FILL);
        assert_eq!(at(4 + GUTTER, 4), blue);
        assert_eq!(at(0, 4), GUTTER_FILL);
    }

    #[test]
    fn stacked_puts_the_after_image_below() {
        let composed = decode(
            &compose_png(
                &solid(4, 3, [1, 2, 3, 255]),
                &solid(6, 2, [9, 9, 9, 255]),
                true,
            )
            .unwrap(),
        )
        .unwrap();
        assert_eq!((composed.width, composed.height), (6, 3 + GUTTER + 2));
        let at = ((3 + GUTTER) * composed.width) as usize * 4;
        assert_eq!(&composed.pixels[at..at + 4], &[9, 9, 9, 255]);
    }

    #[test]
    fn an_outline_runs_along_the_inside_edge_of_its_area() {
        let white = [255, 255, 255, 255];
        let drawn = decode(&outline_png(&solid(20, 20, white), &[[2, 5, 8, 6]]).unwrap()).unwrap();
        let at = |x: u32, y: u32| {
            let at = (y * 20 + x) as usize * 4;
            drawn.pixels[at..at + 4].to_vec()
        };
        assert_eq!(at(2, 7), OUTLINE);
        assert_eq!(at(3, 7), OUTLINE);
        assert_eq!(at(4, 7), white);
        assert_eq!(at(9, 7), OUTLINE);
        assert_eq!(at(5, 5), OUTLINE);
        assert_eq!(at(5, 6), OUTLINE);
        assert_eq!(at(5, 7), white);
        assert_eq!(at(5, 10), OUTLINE);
        assert_eq!(at(1, 7), white);
        assert_eq!(at(10, 7), white);
        assert_eq!(at(5, 4), white);
        assert_eq!(at(5, 11), white);
    }

    #[test]
    fn changed_areas_group_touching_differences() {
        let white = [255, 255, 255, 255];
        let mut left = Raster {
            width: 40,
            height: 24,
            pixels: white.repeat(40 * 24),
        };
        let mut right = Raster {
            width: 40,
            height: 24,
            pixels: left.pixels.clone(),
        };
        let mark = |raster: &mut Raster, x: u32, y: u32| {
            let at = (y * 40 + x) as usize * 4;
            raster.pixels[at..at + 4].copy_from_slice(&[0, 0, 0, 255]);
        };
        mark(&mut right, 2, 3);
        mark(&mut right, 9, 4);
        mark(&mut right, 35, 20);
        mark(&mut left, 10, 4);
        let areas = changed_areas(&encode(&left).unwrap(), &encode(&right).unwrap()).unwrap();
        assert_eq!(areas, vec![[2, 3, 9, 2], [35, 20, 1, 1]]);
        let taller = encode(&Raster {
            width: 40,
            height: 10,
            pixels: white.repeat(400),
        })
        .unwrap();
        let areas = changed_areas(&taller, &encode(&left).unwrap()).unwrap();
        assert_eq!(areas, vec![[0, 4, 40, 20]]);
    }

    fn at(raster: &Raster, x: u32, y: u32) -> [u8; 4] {
        let at = (y * raster.width + x) as usize * 4;
        raster.pixels[at..at + 4].try_into().unwrap()
    }

    const WHITE: [u8; 4] = [255, 255, 255, 255];
    const BLACK: [u8; 4] = [0, 0, 0, 255];

    fn compose(
        view: CompareView,
        changed: &[[u32; 4]],
        options: &CompareOptions,
    ) -> (Raster, Compared) {
        let before = solid(40, 30, WHITE);
        let after = solid(40, 30, BLACK);
        let (png, compared) = compose_view(&before, &after, view, changed, 1.0, options).unwrap();
        (decode(&png).unwrap(), compared)
    }

    #[test]
    fn without_options_a_view_is_the_plain_composition() {
        let (before, after) = (solid(40, 30, WHITE), solid(36, 34, BLACK));
        for stacked in [false, true] {
            let view = if stacked {
                CompareView::Stacked
            } else {
                CompareView::SideBySide
            };
            let (png, compared) = compose_view(
                &before,
                &after,
                view,
                &[[1, 1, 5, 5]],
                1.0,
                &CompareOptions::PLAIN,
            )
            .unwrap();
            assert_eq!(png, compose_png(&before, &after, stacked).unwrap());
            assert_eq!(
                compared.before.unwrap(),
                PixelRect {
                    x: 0,
                    y: 0,
                    width: 40,
                    height: 30
                }
            );
            let origin = if stacked {
                (0, 30 + GUTTER)
            } else {
                (40 + GUTTER, 0)
            };
            assert_eq!(
                compared.after,
                PixelRect {
                    x: origin.0,
                    y: origin.1,
                    width: 36,
                    height: 34
                }
            );
        }
        let (png, compared) = compose_view(
            &before,
            &after,
            CompareView::Highlight,
            &[[2, 3, 10, 9]],
            1.0,
            &CompareOptions::PLAIN,
        )
        .unwrap();
        assert_eq!(png, outline_png(&after, &[[2, 3, 10, 9]]).unwrap());
        assert_eq!(compared.before, None);
        assert_eq!(
            compared.after,
            PixelRect {
                x: 0,
                y: 0,
                width: 36,
                height: 34
            }
        );
    }

    #[test]
    fn captions_sit_in_a_band_above_each_half() {
        let options = CompareOptions {
            borders: false,
            changes: false,
            ..CompareOptions::default()
        };
        let (side, compared) = compose(CompareView::SideBySide, &[], &options);
        let after = compared.after;
        assert_eq!(compared.before.unwrap().y, after.y);
        assert!(after.y > 0);
        assert_eq!(side.height, after.y + 30);
        for half in [compared.before.unwrap(), after] {
            let dark = (0..half.y)
                .flat_map(|y| (half.x..half.x + half.width).map(move |x| (x, y)))
                .filter(|&(x, y)| at(&side, x, y) == CAPTION)
                .count();
            assert!(dark > 20, "{dark}");
            for y in half.y..half.y + half.height {
                for x in half.x..half.x + half.width {
                    assert_ne!(at(&side, x, y), CAPTION);
                }
            }
        }
        let (stacked, compared) = compose(CompareView::Stacked, &[], &options);
        let before = compared.before.unwrap();
        assert_eq!(stacked.height, compared.after.y + 30);
        assert!(compared.after.y > before.y + 30 + GUTTER);
        assert!((0..before.y).any(|y| (0..40).any(|x| at(&stacked, x, y) == CAPTION)));
        assert!(
            (before.y + 30..compared.after.y)
                .any(|y| (0..40).any(|x| at(&stacked, x, y) == CAPTION))
        );
        let (_, highlight) = compose(CompareView::Highlight, &[], &options);
        assert_eq!(highlight.before, None);
        assert_eq!(highlight.after.x, 0);
        assert!(highlight.after.y > 0);
    }

    #[test]
    fn a_frame_surrounds_each_half_outside_its_pixels() {
        let options = CompareOptions {
            labels: false,
            changes: false,
            ..CompareOptions::default()
        };
        let (image, compared) = compose(CompareView::SideBySide, &[], &options);
        for (half, color) in [(compared.before.unwrap(), WHITE), (compared.after, BLACK)] {
            assert_eq!(at(&image, half.x - 1, half.y + 5), FRAME);
            assert_eq!(at(&image, half.x + half.width, half.y + 5), FRAME);
            assert_eq!(at(&image, half.x + 5, half.y - 1), FRAME);
            assert_eq!(at(&image, half.x + 5, half.y + half.height), FRAME);
            assert_eq!(at(&image, half.x, half.y), color);
            assert_eq!(
                at(&image, half.x + half.width - 1, half.y + half.height - 1),
                color
            );
        }
        assert_eq!((image.width, image.height), (2 * 42 + GUTTER, 32));
    }

    #[test]
    fn changed_areas_are_outlined_on_the_after_half_only_when_asked() {
        let changed = [[4, 6, 12, 10]];
        let plain = CompareOptions {
            labels: false,
            borders: false,
            changes: false,
        };
        let asked = CompareOptions {
            changes: true,
            ..plain
        };
        let (off, _) = compose(CompareView::SideBySide, &changed, &plain);
        let (on, compared) = compose(CompareView::SideBySide, &changed, &asked);
        let after = compared.after;
        assert_eq!(at(&off, after.x + 4, after.y + 6), BLACK);
        assert_eq!(at(&on, after.x + 4, after.y + 6), OUTLINE);
        assert_eq!(at(&on, after.x + 8, after.y + 11), BLACK);
        let before = compared.before.unwrap();
        assert_eq!(at(&on, before.x + 4, before.y + 6), WHITE);
        let (highlight, _) = compose(CompareView::Highlight, &changed, &plain);
        assert_eq!(at(&highlight, 4, 6), OUTLINE);
    }

    #[test]
    fn a_narrow_half_keeps_its_whole_caption() {
        let (before, after) = (solid(6, 20, WHITE), solid(6, 20, BLACK));
        let dots = (caption::dots("Before").len() + caption::dots("After").len()) as u32;
        for view in [CompareView::SideBySide, CompareView::Stacked] {
            let (png, compared) =
                compose_view(&before, &after, view, &[], 1.0, &CompareOptions::default()).unwrap();
            let image = decode(&png).unwrap();
            let lit = image
                .pixels
                .as_chunks::<4>()
                .0
                .iter()
                .filter(|pixel| **pixel == CAPTION)
                .count() as u32;
            assert_eq!(lit, dots * 4);
            for (half, color) in [(compared.before.unwrap(), WHITE), (compared.after, BLACK)] {
                assert_eq!((half.width, half.height), (6, 20));
                assert_eq!(at(&image, half.x, half.y), color);
                assert_eq!(at(&image, half.x + 5, half.y + 19), color);
                assert_eq!(at(&image, half.x + 6, half.y + 5), FRAME);
            }
        }
    }

    #[test]
    fn captions_and_frames_grow_with_the_scale() {
        let (before, after) = (solid(200, 100, WHITE), solid(200, 100, BLACK));
        let band = |scale: f32| {
            let (png, compared) = compose_view(
                &before,
                &after,
                CompareView::SideBySide,
                &[],
                scale,
                &CompareOptions::default(),
            )
            .unwrap();
            decode(&png).unwrap();
            compared.after.y
        };
        assert!(band(2.0) > band(1.0));
        assert!(band(1.0) > band(0.5));
    }
}
