//! Before and after renders joined into one image, and outlines drawn on one.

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

/// Pixels between the two images of a side-by-side or stacked view.
pub const GUTTER: u32 = 8;
/// Thickness in pixels of an outline, drawn along the inside edge of the area it marks.
pub const OUTLINE_WIDTH: u32 = 2;
/// The colour of an outline.
pub const OUTLINE: [u8; 4] = [255, 0, 0, 255];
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

/// `bytes` with a [`OUTLINE_WIDTH`] frame in [`OUTLINE`] drawn along the inside edge of each of
/// `areas` (`[x, y, width, height]` in pixels), clipped to the image.
pub fn outline_png(bytes: &[u8], areas: &[[u32; 4]]) -> Result<Vec<u8>, String> {
    let mut raster = decode(bytes)?;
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
    encode(&raster)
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
        let mut mark = |raster: &mut Raster, x: u32, y: u32| {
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
}
