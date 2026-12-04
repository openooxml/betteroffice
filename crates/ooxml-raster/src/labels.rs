//! Short id tags and outlines drawn over a rendered PNG, and the regions they stand for.

use serde::{Deserialize, Serialize};

/// A rectangle in image pixels from the top-left corner.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct Bounds {
    pub x: f32,
    pub y: f32,
    pub width: f32,
    pub height: f32,
}

impl Bounds {
    pub fn contains(&self, x: f32, y: f32) -> bool {
        x >= self.x && y >= self.y && x < self.x + self.width && y < self.y + self.height
    }

    pub fn center(&self) -> (f32, f32) {
        (self.x + self.width / 2.0, self.y + self.height / 2.0)
    }

    pub fn area(&self) -> f32 {
        self.width * self.height
    }

    pub fn scaled(&self, factor: f32) -> Self {
        Self {
            x: self.x * factor,
            y: self.y * factor,
            width: self.width * factor,
            height: self.height * factor,
        }
    }

    pub fn union(&self, other: &Self) -> Self {
        let left = self.x.min(other.x);
        let top = self.y.min(other.y);
        let right = (self.x + self.width).max(other.x + other.width);
        let bottom = (self.y + self.height).max(other.y + other.height);
        Self {
            x: left,
            y: top,
            width: right - left,
            height: bottom - top,
        }
    }
}

/// An element of a render: its short label, the anchor an edit takes, and where it lies.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Region<A> {
    pub label: String,
    pub anchor: A,
    pub bounds: Bounds,
}

/// What to draw for each region.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelStyle {
    /// The label on a tag in the region's top-left corner.
    #[default]
    Tag,
    Outline,
    Both,
}

/// The smallest region holding the point; the later one when two are equally small.
pub fn smallest_at<A>(regions: &[Region<A>], x: f32, y: f32) -> Option<&Region<A>> {
    if !x.is_finite() || !y.is_finite() {
        return None;
    }
    regions
        .iter()
        .filter(|region| region.bounds.contains(x, y))
        .min_by(|left, right| {
            left.bounds
                .area()
                .total_cmp(&right.bounds.area())
                .then(std::cmp::Ordering::Greater)
        })
}

/// The word around the caret at UTF-16 offset `at` of `text`, or the empty range at `at` when no
/// word touches it.
pub fn word_span(text: &str, at: u32) -> (u32, u32) {
    let mut units = 0u32;
    let mut chars: Vec<(u32, u32, bool)> = Vec::new();
    for ch in text.chars() {
        let len = ch.len_utf16() as u32;
        chars.push((units, units + len, ch.is_alphanumeric() || ch == '_'));
        units += len;
    }
    let word = |index: usize| chars.get(index).is_some_and(|ch| ch.2);
    let seed = match chars.iter().position(|ch| ch.0 <= at && at < ch.1) {
        Some(index) if word(index) => index,
        _ => match chars.iter().position(|ch| ch.1 == at) {
            Some(index) if word(index) => index,
            _ => return (at, at),
        },
    };
    let mut first = seed;
    while first > 0 && word(first - 1) {
        first -= 1;
    }
    let mut last = seed;
    while word(last + 1) {
        last += 1;
    }
    (chars[first].0, chars[last].1)
}

const OUTLINE: [u8; 4] = [230, 0, 80, 255];
const TAG_FILL: [u8; 4] = [255, 214, 10, 255];
const TAG_INK: [u8; 4] = [0, 0, 0, 255];

const GLYPH_W: u32 = 5;
const GLYPH_H: u32 = 7;
const ADVANCE: u32 = 6;

fn glyph(ch: char) -> Option<[u8; 7]> {
    Some(match ch {
        '0' => [
            0b01110, 0b10001, 0b10011, 0b10101, 0b11001, 0b10001, 0b01110,
        ],
        '1' => [
            0b00100, 0b01100, 0b00100, 0b00100, 0b00100, 0b00100, 0b01110,
        ],
        '2' => [
            0b01110, 0b10001, 0b00001, 0b00010, 0b00100, 0b01000, 0b11111,
        ],
        '3' => [
            0b11111, 0b00010, 0b00100, 0b00010, 0b00001, 0b10001, 0b01110,
        ],
        '4' => [
            0b00010, 0b00110, 0b01010, 0b10010, 0b11111, 0b00010, 0b00010,
        ],
        '5' => [
            0b11111, 0b10000, 0b11110, 0b00001, 0b00001, 0b10001, 0b01110,
        ],
        '6' => [
            0b00110, 0b01000, 0b10000, 0b11110, 0b10001, 0b10001, 0b01110,
        ],
        '7' => [
            0b11111, 0b00001, 0b00010, 0b00100, 0b01000, 0b01000, 0b01000,
        ],
        '8' => [
            0b01110, 0b10001, 0b10001, 0b01110, 0b10001, 0b10001, 0b01110,
        ],
        '9' => [
            0b01110, 0b10001, 0b10001, 0b01111, 0b00001, 0b00010, 0b01100,
        ],
        'A' => [
            0b01110, 0b10001, 0b10001, 0b11111, 0b10001, 0b10001, 0b10001,
        ],
        'B' => [
            0b11110, 0b10001, 0b10001, 0b11110, 0b10001, 0b10001, 0b11110,
        ],
        'C' => [
            0b01110, 0b10001, 0b10000, 0b10000, 0b10000, 0b10001, 0b01110,
        ],
        'D' => [
            0b11110, 0b10001, 0b10001, 0b10001, 0b10001, 0b10001, 0b11110,
        ],
        'E' => [
            0b11111, 0b10000, 0b10000, 0b11110, 0b10000, 0b10000, 0b11111,
        ],
        'F' => [
            0b11111, 0b10000, 0b10000, 0b11110, 0b10000, 0b10000, 0b10000,
        ],
        'G' => [
            0b01110, 0b10001, 0b10000, 0b10111, 0b10001, 0b10001, 0b01111,
        ],
        'H' => [
            0b10001, 0b10001, 0b10001, 0b11111, 0b10001, 0b10001, 0b10001,
        ],
        'I' => [
            0b01110, 0b00100, 0b00100, 0b00100, 0b00100, 0b00100, 0b01110,
        ],
        'J' => [
            0b00111, 0b00010, 0b00010, 0b00010, 0b00010, 0b10010, 0b01100,
        ],
        'K' => [
            0b10001, 0b10010, 0b10100, 0b11000, 0b10100, 0b10010, 0b10001,
        ],
        'L' => [
            0b10000, 0b10000, 0b10000, 0b10000, 0b10000, 0b10000, 0b11111,
        ],
        'M' => [
            0b10001, 0b11011, 0b10101, 0b10101, 0b10001, 0b10001, 0b10001,
        ],
        'N' => [
            0b10001, 0b10001, 0b11001, 0b10101, 0b10011, 0b10001, 0b10001,
        ],
        'O' => [
            0b01110, 0b10001, 0b10001, 0b10001, 0b10001, 0b10001, 0b01110,
        ],
        'P' => [
            0b11110, 0b10001, 0b10001, 0b11110, 0b10000, 0b10000, 0b10000,
        ],
        'Q' => [
            0b01110, 0b10001, 0b10001, 0b10001, 0b10101, 0b10010, 0b01101,
        ],
        'R' => [
            0b11110, 0b10001, 0b10001, 0b11110, 0b10100, 0b10010, 0b10001,
        ],
        'S' => [
            0b01111, 0b10000, 0b10000, 0b01110, 0b00001, 0b00001, 0b11110,
        ],
        'T' => [
            0b11111, 0b00100, 0b00100, 0b00100, 0b00100, 0b00100, 0b00100,
        ],
        'U' => [
            0b10001, 0b10001, 0b10001, 0b10001, 0b10001, 0b10001, 0b01110,
        ],
        'V' => [
            0b10001, 0b10001, 0b10001, 0b10001, 0b10001, 0b01010, 0b00100,
        ],
        'W' => [
            0b10001, 0b10001, 0b10001, 0b10101, 0b10101, 0b10101, 0b01010,
        ],
        'X' => [
            0b10001, 0b10001, 0b01010, 0b00100, 0b01010, 0b10001, 0b10001,
        ],
        'Y' => [
            0b10001, 0b10001, 0b01010, 0b00100, 0b00100, 0b00100, 0b00100,
        ],
        'Z' => [
            0b11111, 0b00001, 0b00010, 0b00100, 0b01000, 0b10000, 0b11111,
        ],
        'c' => [0, 0, 0b01110, 0b10000, 0b10000, 0b10001, 0b01110],
        'i' => [0b00100, 0, 0b01100, 0b00100, 0b00100, 0b00100, 0b01110],
        'n' => [0, 0, 0b10110, 0b11001, 0b10001, 0b10001, 0b10001],
        'p' => [0, 0, 0b11110, 0b10001, 0b10001, 0b11110, 0b10000],
        's' => [0, 0, 0b01111, 0b10000, 0b01110, 0b00001, 0b11110],
        't' => [
            0b01000, 0b01000, 0b11100, 0b01000, 0b01000, 0b01001, 0b00110,
        ],
        _ => return None,
    })
}

fn glyph_of(ch: char) -> [u8; 7] {
    glyph(ch)
        .or_else(|| glyph(ch.to_ascii_uppercase()))
        .unwrap_or([
            0b11111, 0b10001, 0b10001, 0b10001, 0b10001, 0b10001, 0b11111,
        ])
}

struct Canvas {
    width: u32,
    height: u32,
    pixels: Vec<u8>,
}

impl Canvas {
    fn fill(
        &mut self,
        left: i64,
        top: i64,
        right: i64,
        bottom: i64,
        clip: [i64; 4],
        color: [u8; 4],
    ) {
        let left = left.max(clip[0]).max(0);
        let top = top.max(clip[1]).max(0);
        let right = right.min(clip[2]).min(i64::from(self.width));
        let bottom = bottom.min(clip[3]).min(i64::from(self.height));
        for y in top..bottom {
            for x in left..right {
                let at = (y as usize * self.width as usize + x as usize) * 4;
                self.pixels[at..at + 4].copy_from_slice(&color);
            }
        }
    }
}

fn pixel_box(bounds: &Bounds) -> [i64; 4] {
    [
        bounds.x.floor() as i64,
        bounds.y.floor() as i64,
        (bounds.x + bounds.width).ceil() as i64,
        (bounds.y + bounds.height).ceil() as i64,
    ]
}

struct Tag {
    left: i64,
    top: i64,
    right: i64,
    bottom: i64,
}

impl Tag {
    fn overlap(&self, other: &Tag) -> i64 {
        let width = self.right.min(other.right) - self.left.max(other.left);
        let height = self.bottom.min(other.bottom) - self.top.max(other.top);
        if width > 0 && height > 0 {
            width * height
        } else {
            0
        }
    }
}

fn place_tag(label: &str, clip: [i64; 4], dot: i64, placed: &[Tag]) -> (Tag, i64) {
    let columns = label.chars().count() as i64;
    let mut dot = dot.max(1);
    let (width, height) = loop {
        let width = (columns * i64::from(ADVANCE) + 1) * dot;
        let height = (i64::from(GLYPH_H) + 2) * dot;
        if dot == 1 || (width <= clip[2] - clip[0] && height <= clip[3] - clip[1]) {
            break (width, height);
        }
        dot -= 1;
    };
    let at = |left: i64, top: i64| Tag {
        left,
        top,
        right: left + width,
        bottom: top + height,
    };
    let mut best: Option<(i64, Tag)> = None;
    let mut top = clip[1];
    loop {
        let mut left = clip[0];
        loop {
            let tag = at(left, top);
            let covered: i64 = placed.iter().map(|other| tag.overlap(other)).sum();
            if covered == 0 {
                return (tag, dot);
            }
            if best.as_ref().is_none_or(|(least, _)| covered < *least) {
                best = Some((covered, tag));
            }
            left += width;
            if left + width > clip[2] {
                break;
            }
        }
        top += height;
        if top + height > clip[3] {
            let (_, tag) = best.expect("the first slot is always tried");
            return (tag, dot);
        }
    }
}

/// `png` with each mark drawn over it: an outline just inside its bounds, a tag with its label in
/// its top-left corner, or both. Marks are in image pixels and `scale` sizes the strokes and
/// glyphs. Everything drawn for a mark stays inside its bounds, shrinking the tag to fit.
pub fn draw_labels(
    png: &[u8],
    marks: &[(&str, Bounds)],
    style: LabelStyle,
    scale: f32,
) -> Result<Vec<u8>, String> {
    let mut reader = png::Decoder::new(std::io::Cursor::new(png))
        .read_info()
        .map_err(|error| error.to_string())?;
    let (color, depth) = reader.output_color_type();
    if color != png::ColorType::Rgba || depth != png::BitDepth::Eight {
        return Err("labels need an 8-bit RGBA PNG".to_owned());
    }
    let (width, height) = (reader.info().width, reader.info().height);
    let mut pixels = vec![0; reader.output_buffer_size().ok_or("image is too large")?];
    reader
        .next_frame(&mut pixels)
        .map_err(|error| error.to_string())?;
    let mut canvas = Canvas {
        width,
        height,
        pixels,
    };
    let stroke = (scale.round() as i64).max(1);
    let dot = ((scale * 1.5).round() as i64).max(1);
    let clips: Vec<[i64; 4]> = marks
        .iter()
        .map(|(_, bounds)| {
            let clip = pixel_box(bounds);
            [
                clip[0].max(0),
                clip[1].max(0),
                clip[2].min(i64::from(width)),
                clip[3].min(i64::from(height)),
            ]
        })
        .collect();
    if matches!(style, LabelStyle::Outline | LabelStyle::Both) {
        for clip in &clips {
            let [left, top, right, bottom] = *clip;
            canvas.fill(left, top, right, top + stroke, *clip, OUTLINE);
            canvas.fill(left, bottom - stroke, right, bottom, *clip, OUTLINE);
            canvas.fill(left, top, left + stroke, bottom, *clip, OUTLINE);
            canvas.fill(right - stroke, top, right, bottom, *clip, OUTLINE);
        }
    }
    if matches!(style, LabelStyle::Tag | LabelStyle::Both) {
        let mut placed: Vec<Tag> = Vec::new();
        for ((label, _), clip) in marks.iter().zip(&clips) {
            if clip[2] <= clip[0] || clip[3] <= clip[1] {
                continue;
            }
            let (tag, dot) = place_tag(label, *clip, dot, &placed);
            canvas.fill(tag.left, tag.top, tag.right, tag.bottom, *clip, TAG_FILL);
            for (index, ch) in label.chars().enumerate() {
                let rows = glyph_of(ch);
                let origin_x = tag.left + (index as i64 * i64::from(ADVANCE) + 1) * dot;
                let origin_y = tag.top + dot;
                for (row, bits) in rows.iter().enumerate() {
                    for column in 0..GLYPH_W {
                        if bits >> (GLYPH_W - 1 - column) & 1 == 1 {
                            let x = origin_x + i64::from(column) * dot;
                            let y = origin_y + row as i64 * dot;
                            canvas.fill(x, y, x + dot, y + dot, *clip, TAG_INK);
                        }
                    }
                }
            }
            placed.push(tag);
        }
    }
    let mut data = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut data, width, height);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        encoder.set_compression(png::Compression::Fast);
        let mut writer = encoder.write_header().map_err(|error| error.to_string())?;
        writer
            .write_image_data(&canvas.pixels)
            .map_err(|error| error.to_string())?;
    }
    Ok(data)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn blank(width: u32, height: u32) -> Vec<u8> {
        let mut data = Vec::new();
        let mut encoder = png::Encoder::new(&mut data, width, height);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer
            .write_image_data(&vec![255; (width * height * 4) as usize])
            .unwrap();
        drop(writer);
        data
    }

    fn decode(bytes: &[u8]) -> (u32, Vec<u8>) {
        let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
            .read_info()
            .unwrap();
        let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
        let info = reader.next_frame(&mut pixels).unwrap();
        (info.width, pixels)
    }

    #[test]
    fn a_tag_stays_inside_its_bounds() {
        let bounds = Bounds {
            x: 20.0,
            y: 10.0,
            width: 60.0,
            height: 30.0,
        };
        for style in [LabelStyle::Tag, LabelStyle::Outline, LabelStyle::Both] {
            let drawn = draw_labels(&blank(100, 60), &[("p12", bounds)], style, 1.0).unwrap();
            let (width, pixels) = decode(&drawn);
            let mut changed = 0;
            for (index, pixel) in pixels.chunks(4).enumerate() {
                if pixel != [255, 255, 255, 255] {
                    changed += 1;
                    let (x, y) = ((index as u32 % width) as f32, (index as u32 / width) as f32);
                    assert!(bounds.contains(x, y), "{style:?} drew outside at {x},{y}");
                }
            }
            assert!(changed > 0);
        }
    }

    #[test]
    fn a_tag_shrinks_to_a_small_region_and_clips_to_the_image() {
        let tiny = Bounds {
            x: 90.0,
            y: 50.0,
            width: 30.0,
            height: 12.0,
        };
        let drawn = draw_labels(&blank(100, 60), &[("s7", tiny)], LabelStyle::Both, 2.0).unwrap();
        let (width, pixels) = decode(&drawn);
        assert_eq!(width, 100);
        assert_ne!(pixels, vec![255; pixels.len()]);
    }

    #[test]
    fn tags_that_share_a_corner_do_not_cover_each_other() {
        let outer = Bounds {
            x: 0.0,
            y: 0.0,
            width: 90.0,
            height: 50.0,
        };
        let inner = Bounds {
            x: 0.0,
            y: 0.0,
            width: 45.0,
            height: 25.0,
        };
        let drawn = draw_labels(
            &blank(100, 60),
            &[("s1", outer), ("s2", inner)],
            LabelStyle::Tag,
            1.0,
        )
        .unwrap();
        let alone = draw_labels(&blank(100, 60), &[("s1", outer)], LabelStyle::Tag, 1.0).unwrap();
        assert_ne!(decode(&drawn).1, decode(&alone).1);
        let (width, both) = decode(&drawn);
        let (_, first) = decode(&alone);
        let kept = first
            .chunks(4)
            .zip(both.chunks(4))
            .filter(|(first, both)| *first != [255, 255, 255, 255] && first == both)
            .count();
        let total = first
            .chunks(4)
            .filter(|p| *p != [255, 255, 255, 255])
            .count();
        assert!(kept * 2 > total, "{kept} of {total} on {width}");
    }

    #[test]
    fn the_smallest_region_wins_and_ties_go_to_the_later() {
        let region = |label: &str, width: f32| Region {
            label: label.to_owned(),
            anchor: (),
            bounds: Bounds {
                x: 0.0,
                y: 0.0,
                width,
                height: width,
            },
        };
        let regions = [
            region("big", 10.0),
            region("small", 4.0),
            region("twin", 4.0),
        ];
        assert_eq!(smallest_at(&regions, 1.0, 1.0).unwrap().label, "twin");
        assert_eq!(smallest_at(&regions, 6.0, 6.0).unwrap().label, "big");
        assert!(smallest_at(&regions, 11.0, 1.0).is_none());
        assert!(smallest_at(&regions, f32::NAN, 1.0).is_none());
    }

    #[test]
    fn a_word_is_found_from_a_caret_inside_or_at_either_edge() {
        let text = "alpha beta-gamma  d\u{1F600}x";
        assert_eq!(word_span(text, 0), (0, 5));
        assert_eq!(word_span(text, 3), (0, 5));
        assert_eq!(word_span(text, 5), (0, 5));
        assert_eq!(word_span(text, 6), (6, 10));
        assert_eq!(word_span(text, 10), (6, 10));
        assert_eq!(word_span(text, 11), (11, 16));
        assert_eq!(word_span(text, 17), (17, 17));
        assert_eq!(word_span(text, 99), (99, 99));
    }
}
