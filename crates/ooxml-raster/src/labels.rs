//! Short id tags and outlines drawn over a rendered PNG, and the regions they stand for.

use serde::{Deserialize, Serialize};
use unicode_segmentation::UnicodeSegmentation;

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
    /// The label on a tag beside the region's top-left corner.
    #[default]
    Tag,
    Outline,
    Both,
}

/// Where a tag sits relative to the box it labels.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TagSpot {
    /// Above or left of the top-left corner, over it only where the image has no room.
    #[default]
    Beside,
    /// Inside the bottom-right corner of the box.
    BottomRight,
    /// Inside the top-left corner of the box.
    TopLeft,
    /// Inside the top-right corner of the box.
    TopRight,
    /// Inside the bottom-left corner of the box.
    BottomLeft,
}

/// One label to draw: its text, the bounds it stands for and where its tag goes.
#[derive(Debug, Clone, Copy)]
pub struct Mark<'a> {
    pub label: &'a str,
    pub bounds: Bounds,
    pub spot: TagSpot,
    /// The box a corner tag sits in and its size is capped by; the bounds when `None`.
    pub fit: Option<Bounds>,
}

impl<'a> Mark<'a> {
    pub fn new(label: &'a str, bounds: Bounds) -> Self {
        Self {
            label,
            bounds,
            spot: TagSpot::Beside,
            fit: None,
        }
    }

    pub fn at(self, spot: TagSpot, fit: Bounds) -> Self {
        Self {
            spot,
            fit: Some(fit),
            ..self
        }
    }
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
/// word touches it. A visible character with its combining marks never splits.
pub fn word_span(text: &str, at: u32) -> (u32, u32) {
    let mut units = 0u32;
    let mut chars: Vec<(u32, u32, bool)> = Vec::new();
    for cluster in text.graphemes(true) {
        let len = cluster.encode_utf16().count() as u32;
        let word = cluster
            .chars()
            .next()
            .is_some_and(|ch| ch.is_alphanumeric() || ch == '_');
        chars.push((units, units + len, word));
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

impl Canvas {
    fn blend(&mut self, left: i64, top: i64, right: i64, bottom: i64, color: [u8; 4], alpha: u32) {
        let left = left.max(0);
        let top = top.max(0);
        let right = right.min(i64::from(self.width));
        let bottom = bottom.min(i64::from(self.height));
        for y in top..bottom {
            for x in left..right {
                let at = (y as usize * self.width as usize + x as usize) * 4;
                let below_alpha = u32::from(self.pixels[at + 3]);
                let weight = below_alpha * (255 - alpha);
                let total = alpha * 255 + weight;
                for channel in 0..3 {
                    let below = u32::from(self.pixels[at + channel]);
                    let above = u32::from(color[channel]);
                    self.pixels[at + channel] = if total == 0 {
                        0
                    } else {
                        ((above * alpha * 255 + below * weight + total / 2) / total) as u8
                    };
                }
                self.pixels[at + 3] = ((total + 127) / 255) as u8;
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

#[derive(Clone, Copy)]
struct Tag {
    left: i64,
    top: i64,
    right: i64,
    bottom: i64,
    dot: i64,
}

impl Tag {
    fn new(left: i64, top: i64, columns: i64, dot: i64) -> Self {
        Self {
            left,
            top,
            right: left + tag_width(columns, dot),
            bottom: top + tag_height(dot),
            dot,
        }
    }

    fn overlap(&self, other: &Tag, gap: i64) -> i64 {
        let width = self.right.min(other.right + gap) - self.left.max(other.left - gap);
        let height = self.bottom.min(other.bottom + gap) - self.top.max(other.top - gap);
        if width > 0 && height > 0 {
            width * height
        } else {
            0
        }
    }
}

fn tag_width(columns: i64, dot: i64) -> i64 {
    (columns * i64::from(ADVANCE) + 1) * dot
}

fn tag_height(dot: i64) -> i64 {
    (i64::from(GLYPH_H) + 2) * dot
}

/// The largest glyph scale up to `dot` whose tag is at most 45% as tall as `height` and no wider
/// than `width`, never below 1.
fn fitting_dot(columns: i64, dot: i64, width: i64, height: i64) -> i64 {
    let mut dot = dot.max(1).min((height / 20).max(1));
    while dot > 1 && tag_width(columns, dot) > width {
        dot -= 1;
    }
    dot
}

impl Canvas {
    fn busy(&self, tag: &Tag) -> i64 {
        let at = |x: i64, y: i64| {
            let at = (y as usize * self.width as usize + x as usize) * 4;
            &self.pixels[at..at + 3]
        };
        let (left, top) = (tag.left.max(0), tag.top.max(0));
        let right = tag.right.min(i64::from(self.width));
        let bottom = tag.bottom.min(i64::from(self.height));
        if right <= left || bottom <= top {
            return 0;
        }
        let ground = at(left, top).to_vec();
        let mut busy = 0;
        for y in top..bottom {
            for x in left..right {
                let differs: i32 = at(x, y)
                    .iter()
                    .zip(&ground)
                    .map(|(a, b)| (i32::from(*a) - i32::from(*b)).abs())
                    .sum();
                busy += i64::from(differs >= 120);
            }
        }
        busy
    }
}

const NUDGES: i64 = 3;
const TAG_ALPHA: u32 = 204;

fn place_corner(mark: &Mark, fit: [i64; 4], canvas: &Canvas, dot: i64, placed: &[Tag]) -> Tag {
    let image = [i64::from(canvas.width), i64::from(canvas.height)];
    let columns = mark.label.chars().count() as i64;
    let mut dot = fitting_dot(columns, dot, fit[2] - fit[0], fit[3] - fit[1]);
    let top = matches!(mark.spot, TagSpot::TopLeft | TagSpot::TopRight);
    let left = matches!(mark.spot, TagSpot::TopLeft | TagSpot::BottomLeft);
    let bounds = [
        fit[0].max(0),
        fit[1].max(0),
        fit[2].min(image[0]),
        fit[3].min(image[1]),
    ];
    let candidates = |dot: i64| -> Vec<Tag> {
        let (width, height) = (tag_width(columns, dot), tag_height(dot));
        let step = width + dot;
        let y = if top {
            bounds[1]
        } else {
            (bounds[3] - height).max(bounds[1])
        };
        (0..=NUDGES + 3)
            .map(|k| {
                let x = if left {
                    bounds[0] + k * step
                } else {
                    bounds[2] - width - k * step
                };
                Tag::new(x.max(bounds[0]), y, columns, dot)
            })
            .filter(|tag| tag.right <= bounds[2].max(bounds[0] + width))
            .collect()
    };
    let covered =
        |tag: &Tag, gap: i64| -> i64 { placed.iter().map(|other| tag.overlap(other, gap)).sum() };
    loop {
        let tags = candidates(dot);
        let found = [dot, 0]
            .into_iter()
            .find_map(|gap| tags.iter().find(|tag| covered(tag, gap) == 0));
        if let Some(tag) = found {
            return *tag;
        }
        if dot > 1 {
            dot -= 1;
            continue;
        }
        return tags
            .iter()
            .min_by_key(|tag| covered(tag, 0))
            .copied()
            .unwrap_or_else(|| Tag::new(bounds[0], bounds[1], columns, dot));
    }
}

/// The first slot at glyph scale `dot` that is in the image and covers neither content nor
/// another tag: above the region's top-left corner, left of it, or right of it, or with `nudged`
/// two or more tags further left or any number up to a few further along the top.
fn clean_slot(
    label: &str,
    region: [i64; 4],
    canvas: &Canvas,
    dot: i64,
    placed: &[Tag],
    nudged: bool,
) -> Option<Tag> {
    let image = [i64::from(canvas.width), i64::from(canvas.height)];
    let columns = label.chars().count() as i64;
    let gap = dot;
    let (width, height) = (tag_width(columns, dot), tag_height(dot));
    let line = (region[3] - region[1]).min(height * 3 / 2);
    let slots: Vec<(i64, i64)> = if nudged {
        (1..=NUDGES)
            .map(|k| (region[0] - (k + 1) * width - k * gap, region[1]))
            .chain((1..=NUDGES).map(|k| (region[0] + k * (width + gap), region[1] - height)))
            .collect()
    } else {
        vec![
            (region[0], region[1] - height),
            (region[0] - width, region[1]),
            (region[2] + gap, region[1] + (line - height) / 2),
        ]
    };
    slots
        .into_iter()
        .map(|(x, y)| Tag::new(x, y, columns, dot))
        .find(|tag| {
            tag.left >= 0
                && tag.top >= 0
                && tag.right <= image[0]
                && tag.bottom <= image[1]
                && placed.iter().all(|other| tag.overlap(other, gap) == 0)
                && canvas.busy(tag) == 0
        })
}

/// The glyph scale for a tag capped by its region: at most 45% of its height and no wider than it,
/// never below 2 when the render is at least 1.5x and that fits inside it, and within the image.
fn capped_dot(label: &str, region: [i64; 4], canvas: &Canvas, dot: i64) -> i64 {
    let image = [i64::from(canvas.width), i64::from(canvas.height)];
    let columns = label.chars().count() as i64;
    let (region_width, region_height) = (region[2] - region[0], region[3] - region[1]);
    let mut capped = fitting_dot(columns, dot, region_width, region_height);
    if dot >= 3
        && capped < 2
        && tag_width(columns, 2) <= region_width
        && tag_height(2) <= region_height
    {
        capped = 2;
    }
    while capped > 1 && (tag_width(columns, capped) > image[0] || tag_height(capped) > image[1]) {
        capped -= 1;
    }
    capped
}

/// Where the tag for a region goes. The slots next to the region come first, at full size and
/// then capped by the region when that is still readable (dot 2 or more), and the nudged slots
/// after them in the same order. With no clear
/// slot it takes one as `place_capped` describes.
fn place_tag(label: &str, region: [i64; 4], canvas: &Canvas, dot: i64, placed: &[Tag]) -> Tag {
    let image = [i64::from(canvas.width), i64::from(canvas.height)];
    let columns = label.chars().count() as i64;
    let mut full = dot.max(1);
    while full > 1 && (tag_width(columns, full) > image[0] || tag_height(full) > image[1]) {
        full -= 1;
    }
    let capped = capped_dot(label, region, canvas, dot);
    let readable = capped >= 2.min(full);
    [(full, false), (capped, false), (full, true), (capped, true)]
        .into_iter()
        .enumerate()
        .filter(|(step, _)| readable || *step != 1)
        .find_map(|(_, (size, nudged))| clean_slot(label, region, canvas, size, placed, nudged))
        .unwrap_or_else(|| place_capped(label, region, canvas, capped, placed))
}

/// The slot for a tag already capped to `dot` with no clear slot: above or left of the corner
/// where that hides least, right of the region, nudged left when taken, below for a region too
/// small for it, and over the region's own corner only where there is no room outside.
fn place_capped(label: &str, region: [i64; 4], canvas: &Canvas, dot: i64, placed: &[Tag]) -> Tag {
    let image = [i64::from(canvas.width), i64::from(canvas.height)];
    let columns = label.chars().count() as i64;
    let (width, height) = (tag_width(columns, dot), tag_height(dot));
    let gap = dot;
    let fits = |tag: &Tag| {
        tag.left >= 0 && tag.top >= 0 && tag.right <= image[0] && tag.bottom <= image[1]
    };
    let above = |k: i64| {
        Tag::new(
            region[0] + k * (width + gap),
            region[1] - height,
            columns,
            dot,
        )
    };
    let left = |k: i64| {
        Tag::new(
            region[0] - (k + 1) * width - k * gap,
            region[1],
            columns,
            dot,
        )
    };

    let anchor_x = region[0].min(image[0] - width).max(0);
    let anchor_y = region[1].min(image[1] - height).max(0);
    let mut inside = vec![Tag::new(anchor_x, anchor_y, columns, dot)];
    let mut x = anchor_x + width + gap;
    while x + width <= region[2] {
        inside.push(Tag::new(x, anchor_y, columns, dot));
        x += width + gap;
    }
    let mut y = anchor_y + height + gap;
    while y + height <= region[3] {
        inside.push(Tag::new(anchor_x, y, columns, dot));
        y += height + gap;
    }

    let covered = |tag: &Tag| -> i64 { placed.iter().map(|other| tag.overlap(other, gap)).sum() };
    let corner: Vec<Tag> = [above(0), left(0), left(1)]
        .into_iter()
        .filter(|tag| fits(tag) && covered(tag) == 0)
        .collect();
    if let Some(tag) = corner.iter().min_by_key(|tag| canvas.busy(tag)) {
        return *tag;
    }

    let roomy = width <= region[2] - region[0] && height <= region[3] - region[1];
    let below = Tag::new(region[0], region[3], columns, dot);
    let mut order: Vec<Tag> = Vec::new();
    if !roomy {
        order.extend(Some(below).filter(fits));
    }
    let line = (region[3] - region[1]).min(height * 3 / 2);
    let right = Tag::new(
        region[2] + gap,
        region[1] + (line - height) / 2,
        columns,
        dot,
    );
    order.extend(Some(right).filter(fits));
    order.extend((2..=NUDGES).map(left).filter(fits));
    order.extend(&inside);
    for y in (anchor_y..=region[3] - height).step_by((height + gap) as usize) {
        for x in (anchor_x..=region[2] - width).step_by((width + gap) as usize) {
            order.push(Tag::new(x, y, columns, dot));
        }
    }
    order.extend((1..=NUDGES).map(above).filter(fits));
    order
        .iter()
        .find(|tag| covered(tag) == 0)
        .or_else(|| order.iter().min_by_key(|tag| covered(tag)))
        .copied()
        .unwrap_or_else(|| Tag::new(0, 0, columns, dot))
}

/// `png` with each mark drawn over it: an outline just inside its bounds, a tag with its label, or
/// both. Marks are in image pixels and `scale` sizes the strokes and glyphs. A tag sits beside its
/// mark's top-left corner at full size where a slot there is clear of content and other tags;
/// otherwise it shrinks to at most 45% of its region's height and takes the least busy slot. A mark
/// with a `spot` takes that corner of its box, capped the same way. Its fill is translucent and its
/// label opaque.
pub fn draw_labels(
    png: &[u8],
    marks: &[Mark],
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
    let dot = ((scale * 2.0).round() as i64).max(2);
    let clips: Vec<[i64; 4]> = marks
        .iter()
        .map(|mark| {
            let clip = pixel_box(&mark.bounds);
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
        let whole = [0, 0, i64::from(width), i64::from(height)];
        let mut placed: Vec<Tag> = Vec::new();
        for (mark, clip) in marks.iter().zip(&clips) {
            if clip[2] <= clip[0] || clip[3] <= clip[1] {
                continue;
            }
            let label = mark.label;
            let tag = match (mark.spot, mark.fit) {
                (TagSpot::Beside, _) => place_tag(label, *clip, &canvas, dot, &placed),
                (_, fit) => {
                    let fit = pixel_box(&fit.unwrap_or(mark.bounds));
                    let fit = [
                        fit[0].max(0),
                        fit[1].max(0),
                        fit[2].min(i64::from(width)),
                        fit[3].min(i64::from(height)),
                    ];
                    place_corner(mark, fit, &canvas, dot, &placed)
                }
            };
            let dot = tag.dot;
            canvas.blend(
                tag.left, tag.top, tag.right, tag.bottom, TAG_FILL, TAG_ALPHA,
            );
            for (index, ch) in label.chars().enumerate() {
                let rows = glyph_of(ch);
                let origin_x = tag.left + (index as i64 * i64::from(ADVANCE) + 1) * dot;
                let origin_y = tag.top + dot;
                for (row, bits) in rows.iter().enumerate() {
                    for column in 0..GLYPH_W {
                        if bits >> (GLYPH_W - 1 - column) & 1 == 1 {
                            let x = origin_x + i64::from(column) * dot;
                            let y = origin_y + row as i64 * dot;
                            canvas.fill(x, y, x + dot, y + dot, whole, TAG_INK);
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

    fn marks<'a>(list: &[(&'a str, Bounds)]) -> Vec<Mark<'a>> {
        list.iter()
            .map(|(label, bounds)| Mark::new(label, *bounds))
            .collect()
    }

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

    const WHITE: [u8; 4] = [255, 255, 255, 255];

    fn changed(bytes: &[u8]) -> Vec<(i64, i64)> {
        let (width, pixels) = decode(bytes);
        pixels
            .chunks(4)
            .enumerate()
            .filter(|(_, pixel)| *pixel != WHITE)
            .map(|(index, _)| {
                (
                    (index % width as usize) as i64,
                    (index / width as usize) as i64,
                )
            })
            .collect()
    }

    fn extent(points: &[(i64, i64)]) -> [i64; 4] {
        [
            points.iter().map(|p| p.0).min().unwrap(),
            points.iter().map(|p| p.1).min().unwrap(),
            points.iter().map(|p| p.0).max().unwrap() + 1,
            points.iter().map(|p| p.1).max().unwrap() + 1,
        ]
    }

    #[test]
    fn a_tag_sits_beside_its_region_and_leaves_the_region_clear() {
        let bounds = Bounds {
            x: 60.0,
            y: 40.0,
            width: 80.0,
            height: 40.0,
        };
        for scale in [1.0, 1.5, 2.0] {
            let drawn = draw_labels(
                &blank(160, 100),
                &marks(&[("p12", bounds)]),
                LabelStyle::Tag,
                scale,
            )
            .unwrap();
            let points = changed(&drawn);
            assert!(!points.is_empty());
            for (x, y) in &points {
                assert!(
                    !bounds.contains(*x as f32, *y as f32),
                    "tag over region at {x},{y}"
                );
            }
            let [left, top, right, bottom] = extent(&points);
            assert!(left >= 0 && top >= 0 && right <= 160 && bottom <= 100);
            assert!(
                bottom <= 40 && left == 60,
                "tag not above the corner: {left},{top},{right},{bottom}"
            );
        }
    }

    #[test]
    fn a_tag_covers_the_corner_only_where_the_image_has_no_room() {
        let bounds = Bounds {
            x: 0.0,
            y: 0.0,
            width: 160.0,
            height: 40.0,
        };
        let drawn = draw_labels(
            &blank(160, 100),
            &marks(&[("p1", bounds)]),
            LabelStyle::Tag,
            1.0,
        )
        .unwrap();
        let points = changed(&drawn);
        assert!(!points.is_empty());
        assert!(
            points
                .iter()
                .all(|(x, y)| bounds.contains(*x as f32, *y as f32))
        );
    }

    #[test]
    fn a_tag_stays_inside_the_image() {
        let edge = Bounds {
            x: 90.0,
            y: 50.0,
            width: 30.0,
            height: 12.0,
        };
        let drawn = draw_labels(
            &blank(100, 60),
            &marks(&[("s7", edge)]),
            LabelStyle::Both,
            2.0,
        )
        .unwrap();
        let (width, pixels) = decode(&drawn);
        assert_eq!(width, 100);
        assert_eq!(pixels.len(), 100 * 60 * 4);
        assert_ne!(pixels, vec![255; pixels.len()]);
    }

    #[test]
    fn a_tag_grows_with_the_render_scale() {
        let bounds = Bounds {
            x: 100.0,
            y: 100.0,
            width: 100.0,
            height: 180.0,
        };
        let height = |scale: f32| {
            let drawn = draw_labels(
                &blank(300, 300),
                &marks(&[("p1", bounds)]),
                LabelStyle::Tag,
                scale,
            )
            .unwrap();
            let [_, top, _, bottom] = extent(&changed(&drawn));
            bottom - top
        };
        let (one, wide, two) = (height(1.0), height(1.5), height(2.0));
        assert!(one < wide && wide < two, "{one} {wide} {two}");
        assert!(wide >= 24, "a 1.5x tag is {wide}px tall");
    }

    fn striped(width: u32, height: u32) -> Vec<u8> {
        let mut data = Vec::new();
        let mut encoder = png::Encoder::new(&mut data, width, height);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        let pixels: Vec<u8> = (0..width * height)
            .flat_map(|index| {
                let ink = if ((index % width) / 2).is_multiple_of(2) {
                    0
                } else {
                    255
                };
                [ink, ink, ink, 255]
            })
            .collect();
        writer.write_image_data(&pixels).unwrap();
        drop(writer);
        data
    }

    fn drawn_extent(before: &[u8], after: &[u8]) -> [i64; 4] {
        let (width, was) = decode(before);
        let (_, now) = decode(after);
        let points: Vec<(i64, i64)> = was
            .chunks(4)
            .zip(now.chunks(4))
            .enumerate()
            .filter(|(_, (a, b))| a != b)
            .map(|(index, _)| {
                (
                    (index % width as usize) as i64,
                    (index / width as usize) as i64,
                )
            })
            .collect();
        extent(&points)
    }

    #[test]
    fn a_tag_keeps_its_full_size_beside_a_region_with_a_clear_slot() {
        let bounds = Bounds {
            x: 60.0,
            y: 60.0,
            width: 80.0,
            height: 20.0,
        };
        let drawn = draw_labels(
            &blank(200, 140),
            &marks(&[("p1", bounds)]),
            LabelStyle::Tag,
            2.0,
        )
        .unwrap();
        let [_, top, _, bottom] = extent(&changed(&drawn));
        assert_eq!(bottom - top, 36);
        assert!(bottom <= 60);
    }

    #[test]
    fn corner_tags_of_adjacent_boxes_stay_inside_their_own_box() {
        let left_box = Bounds {
            x: 0.0,
            y: 0.0,
            width: 64.0,
            height: 20.0,
        };
        let right_box = Bounds {
            x: 64.0,
            ..left_box
        };
        for scale in [1.0, 2.0] {
            let marks = [
                Mark::new("A1000000", left_box).at(TagSpot::TopRight, left_box),
                Mark::new("B1000000", right_box).at(TagSpot::TopLeft, right_box),
            ];
            let drawn = draw_labels(&blank(200, 40), &marks, LabelStyle::Tag, scale).unwrap();
            let points = changed(&drawn);
            let [_, _, right, _] = extent(&points);
            assert!(right <= 128, "a tag drifted to x={right} at scale {scale}");
            let inside = |lo: i64, hi: i64| points.iter().any(|(x, _)| (lo..hi).contains(x));
            assert!(inside(0, 64) && inside(64, 128));
        }
    }

    #[test]
    fn a_tag_fill_over_transparent_pixels_stays_translucent() {
        let mut data = Vec::new();
        let mut encoder = png::Encoder::new(&mut data, 80, 40);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer.write_image_data(&vec![0; 80 * 40 * 4]).unwrap();
        drop(writer);
        let bounds = Bounds {
            x: 40.0,
            y: 20.0,
            width: 30.0,
            height: 15.0,
        };
        let drawn = draw_labels(&data, &marks(&[("p1", bounds)]), LabelStyle::Tag, 1.0).unwrap();
        let (_, pixels) = decode(&drawn);
        let tagged: Vec<&[u8]> = pixels.chunks(4).filter(|pixel| pixel[3] != 0).collect();
        assert!(!tagged.is_empty());
        assert!(
            tagged
                .iter()
                .any(|pixel| pixel[3] == 204 && pixel[..3] == TAG_FILL[..3])
        );
        assert!(
            tagged
                .iter()
                .all(|pixel| pixel[3] == 204 || pixel[3] == 255)
        );
    }

    #[test]
    fn a_tag_goes_right_of_its_region_where_above_and_left_are_taken() {
        let boxed = |image: &mut Vec<u8>, left: usize, top: usize, right: usize, bottom: usize| {
            let (width, mut pixels) = decode(image);
            for y in top..bottom {
                for x in left..right {
                    let at = (y * width as usize + x) * 4;
                    let ink = if (x / 2).is_multiple_of(2) { 0 } else { 255 };
                    pixels[at..at + 3].copy_from_slice(&[ink, ink, ink]);
                }
            }
            let mut data = Vec::new();
            let mut encoder = png::Encoder::new(&mut data, width, pixels.len() as u32 / width / 4);
            encoder.set_color(png::ColorType::Rgba);
            encoder.set_depth(png::BitDepth::Eight);
            let mut writer = encoder.write_header().unwrap();
            writer.write_image_data(&pixels).unwrap();
            drop(writer);
            *image = data;
        };
        let bounds = Bounds {
            x: 70.0,
            y: 50.0,
            width: 40.0,
            height: 20.0,
        };
        let mut image = blank(240, 120);
        boxed(&mut image, 0, 0, 112, 49);
        boxed(&mut image, 0, 50, 69, 120);
        let drawn = draw_labels(&image, &marks(&[("p4", bounds)]), LabelStyle::Tag, 2.0).unwrap();
        let [left, top, right, bottom] = drawn_extent(&image, &drawn);
        assert_eq!(bottom - top, 36);
        assert!(left >= 110 && right <= 240, "{left}..{right}");
        assert!((top + bottom) / 2 >= 50 - 4 && (top + bottom) / 2 <= 70 + 4);
        let near = draw_labels(
            &blank(240, 120),
            &marks(&[("p4", bounds)]),
            LabelStyle::Tag,
            2.0,
        )
        .unwrap();
        let [_, near_top, ..] = extent(&changed(&near));
        assert!(near_top < 50, "a clear slot above is still preferred");
    }

    #[test]
    fn a_tag_is_capped_by_its_region_only_where_no_clear_slot_exists() {
        let bounds = |height: f32| Bounds {
            x: 60.0,
            y: 60.0,
            width: 80.0,
            height,
        };
        let height = |image: &[u8], height: f32, scale: f32| {
            let drawn = draw_labels(
                image,
                &marks(&[("p1", bounds(height))]),
                LabelStyle::Tag,
                scale,
            )
            .unwrap();
            let [_, top, _, bottom] = drawn_extent(image, &drawn);
            bottom - top
        };
        let busy = striped(200, 200);
        assert_eq!(height(&busy, 100.0, 2.0), 36);
        assert_eq!(height(&busy, 60.0, 2.0), 27);
        assert_eq!(height(&busy, 40.0, 2.0), 18);
        assert_eq!(height(&busy, 20.0, 2.0), 18);
        assert_eq!(height(&busy, 12.0, 2.0), 9);
        assert_eq!(height(&busy, 20.0, 1.0), 9);
        assert_eq!(height(&blank(200, 200), 20.0, 2.0), 36);
    }

    #[test]
    fn a_corner_tag_sits_inside_its_box_and_is_translucent() {
        let cell = Bounds {
            x: 40.0,
            y: 40.0,
            width: 128.0,
            height: 40.0,
        };
        for (spot, right, bottom) in [
            (TagSpot::TopLeft, false, false),
            (TagSpot::TopRight, true, false),
            (TagSpot::BottomLeft, false, true),
        ] {
            let mark = Mark::new("B2", cell).at(spot, cell);
            let drawn = draw_labels(&blank(300, 200), &[mark], LabelStyle::Tag, 2.0).unwrap();
            let points = changed(&drawn);
            let [l, t, r, b] = extent(&points);
            assert!(
                l >= 40 && t >= 40 && r <= 168 && b <= 80,
                "{spot:?} left the cell"
            );
            assert_eq!(r == 168, right, "{spot:?}");
            assert_eq!(l == 40, !right, "{spot:?}");
            assert_eq!(b == 80, bottom, "{spot:?}");
            assert_eq!(t == 40, !bottom, "{spot:?}");
            let (width, pixels) = decode(&drawn);
            let at = ((t as usize + 1) * width as usize + l as usize + 1) * 4;
            assert_ne!(pixels[at..at + 4], TAG_FILL, "fill is opaque at {spot:?}");
            assert_eq!(pixels[at + 3], 255);
        }
    }

    #[test]
    fn corner_tags_of_neighbours_do_not_overlap() {
        let cell = Bounds {
            x: 40.0,
            y: 40.0,
            width: 60.0,
            height: 40.0,
        };
        let marks = [
            Mark::new("A1", cell).at(TagSpot::TopRight, cell),
            Mark::new("A2", cell).at(TagSpot::TopRight, cell),
        ];
        let drawn = draw_labels(&blank(200, 140), &marks, LabelStyle::Tag, 2.0).unwrap();
        let [l, ..] = extent(&changed(&drawn));
        assert!(l < 100 - 26 * 2, "the second tag was not nudged");
    }

    #[test]
    fn tags_that_share_a_corner_do_not_overlap() {
        let bounds = Bounds {
            x: 40.0,
            y: 40.0,
            width: 90.0,
            height: 50.0,
        };
        let listed: Vec<(&str, Bounds)> = ["s1", "s2", "s3", "s4"]
            .into_iter()
            .map(|label| (label, bounds))
            .collect();
        let canvas = Canvas {
            width: 200,
            height: 140,
            pixels: vec![255; 200 * 140 * 4],
        };
        let mut placed: Vec<Tag> = Vec::new();
        for (label, _) in &listed {
            let tag = place_tag(label, pixel_box(&bounds), &canvas, 3, &placed);
            assert!(placed.iter().all(|other| tag.overlap(other, 0) == 0));
            placed.push(tag);
        }
        let drawn = draw_labels(&blank(200, 140), &marks(&listed), LabelStyle::Tag, 1.5).unwrap();
        assert!(!changed(&drawn).is_empty());
    }

    #[test]
    fn every_character_a_label_can_hold_has_a_glyph() {
        for ch in ('0'..='9').chain('A'..='Z').chain('a'..='z') {
            let known = glyph(ch).or_else(|| glyph(ch.to_ascii_uppercase()));
            assert!(known.is_some(), "no glyph for {ch}");
        }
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
    fn a_word_keeps_its_combining_marks() {
        let text = "caf\u{65}\u{301} ok";
        assert_eq!(word_span(text, 1), (0, 5));
        assert_eq!(word_span(text, 4), (0, 5));
        assert_eq!(word_span(text, 5), (0, 5));
        assert_eq!(word_span(text, 6), (6, 8));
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
