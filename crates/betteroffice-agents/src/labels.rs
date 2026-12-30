use serde::{Deserialize, Serialize};
use unicode_segmentation::UnicodeSegmentation;

use crate::canvas::{Canvas, GLYPH_HEIGHT, PixelBox, text_width};
use crate::render::default_scale;
use crate::{Rect, Result};

const FRAME: [u8; 4] = [230, 0, 80, 255];
const FILL: [u8; 4] = [255, 214, 10, 255];
const INK: [u8; 4] = [0, 0, 0, 255];

/// What is drawn over a labeled image.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelStyle {
    /// An outline around each region and a tag with its label. A tag stands on the content where
    /// there is no free place.
    #[default]
    Both,
    Tag,
    Outline,
    /// Nothing: the regions come with the plain image.
    None,
}

/// Renders a page or slide with a short label on everything `level` names.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RenderLabeled<L> {
    /// One-based page or slide number.
    pub page: u32,
    #[serde(default)]
    pub level: L,
    #[serde(default)]
    pub style: LabelStyle,
    #[serde(default = "default_scale")]
    pub scale: f32,
}

impl<L: Default> RenderLabeled<L> {
    pub fn new(page: u32) -> Self {
        Self {
            page,
            level: L::default(),
            style: LabelStyle::default(),
            scale: default_scale(),
        }
    }
}

/// One labeled element and the anchor that finds it again.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Region<A> {
    pub label: String,
    pub anchor: A,
    pub bounds: Rect,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LabeledArea<R, A> {
    pub area: R,
    pub regions: Vec<Region<A>>,
}

/// Where a tag may stand.
#[derive(Clone, Copy)]
pub(crate) enum Spot {
    /// Outside of the region, or on it where there is no free place.
    Beside,
    /// Inside of the region, or nowhere when it is too small.
    TopLeft,
    TopRight,
}

/// Draws `regions` over the image of `area`. A region without an entry in `spots` has its tag
/// beside it.
pub(crate) fn draw_labels<A>(
    png: Vec<u8>,
    area: Rect,
    scale: f32,
    regions: &[Region<A>],
    spots: &[Spot],
    style: LabelStyle,
) -> Result<Vec<u8>> {
    if style == LabelStyle::None || regions.is_empty() {
        return Ok(png);
    }
    let mut canvas = Canvas::decode(&png)?;
    let pixels = |at: f64, limit: u32| (at * f64::from(scale)).clamp(0.0, f64::from(limit)) as u32;
    let boxes: Vec<PixelBox> = regions
        .iter()
        .map(|region| {
            let (x, y) = (region.bounds.x - area.x, region.bounds.y - area.y);
            [
                pixels(x, canvas.width),
                pixels(y, canvas.height),
                pixels(x + region.bounds.width, canvas.width),
                pixels(y + region.bounds.height, canvas.height),
            ]
        })
        .collect();
    let dot = (2.0 * scale).round().clamp(1.0, 8.0) as u32;
    if style != LabelStyle::Tag {
        for area in &boxes {
            canvas.outline(*area, dot.div_ceil(2), FRAME);
        }
    }
    if style != LabelStyle::Outline {
        let spots = spots.iter().copied().chain(std::iter::repeat(Spot::Beside));
        for ((region, area), spot) in regions.iter().zip(boxes).zip(spots) {
            let Some(([x, y], dot)) = place(&canvas, area, &region.label, spot, dot) else {
                continue;
            };
            let [width, height] = tag_size(&region.label, dot);
            canvas.fill([x, y, x + width, y + height], FILL);
            canvas.text(&region.label, x + dot, y + dot, dot, INK);
        }
    }
    canvas.encode()
}

fn tag_size(label: &str, dot: u32) -> [u32; 2] {
    [(text_width(label) + 2) * dot, (GLYPH_HEIGHT + 2) * dot]
}

/// The corner of a tag and the size of its dots.
fn place(
    canvas: &Canvas,
    [left, top, right, bottom]: PixelBox,
    label: &str,
    spot: Spot,
    dot: u32,
) -> Option<([u32; 2], u32)> {
    if left >= right || top >= bottom {
        return None;
    }
    if let Spot::TopLeft | Spot::TopRight = spot {
        return (1..=dot).rev().find_map(|dot| {
            let [width, height] = tag_size(label, dot);
            let x = match spot {
                Spot::TopRight => right.saturating_sub(width),
                _ => left,
            };
            let fits = width <= right - left && height * 2 <= bottom - top;
            fits.then_some(([x, top], dot))
        });
    }
    // A place of one color hides neither content nor another tag.
    let free =
        |x: u32, y: u32, [width, height]: [u32; 2]| canvas.is_plain([x, y, x + width, y + height]);
    for dot in [dot, 1] {
        let size = tag_size(label, dot);
        let around = [
            left.checked_sub(size[0]).map(|x| [x, top]),
            top.checked_sub(size[1]).map(|y| [left, y]),
            Some([right, top]),
            Some([left, bottom]),
        ];
        let found = around
            .into_iter()
            .flatten()
            .find(|[x, y]| free(*x, *y, size));
        if let Some(corner) = found {
            return Some((corner, dot));
        }
    }
    let size = tag_size(label, 1);
    let along = (left..right).step_by(size[0] as usize);
    let x = along
        .clone()
        .find(|x| free(*x, top, size))
        .unwrap_or_else(|| left.min(canvas.width.saturating_sub(size[0])));
    Some(([x, top.min(canvas.height.saturating_sub(size[1]))], 1))
}

/// The words of `text` as UTF-16 offsets, white space left out.
pub(crate) fn words(text: &str) -> impl Iterator<Item = (u32, u32)> {
    let mut end = 0;
    text.split_word_bounds().filter_map(move |word| {
        let start = end;
        end += word.encode_utf16().count() as u32;
        (!word.trim().is_empty()).then_some((start, end))
    })
}

/// The word at a UTF-16 offset of `text`, or `None` at white space.
pub(crate) fn word_at(text: &str, offset: u32) -> Option<(u32, u32)> {
    words(text).find(|&(start, end)| (start..end).contains(&offset))
}

#[cfg(test)]
mod tests {
    use super::*;

    const PAPER: [u8; 4] = [255, 255, 255, 255];
    const PAGE: Rect = Rect {
        x: 10.0,
        y: 0.0,
        width: 100.0,
        height: 60.0,
    };

    fn region(label: &str, [x, y, width, height]: [f64; 4]) -> Region<()> {
        Region {
            label: label.into(),
            anchor: (),
            bounds: Rect {
                x,
                y,
                width,
                height,
            },
        }
    }

    fn draw(regions: &[Region<()>], spots: &[Spot], style: LabelStyle) -> Canvas {
        let paper = Canvas::new(100, 60, PAPER).unwrap().encode().unwrap();
        let png = draw_labels(paper, PAGE, 1.0, regions, spots, style).unwrap();
        Canvas::decode(&png).unwrap()
    }

    #[test]
    fn a_tag_stands_beside_its_region_and_leaves_others_free() {
        // At dot 2 the tag "p1" is 26 by 18 pixels.
        let first = region("p1", [50.0, 20.0, 30.0, 30.0]);
        let image = draw(std::slice::from_ref(&first), &[], LabelStyle::Both);
        assert_eq!(image.row(14, 20, 1), FILL);
        assert_eq!(image.row(40, 20, 1), FRAME);
        assert_eq!(image.row(41, 21, 1), PAPER);
        let regions = [first, region("p2", [50.0, 20.0, 30.0, 30.0])];
        let image = draw(&regions, &[], LabelStyle::Tag);
        assert_eq!(image.row(14, 20, 1), FILL);
        assert_eq!(image.row(40, 2, 1), FILL);
        assert_eq!(image.row(40, 20, 1), PAPER);
    }

    #[test]
    fn a_tag_inside_never_leaves_its_region() {
        let cell = region("A1", [50.0, 20.0, 40.0, 20.0]);
        let left = draw(
            std::slice::from_ref(&cell),
            &[Spot::TopLeft],
            LabelStyle::Tag,
        );
        assert_eq!(left.row(40, 20, 1), FILL);
        assert_eq!(left.row(79, 20, 1), PAPER);
        let right = draw(&[cell], &[Spot::TopRight], LabelStyle::Tag);
        assert_eq!(right.row(79, 20, 1), FILL);
        assert_eq!(right.row(40, 20, 1), PAPER);
        let small = draw(
            &[region("A1", [50.0, 20.0, 40.0, 8.0])],
            &[Spot::TopLeft],
            LabelStyle::Tag,
        );
        assert!(small.is_plain([0, 0, 100, 60]));
    }

    #[test]
    fn regions_past_the_image_and_plain_images_are_safe() {
        let regions = [
            region("s1", [-500.0, -500.0, 5000.0, 5000.0]),
            region("s2", [500.0, 500.0, 10.0, 10.0]),
        ];
        let image = draw(&regions, &[], LabelStyle::Both);
        assert_eq!(image.row(0, 59, 1), FRAME);
        assert!(draw(&regions, &[], LabelStyle::None).is_plain([0, 0, 100, 60]));
    }

    #[test]
    fn words_are_found_by_utf16_offset() {
        let text = "Don't 🙂go,\u{FFFC}x";
        assert_eq!(word_at(text, 0), Some((0, 5)));
        assert_eq!(word_at(text, 4), Some((0, 5)));
        assert_eq!(word_at(text, 5), None);
        assert_eq!(word_at(text, 7), Some((6, 8)));
        assert_eq!(word_at(text, 9), Some((8, 10)));
        assert_eq!(word_at(text, 11), Some((11, 12)));
        assert_eq!(word_at(text, 13), None);
    }
}
