use serde::{Deserialize, Serialize};

use crate::canvas::{Canvas, GLYPH_HEIGHT, PixelBox, text_width};
use crate::render::union;
use crate::{Rect, RenderedArea, Result};

const GUTTER: u32 = 8;
const FRAME: u32 = 1;
const DOT: u32 = 2;
/// The caption above a state and the gap below it.
const CAPTION: u32 = GLYPH_HEIGHT * DOT + 4;
const OUTLINE: u32 = 2;
const TILE: u32 = 8;
/// Tiles this close belong to one changed place, so the letters of a word do.
const REACH: u32 = 2;
/// More changed places than this are shown as one.
const MAX_PLACES: usize = 64;

const WHITE: [u8; 4] = [255, 255, 255, 255];
const GREY: [u8; 4] = [150, 150, 150, 255];
const INK: [u8; 4] = [51, 51, 51, 255];
const RED: [u8; 4] = [255, 0, 0, 255];

/// How the two states share one image.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ChangeView {
    /// Before on the left, after on the right.
    #[default]
    SideBySide,
    /// Before above, after below.
    Stacked,
    /// Only after, or before where nothing is left of the anchor.
    Highlight,
}

/// Shows what accepting a pending proposal would change in one area.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RenderChange<R> {
    pub proposal: String,
    /// Its size caps hold for each state; the image of both is larger.
    pub around: R,
    #[serde(default)]
    pub view: ChangeView,
}

/// Both states of one area. The changed places are outlined in the one after, or in the one before
/// where nothing is left of the anchor.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenderedChange<A> {
    #[serde(skip)]
    pub png: Vec<u8>,
    pub width: u32,
    pub height: u32,
    /// Absent when this state does not hold the anchor, as with an inserted paragraph.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before: Option<ShownArea<A>>,
    /// Absent when this state does not hold the anchor, as with a deleted paragraph. A slide that
    /// lost only the shape is there, with no `anchor_bounds`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after: Option<ShownArea<A>>,
    /// The places that look different after the change, to about 8 pixels. Where only one state
    /// holds the anchor, the anchor.
    pub changed: Vec<Rect>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShownArea<A> {
    /// The left and top pixel of this state in the image; absent when the view leaves it out.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub origin: Option<[u32; 2]>,
    /// The state by itself. Its own `png` has no outline.
    pub area: A,
}

pub(crate) trait Area {
    fn image(&self) -> (&[u8], Rect, f32);
    fn anchor(&self) -> &[Rect];
}

impl Area for RenderedArea {
    fn image(&self) -> (&[u8], Rect, f32) {
        (&self.png, self.bounds, self.scale)
    }

    fn anchor(&self) -> &[Rect] {
        &self.anchor_bounds
    }
}

pub(crate) fn compose<A: Area>(
    before: Option<A>,
    after: Option<A>,
    view: ChangeView,
) -> Result<RenderedChange<A>> {
    let decode = |area: &Option<A>| {
        let area = area.as_ref();
        area.map(|area| Canvas::decode(area.image().0)).transpose()
    };
    let images = [decode(&before)?, decode(&after)?];
    let marked = usize::from(after.is_some());
    let area = after.as_ref().or(before.as_ref());
    let area = area.expect("one state holds the anchor");
    let places = match &images {
        [Some(old), Some(new)] => changed_places(old, new),
        [Some(image), None] | [None, Some(image)] => anchor_place(area, image),
        [None, None] => Vec::new(),
    };
    let (_, bounds, scale) = area.image();
    let units = |pixels: u32| f64::from(pixels) / f64::from(scale);
    let rect = |&[left, top, right, bottom]: &PixelBox| Rect {
        x: bounds.x + units(left),
        y: bounds.y + units(top),
        width: units(right - left),
        height: units(bottom - top),
    };
    let changed = places.iter().map(rect).collect();
    let (mut canvas, origins) = match view {
        ChangeView::Highlight => {
            let shown = usize::from(images[1].is_some());
            let mut origins = [None; 2];
            origins[shown] = Some([0, 0]);
            let [old, new] = images;
            (new.or(old).expect("one state holds the anchor"), origins)
        }
        view => pair(&images, view == ChangeView::Stacked)?,
    };
    if let Some([x, y]) = origins[marked] {
        for [left, top, right, bottom] in places {
            canvas.outline([x + left, y + top, x + right, y + bottom], OUTLINE, RED);
        }
    }
    let shown = |area: Option<A>, origin| area.map(|area| ShownArea { origin, area });
    Ok(RenderedChange {
        png: canvas.encode()?,
        width: canvas.width,
        height: canvas.height,
        before: shown(before, origins[0]),
        after: shown(after, origins[1]),
        changed,
    })
}

/// Both states under their captions, each in a frame. A missing one leaves an empty frame.
fn pair(images: &[Option<Canvas>; 2], stacked: bool) -> Result<(Canvas, [Option<[u32; 2]>; 2])> {
    let size = |index: usize| {
        let image = images[index].as_ref().or(images[1 - index].as_ref());
        let image = image.expect("one state holds the anchor");
        [image.width + 2 * FRAME, image.height + 2 * FRAME]
    };
    let captions = ["Before", "After"];
    let frames = [size(0), size(1)];
    let cells = [0, 1].map(|index| {
        let [width, height] = frames[index];
        [
            width.max(text_width(captions[index]) * DOT),
            height + CAPTION,
        ]
    });
    let [first, second] = cells;
    let (total, offset) = if stacked {
        let height = first[1] + GUTTER + second[1];
        ([first[0].max(second[0]), height], [0, first[1] + GUTTER])
    } else {
        let width = first[0] + GUTTER + second[0];
        ([width, first[1].max(second[1])], [first[0] + GUTTER, 0])
    };
    let mut canvas = Canvas::new(total[0], total[1], WHITE)?;
    let mut origins = [None; 2];
    for (index, [x, y]) in [[0, 0], offset].into_iter().enumerate() {
        canvas.text(captions[index], x, y, DOT, INK);
        let top = y + CAPTION;
        let [width, height] = frames[index];
        canvas.outline([x, top, x + width, top + height], FRAME, GREY);
        if let Some(image) = &images[index] {
            let origin = [x + FRAME, top + FRAME];
            canvas.place(image, origin[0], origin[1]);
            origins[index] = Some(origin);
        }
    }
    Ok((canvas, origins))
}

/// The part of the anchor that `image` shows.
fn anchor_place(area: &impl Area, image: &Canvas) -> Vec<PixelBox> {
    if area.anchor().is_empty() {
        return Vec::new();
    }
    let (_, bounds, scale) = area.image();
    let anchor = union(area.anchor());
    let pixel = |at: f64, limit: u32| (at * f64::from(scale)).clamp(0.0, f64::from(limit));
    let (left, top) = (anchor.x - bounds.x, anchor.y - bounds.y);
    let place = [
        pixel(left, image.width).floor() as u32,
        pixel(top, image.height).floor() as u32,
        pixel(left + anchor.width, image.width).ceil() as u32,
        pixel(top + anchor.height, image.height).ceil() as u32,
    ];
    let seen = place[0] < place[2] && place[1] < place[3];
    seen.then_some(place).into_iter().collect()
}

/// A range in both states, given the `[old, new]` texts that hold its start and its end. It moves
/// only where the texts leave no doubt: it is in each of them once, or everything outside it is as
/// before. An end in doubt moves to the edge of its text in both states.
pub(crate) fn follow_range(
    first: [&str; 2],
    last: [&str; 2],
    one_text: bool,
    [start, end]: [u32; 2],
) -> [[u32; 2]; 2] {
    let units = |texts: [&str; 2]| texts.map(|text| text.encode_utf16().collect::<Vec<_>>());
    let (first, last) = (units(first), units(last));
    let (from, to) = (start as usize, end as usize);
    let held = from <= first[0].len() && to <= last[0].len() && (!one_text || from <= to);
    if !held || first[0] == first[1] && last[0] == last[1] {
        return [[start, end]; 2];
    }
    if one_text {
        let words = &first[0][from..to];
        if only_place(&first[0], words).is_some()
            && let Some(at) = only_place(&first[1], words)
        {
            return [[start, end], [at, at + end - start]];
        }
    }
    let lengths = last.each_ref().map(|text| text.len() as u32);
    let mut starts = first[1]
        .starts_with(&first[0][..from])
        .then_some([start, start]);
    let mut ends = last[1]
        .ends_with(&last[0][to..])
        .then(|| [end, lengths[1] + end - lengths[0]]);
    if one_text && !(starts.is_some() && ends.is_some_and(|[_, new_end]| new_end > start)) {
        (starts, ends) = (None, None);
    }
    let [old_start, new_start] = starts.unwrap_or_default();
    let [old_end, new_end] = ends.unwrap_or(lengths);
    [[old_start, old_end], [new_start, new_end]]
}

fn only_place(text: &[u16], words: &[u16]) -> Option<u32> {
    if words.is_empty() {
        return None;
    }
    let mut places = text.windows(words.len()).enumerate();
    let mut next = || places.find(|(_, part)| *part == words);
    let (at, _) = next()?;
    next().is_none().then_some(at as u32)
}

/// The boxes of `new` that differ from `old` when both start at the same corner. What `old` shows
/// past the edge of `new` is reported at that edge.
fn changed_places(old: &Canvas, new: &Canvas) -> Vec<PixelBox> {
    let (columns, rows) = (new.width.div_ceil(TILE), new.height.div_ceil(TILE));
    let mut differs = vec![false; columns as usize * rows as usize];
    // The same area can be one pixel larger on another page.
    let (narrower, shorter) = (old.width > new.width + 1, old.height > new.height + 1);
    for (tile, differs) in (0..).zip(&mut differs) {
        let (column, row) = (tile % columns, tile / columns);
        *differs = narrower && column + 1 == columns || shorter && row + 1 == rows;
    }
    for y in 0..new.height {
        for column in 0..columns {
            let x = column * TILE;
            let width = TILE.min(new.width - x);
            let same = y < old.height
                && x + width <= old.width
                && old.row(x, y, width) == new.row(x, y, width);
            differs[(y / TILE * columns + column) as usize] |= !same;
        }
    }
    let mut places = Vec::new();
    for start in 0..differs.len() {
        if !std::mem::take(&mut differs[start]) {
            continue;
        }
        let mut place = [columns, rows, 0, 0];
        let mut open = vec![start as u32];
        while let Some(tile) = open.pop() {
            let (column, row) = (tile % columns, tile / columns);
            place = [
                place[0].min(column),
                place[1].min(row),
                place[2].max(column + 1),
                place[3].max(row + 1),
            ];
            for near_row in row.saturating_sub(REACH)..(row + REACH + 1).min(rows) {
                for near in column.saturating_sub(REACH)..(column + REACH + 1).min(columns) {
                    let tile = near_row * columns + near;
                    if std::mem::take(&mut differs[tile as usize]) {
                        open.push(tile);
                    }
                }
            }
        }
        places.push(place);
    }
    if places.len() > MAX_PLACES {
        let all = |a: PixelBox, b: PixelBox| {
            [
                a[0].min(b[0]),
                a[1].min(b[1]),
                a[2].max(b[2]),
                a[3].max(b[3]),
            ]
        };
        places = places.into_iter().reduce(all).into_iter().collect();
    }
    for place in &mut places {
        *place = place.map(|tiles| tiles * TILE);
        place[2] = place[2].min(new.width);
        place[3] = place[3].min(new.height);
    }
    places
}

#[cfg(test)]
mod tests {
    use super::*;

    struct Shot(Vec<u8>);

    impl Area for Shot {
        fn image(&self) -> (&[u8], Rect, f32) {
            let bounds = Rect {
                x: 100.0,
                y: 50.0,
                width: 40.0,
                height: 20.0,
            };
            (&self.0, bounds, 2.0)
        }

        fn anchor(&self) -> &[Rect] {
            const ANCHOR: Rect = Rect {
                x: 95.0,
                y: 55.0,
                width: 15.0,
                height: 10.0,
            };
            &[ANCHOR]
        }
    }

    fn shot(ink: &[PixelBox]) -> Option<Shot> {
        let mut canvas = Canvas::new(80, 40, WHITE).unwrap();
        for area in ink {
            canvas.fill(*area, INK);
        }
        Some(Shot(canvas.encode().unwrap()))
    }

    #[test]
    fn places_are_found_joined_and_given_in_page_units() {
        let ink = [[2, 2, 4, 4], [20, 2, 22, 4], [70, 33, 71, 34]];
        let shown = compose(shot(&[]), shot(&ink), ChangeView::Highlight).unwrap();
        let places: Vec<_> = shown
            .changed
            .iter()
            .map(|r| [r.x, r.y, r.width, r.height])
            .collect();
        assert_eq!(places, [[100.0, 50.0, 12.0, 4.0], [132.0, 66.0, 4.0, 4.0]]);
        let image = Canvas::decode(&shown.png).unwrap();
        assert_eq!(image.row(0, 0, 1), RED);
        assert_eq!(image.row(40, 20, 1), WHITE);
        assert_eq!(shown.before.unwrap().origin, None);
        assert_eq!(shown.after.unwrap().origin, Some([0, 0]));
        let same = compose(shot(&ink), shot(&ink), ChangeView::Highlight).unwrap();
        assert!(same.changed.is_empty());
        assert_eq!(same.png, same.after.unwrap().area.0);
    }

    #[test]
    fn states_stand_in_frames_beside_or_above_each_other() {
        for (view, size, second) in [
            (ChangeView::SideBySide, (172, 60), [91, 19]),
            (ChangeView::Stacked, (82, 128), [1, 87]),
        ] {
            let shown = compose(shot(&[]), shot(&[]), view).unwrap();
            assert_eq!((shown.width, shown.height), size);
            assert_eq!(shown.before.unwrap().origin, Some([1, 19]));
            assert_eq!(shown.after.unwrap().origin, Some(second));
        }
        let alone = compose(None, shot(&[]), ChangeView::SideBySide).unwrap();
        assert_eq!((alone.width, alone.height), (172, 60));
        assert!(alone.before.is_none());
    }

    #[test]
    fn an_anchor_that_only_one_state_holds_is_the_changed_place() {
        let place = Rect {
            x: 100.0,
            y: 55.0,
            width: 10.0,
            height: 10.0,
        };
        for (before, after) in [(None, shot(&[])), (shot(&[]), None)] {
            let shown = compose(before, after, ChangeView::Highlight).unwrap();
            assert_eq!(shown.changed, [place]);
            let image = Canvas::decode(&shown.png).unwrap();
            assert_eq!(image.row(0, 10, 1), RED);
            assert_eq!(image.row(30, 20, 1), WHITE);
        }
    }

    #[test]
    fn a_change_all_over_is_one_place() {
        let old = Canvas::new(1000, 1000, WHITE).unwrap();
        let mut new = Canvas::new(1000, 1000, WHITE).unwrap();
        for row in 0..10 {
            for column in 0..10 {
                let (x, y) = (column * 100 + 8, row * 100 + 8);
                new.fill([x, y, x + 1, y + 1], INK);
            }
        }
        assert_eq!(changed_places(&old, &new), [[8, 8, 912, 912]]);
        let small = Canvas::new(500, 1000, WHITE).unwrap();
        assert_eq!(changed_places(&small, &old), [[496, 0, 1000, 1000]]);
        assert_eq!(changed_places(&old, &small), [[496, 0, 500, 1000]]);
        let rounded = Canvas::new(999, 1000, WHITE).unwrap();
        assert!(changed_places(&old, &rounded).is_empty());
    }

    #[test]
    fn a_range_is_followed_through_a_change_or_widened() {
        for (old, new, at, expected) in [
            ("one two", "one two", [4, 7], [[4, 7], [4, 7]]),
            ("one two", "zero one two", [4, 7], [[4, 7], [9, 12]]),
            ("one two", "one two three", [4, 7], [[4, 7], [4, 7]]),
            ("one two three", "one 2 three", [4, 7], [[4, 7], [4, 5]]),
            ("one two three", "one 2 three", [0, 13], [[0, 13], [0, 11]]),
            ("one two three", "one 2 three", [5, 7], [[0, 13], [0, 11]]),
            ("one two three", "one 2 three", [5, 5], [[0, 13], [0, 11]]),
            ("a b", "a new b", [2, 3], [[2, 3], [6, 7]]),
            ("a b", "a new b", [0, 1], [[0, 1], [0, 1]]),
            ("aXb", "ab", [1, 2], [[0, 3], [0, 2]]),
            ("aXb", "ab", [1, 1], [[0, 3], [0, 2]]),
            ("cat cat", "cat", [0, 3], [[0, 7], [0, 3]]),
            ("cat cat", "cat", [4, 7], [[0, 7], [0, 3]]),
            ("red cat", "tan cat cat", [4, 7], [[0, 7], [0, 11]]),
            ("cat", "cat cat", [0, 3], [[0, 3], [0, 7]]),
            ("cat", "dog", [2, 9], [[2, 9], [2, 9]]),
        ] {
            let found = follow_range([old, new], [old, new], true, at);
            assert_eq!(found, expected, "{old} -> {new} at {at:?}");
        }
        let (first, last) = (["one two", "one 2"], ["three four", "three 4"]);
        let across = follow_range(first, last, false, [4, 5]);
        assert_eq!(across, [[4, 10], [4, 7]]);
    }
}
