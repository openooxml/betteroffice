use crate::crop::{MAX_SURFACE_PIXELS, png_size, surface_fits};
use crate::{DocumentToolError, Result};

/// Letters in a grid of 5 by 7 dots, one number per row with the leftmost dot in bit 4.
const GLYPHS: [(char, [u8; 7]); 46] = [
    ('0', [14, 17, 19, 21, 25, 17, 14]),
    ('1', [4, 12, 4, 4, 4, 4, 14]),
    ('2', [14, 17, 1, 2, 4, 8, 31]),
    ('3', [31, 2, 4, 2, 1, 17, 14]),
    ('4', [2, 6, 10, 18, 31, 2, 2]),
    ('5', [31, 16, 30, 1, 1, 17, 14]),
    ('6', [6, 8, 16, 30, 17, 17, 14]),
    ('7', [31, 1, 2, 4, 8, 8, 8]),
    ('8', [14, 17, 17, 14, 17, 17, 14]),
    ('9', [14, 17, 17, 15, 1, 2, 12]),
    ('A', [14, 17, 17, 31, 17, 17, 17]),
    ('B', [30, 17, 17, 30, 17, 17, 30]),
    ('C', [14, 17, 16, 16, 16, 17, 14]),
    ('D', [30, 17, 17, 17, 17, 17, 30]),
    ('E', [31, 16, 16, 30, 16, 16, 31]),
    ('F', [31, 16, 16, 30, 16, 16, 16]),
    ('G', [14, 17, 16, 23, 17, 17, 15]),
    ('H', [17, 17, 17, 31, 17, 17, 17]),
    ('I', [14, 4, 4, 4, 4, 4, 14]),
    ('J', [7, 2, 2, 2, 2, 18, 12]),
    ('K', [17, 18, 20, 24, 20, 18, 17]),
    ('L', [16, 16, 16, 16, 16, 16, 31]),
    ('M', [17, 27, 21, 21, 17, 17, 17]),
    ('N', [17, 17, 25, 21, 19, 17, 17]),
    ('O', [14, 17, 17, 17, 17, 17, 14]),
    ('P', [30, 17, 17, 30, 16, 16, 16]),
    ('Q', [14, 17, 17, 17, 21, 18, 13]),
    ('R', [30, 17, 17, 30, 20, 18, 17]),
    ('S', [15, 16, 16, 14, 1, 1, 30]),
    ('T', [31, 4, 4, 4, 4, 4, 4]),
    ('U', [17, 17, 17, 17, 17, 17, 14]),
    ('V', [17, 17, 17, 17, 17, 10, 4]),
    ('W', [17, 17, 17, 21, 21, 21, 10]),
    ('X', [17, 17, 10, 4, 10, 17, 17]),
    ('Y', [17, 17, 10, 4, 4, 4, 4]),
    ('Z', [31, 1, 2, 4, 8, 16, 31]),
    ('c', [0, 0, 14, 16, 16, 17, 14]),
    ('e', [0, 0, 14, 17, 31, 16, 14]),
    ('f', [6, 8, 30, 8, 8, 8, 8]),
    ('i', [4, 0, 12, 4, 4, 4, 14]),
    ('n', [0, 0, 22, 25, 17, 17, 17]),
    ('o', [0, 0, 14, 17, 17, 17, 14]),
    ('p', [0, 0, 30, 17, 17, 30, 16]),
    ('r', [0, 0, 22, 25, 16, 16, 16]),
    ('s', [0, 0, 15, 16, 14, 1, 30]),
    ('t', [8, 8, 28, 8, 8, 9, 6]),
];
/// Drawn for a letter without a glyph.
const BOX: [u8; 7] = [31, 17, 17, 17, 17, 17, 31];
pub(crate) const GLYPH_HEIGHT: u32 = 7;
const ADVANCE: u32 = 6;

/// An RGBA image. Drawing past an edge is cut off there.
pub(crate) struct Canvas {
    pub width: u32,
    pub height: u32,
    pixels: Vec<u8>,
}

/// Left, top, right and bottom in pixels, the last two exclusive.
pub(crate) type PixelBox = [u32; 4];

impl Canvas {
    pub fn new(width: u32, height: u32, color: [u8; 4]) -> Result<Self> {
        if width == 0 || height == 0 || !surface_fits(width, height) {
            return Err(DocumentToolError::new(
                "PAGE_TOO_LARGE",
                "the image is too large; use a smaller scale or area",
            ));
        }
        Ok(Self {
            width,
            height,
            pixels: color.repeat(width as usize * height as usize),
        })
    }

    pub fn decode(bytes: &[u8]) -> Result<Self> {
        let (width, height) =
            png_size(bytes).ok_or_else(|| DocumentToolError::engine("invalid PNG header"))?;
        if !surface_fits(width, height) {
            return Err(DocumentToolError::new(
                "PAGE_TOO_LARGE",
                "source image exceeds the crop size limits",
            ));
        }
        let limits = png::Limits {
            bytes: MAX_SURFACE_PIXELS as usize * 4,
        };
        let mut reader = png::Decoder::new_with_limits(std::io::Cursor::new(bytes), limits)
            .read_info()
            .map_err(DocumentToolError::engine)?;
        let (color, depth) = reader.output_color_type();
        if color != png::ColorType::Rgba || depth != png::BitDepth::Eight {
            return Err(DocumentToolError::engine("crop needs an 8-bit RGBA PNG"));
        }
        let mut pixels = vec![0; width as usize * height as usize * 4];
        reader
            .next_frame(&mut pixels)
            .map_err(DocumentToolError::engine)?;
        Ok(Self {
            width,
            height,
            pixels,
        })
    }

    pub fn encode(&self) -> Result<Vec<u8>> {
        let mut data = Vec::new();
        let mut encoder = png::Encoder::new(&mut data, self.width, self.height);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        encoder.set_compression(png::Compression::Fast);
        let mut writer = encoder.write_header().map_err(DocumentToolError::engine)?;
        writer
            .write_image_data(&self.pixels)
            .map_err(DocumentToolError::engine)?;
        drop(writer);
        Ok(data)
    }

    pub fn row(&self, x: u32, y: u32, width: u32) -> &[u8] {
        let start = (y as usize * self.width as usize + x as usize) * 4;
        &self.pixels[start..start + width as usize * 4]
    }

    /// Whether `area` lies in the image and has one color.
    pub fn is_plain(&self, [left, top, right, bottom]: PixelBox) -> bool {
        if left >= right || top >= bottom || right > self.width || bottom > self.height {
            return false;
        }
        let color = self.row(left, top, 1);
        (top..bottom).all(|y| {
            let (pixels, _) = self.row(left, y, right - left).as_chunks::<4>();
            pixels.iter().all(|pixel| pixel == color)
        })
    }

    pub fn cut(&self, x: u32, y: u32, width: u32, height: u32) -> Result<Self> {
        let fits = |origin: u32, extent: u32, limit: u32| {
            extent > 0 && origin.checked_add(extent).is_some_and(|end| end <= limit)
        };
        if !fits(x, width, self.width) || !fits(y, height, self.height) {
            return Err(DocumentToolError::engine(
                "crop rectangle lies outside the image",
            ));
        }
        let mut pixels = Vec::with_capacity(width as usize * height as usize * 4);
        for line in y..y + height {
            pixels.extend_from_slice(self.row(x, line, width));
        }
        Ok(Self {
            width,
            height,
            pixels,
        })
    }

    pub fn fill(&mut self, [left, top, right, bottom]: PixelBox, color: [u8; 4]) {
        let (right, bottom) = (right.min(self.width), bottom.min(self.height));
        if left >= right {
            return;
        }
        for y in top..bottom {
            let start = (y as usize * self.width as usize + left as usize) * 4;
            let row = &mut self.pixels[start..start + (right - left) as usize * 4];
            row.as_chunks_mut().0.fill(color);
        }
    }

    /// A frame along the inside of `area`.
    pub fn outline(&mut self, area: PixelBox, width: u32, color: [u8; 4]) {
        let [left, top, right, bottom] = area;
        let inner_top = top.saturating_add(width).min(bottom);
        let inner_bottom = bottom.saturating_sub(width).max(inner_top);
        self.fill([left, top, right, inner_top], color);
        self.fill([left, inner_bottom, right, bottom], color);
        self.fill(
            [
                left,
                inner_top,
                left.saturating_add(width).min(right),
                inner_bottom,
            ],
            color,
        );
        self.fill(
            [
                right.saturating_sub(width).max(left),
                inner_top,
                right,
                inner_bottom,
            ],
            color,
        );
    }

    pub fn place(&mut self, image: &Self, x: u32, y: u32) {
        let width = image.width.min(self.width.saturating_sub(x));
        if width == 0 {
            return;
        }
        for line in 0..image.height.min(self.height.saturating_sub(y)) {
            let start = ((y + line) as usize * self.width as usize + x as usize) * 4;
            self.pixels[start..start + width as usize * 4]
                .copy_from_slice(image.row(0, line, width));
        }
    }

    /// Draws `text` with its top left corner at `x`, `y`, one glyph dot `dot` pixels wide.
    pub fn text(&mut self, text: &str, x: u32, y: u32, dot: u32, color: [u8; 4]) {
        for (index, letter) in text.chars().enumerate() {
            let left = x + index as u32 * ADVANCE * dot;
            for (row, bits) in glyph(letter).into_iter().enumerate() {
                for column in (0..5).filter(|column| bits >> (4 - column) & 1 == 1) {
                    let (dot_x, dot_y) = (left + column * dot, y + row as u32 * dot);
                    self.fill([dot_x, dot_y, dot_x + dot, dot_y + dot], color);
                }
            }
        }
    }
}

/// The width of `text` in glyph dots.
pub(crate) fn text_width(text: &str) -> u32 {
    (text.chars().count() as u32 * ADVANCE).saturating_sub(1)
}

fn glyph(letter: char) -> [u8; 7] {
    let find = |wanted: char| GLYPHS.iter().find(|(known, _)| *known == wanted);
    find(letter)
        .or_else(|| find(letter.to_ascii_uppercase()))
        .map_or(BOX, |(_, rows)| *rows)
}

#[cfg(test)]
mod tests {
    use super::*;

    const INK: [u8; 4] = [0, 0, 0, 255];
    const PAPER: [u8; 4] = [255, 255, 255, 255];

    #[test]
    fn drawing_past_an_edge_is_cut_off() {
        let mut canvas = Canvas::new(6, 6, PAPER).unwrap();
        canvas.outline([4, 4, 9, 9], 1, INK);
        canvas.fill([7, 0, 9, 9], INK);
        canvas.place(&Canvas::new(3, 3, INK).unwrap(), 5, 0);
        canvas.place(&Canvas::new(3, 3, INK).unwrap(), 9, 9);
        canvas.text("W", 4, 4, 1, INK);
        assert_eq!(canvas.row(5, 0, 1), INK);
        assert_eq!(canvas.row(4, 5, 1), INK);
        assert_eq!(canvas.row(0, 0, 4), PAPER.repeat(4));
    }

    #[test]
    fn letters_have_their_dots_and_unknown_ones_a_box() {
        let mut canvas = Canvas::new(20, 14, PAPER).unwrap();
        canvas.text("L", 0, 0, 2, INK);
        assert_eq!(canvas.row(0, 0, 2), INK.repeat(2));
        assert_eq!(canvas.row(2, 0, 2), PAPER.repeat(2));
        assert_eq!(canvas.row(0, 13, 10), INK.repeat(10));
        assert_eq!(glyph('q'), glyph('Q'));
        assert_eq!(glyph('?'), BOX);
        assert_eq!((text_width("After"), text_width("")), (29, 0));
    }

    #[test]
    fn images_past_the_size_limits_are_refused() {
        for (width, height) in [(0, 1), (16_385, 1), (4097, 4096)] {
            let error = Canvas::new(width, height, PAPER).err().unwrap();
            assert_eq!(error.code, "PAGE_TOO_LARGE");
        }
    }
}
