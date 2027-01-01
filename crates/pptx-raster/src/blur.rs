//! Separable box blur over premultiplied pixels, standing in for the Gaussian
//! blur tiny-skia does not ship.

use tiny_skia::{Color, ColorU8, Pixmap};

/// Box radius approximating a Gaussian of `sigma`; 0 when nothing would soften.
pub(crate) fn box_radius(sigma: f32) -> u32 {
    if !sigma.is_finite() || sigma <= 0.5 {
        return 0;
    }
    sigma.round().min(128.0) as u32
}

/// How far three box passes of `radius` carry ink.
pub(crate) fn spread(radius: u32) -> u32 {
    radius * 3
}

/// Tints the silhouette and applies three box passes per axis.
pub(crate) fn shadow(pixmap: &mut Pixmap, color: Color, radius: u32) {
    let [red, green, blue] = [color.red(), color.green(), color.blue()]
        .map(|component| (component * 255.0).round() as u8);
    for pixel in pixmap.pixels_mut() {
        let alpha = (f32::from(pixel.alpha()) * color.alpha()).round() as u8;
        *pixel = ColorU8::from_rgba(red, green, blue, alpha).premultiply();
    }
    if radius == 0 {
        return;
    }

    let (width, height) = (pixmap.width() as usize, pixmap.height() as usize);
    let (pixels, _) = pixmap.data_mut().as_chunks_mut::<4>();
    let mut plane = vec![0; pixels.len()];
    let mut scratch = vec![0; pixels.len()];
    let mut sums = vec![0; width.max(height)];
    let filter = BoxFilter::new(radius);
    let components = [red, green, blue, 255];
    for channel in (0..4).rev() {
        let component = components[channel];
        if component == 0 || components[channel + 1..].contains(&component) {
            continue;
        }
        for (value, pixel) in plane.iter_mut().zip(pixels.iter()) {
            *value = pixel[channel];
        }
        for _ in 0..3 {
            transpose(&plane, &mut scratch, width, height);
            filter.columns(&scratch, &mut plane, &mut sums[..height]);
            transpose(&plane, &mut scratch, height, width);
            filter.columns(&scratch, &mut plane, &mut sums[..width]);
        }
        for (out, &other) in components.iter().enumerate() {
            if other == component {
                for (pixel, &value) in pixels.iter_mut().zip(&plane) {
                    pixel[out] = value;
                }
            }
        }
    }
}

struct BoxFilter {
    radius: usize,
    reciprocal: u32,
}

impl BoxFilter {
    /// For windows w <= 255, (sum + radius) * w < 2^24, so rounding the
    /// reciprocal up adds less than 1/w. For w = 257, w divides 2^24 + 1.
    fn new(radius: u32) -> Self {
        debug_assert!(radius <= 128);
        Self {
            radius: radius as usize,
            reciprocal: (1u32 << 24).div_ceil(2 * radius + 1),
        }
    }

    fn average(&self, sum: u16) -> u8 {
        let rounded = u32::from(sum) + self.radius as u32;
        ((rounded * self.reciprocal) >> 24) as u8
    }

    fn columns(&self, src: &[u8], dst: &mut [u8], sums: &mut [u16]) {
        let radius = self.radius;
        let width = sums.len();
        let last = src.len() / width - 1;
        let row = |y: usize| &src[y * width..(y + 1) * width];

        for (sum, &first) in sums.iter_mut().zip(row(0)) {
            *sum = u16::from(first) * (radius as u16 + 1);
        }
        for y in 1..=radius.min(last) {
            for (sum, &value) in sums.iter_mut().zip(row(y)) {
                *sum += u16::from(value);
            }
        }
        if radius > last {
            for (sum, &value) in sums.iter_mut().zip(row(last)) {
                *sum += u16::from(value) * (radius - last) as u16;
            }
        }

        for (y, output) in dst.chunks_exact_mut(width).enumerate() {
            let leaving = row(y.saturating_sub(radius));
            let entering = row((y + radius + 1).min(last));
            for x in 0..width {
                output[x] = self.average(sums[x]);
                sums[x] = sums[x] - u16::from(leaving[x]) + u16::from(entering[x]);
            }
        }
    }
}

fn transpose(src: &[u8], dst: &mut [u8], width: usize, height: usize) {
    for y in (0..height).step_by(32) {
        let end = (y + 32).min(height);
        let rows = src[y * width..end * width].chunks_exact(width);
        for (x, column) in dst.chunks_exact_mut(height).enumerate() {
            for (value, row) in column[y..end].iter_mut().zip(rows.clone()) {
                *value = row[x];
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use tiny_skia::IntSize;

    fn opaque_dot(size: u32) -> Pixmap {
        let mut pixmap = Pixmap::from_vec(
            vec![0; (size * size * 4) as usize],
            IntSize::from_wh(size, size).unwrap(),
        )
        .unwrap();
        let center = (size / 2 * size + size / 2) as usize * 4;
        pixmap.data_mut()[center..center + 4].copy_from_slice(&[0, 0, 0, 255]);
        pixmap
    }

    fn alpha(pixmap: &Pixmap, x: usize, y: usize, width: usize) -> u8 {
        pixmap.data()[(y * width + x) * 4 + 3]
    }

    #[test]
    fn a_blur_spreads_ink_off_the_pixel_it_started_on() {
        let mut pixmap = opaque_dot(21);
        shadow(&mut pixmap, Color::BLACK, 2);
        assert!(alpha(&pixmap, 10, 10, 21) < 255);
        assert!(alpha(&pixmap, 13, 10, 21) > 0);
        assert!(alpha(&pixmap, 10, 13, 21) > 0);
        assert_eq!(alpha(&pixmap, 0, 0, 21), 0);
    }

    #[test]
    fn a_zero_radius_preserves_the_black_silhouette() {
        let mut pixmap = opaque_dot(9);
        let before = pixmap.data().to_vec();
        shadow(&mut pixmap, Color::BLACK, 0);
        assert_eq!(pixmap.data(), before.as_slice());
    }

    fn reference_shadow(pixmap: &mut Pixmap, color: Color, radius: u32) {
        for pixel in pixmap.pixels_mut() {
            let alpha = (f32::from(pixel.alpha()) * color.alpha()).round() as u8;
            *pixel = ColorU8::from_rgba(
                (color.red() * 255.0).round() as u8,
                (color.green() * 255.0).round() as u8,
                (color.blue() * 255.0).round() as u8,
                alpha,
            )
            .premultiply();
        }
        if radius == 0 {
            return;
        }
        let radius = radius as usize;
        let (width, height) = (pixmap.width() as usize, pixmap.height() as usize);
        let mut scratch = vec![0u8; width * height * 4];
        for _ in 0..3 {
            reference_rows(pixmap.data(), &mut scratch, width, height, radius);
            reference_transpose(&scratch, pixmap.data_mut(), width, height);
            reference_rows(pixmap.data(), &mut scratch, height, width, radius);
            reference_transpose(&scratch, pixmap.data_mut(), height, width);
        }
    }

    fn reference_rows(src: &[u8], dst: &mut [u8], width: usize, height: usize, radius: usize) {
        let window = (radius * 2 + 1) as u32;
        for y in 0..height {
            let row = y * width * 4;
            let at = |x: usize| {
                let x = x.min(width - 1);
                let offset = row + x * 4;
                [
                    src[offset] as u32,
                    src[offset + 1] as u32,
                    src[offset + 2] as u32,
                    src[offset + 3] as u32,
                ]
            };
            let first = at(0);
            let mut sums = [0u32; 4];
            for (channel, sum) in sums.iter_mut().enumerate() {
                *sum = first[channel] * (radius as u32 + 1);
            }
            for x in 1..=radius {
                let pixel = at(x);
                for channel in 0..4 {
                    sums[channel] += pixel[channel];
                }
            }
            for x in 0..width {
                let offset = row + x * 4;
                for channel in 0..4 {
                    dst[offset + channel] = ((sums[channel] + window / 2) / window) as u8;
                }
                let leaving = at(x.saturating_sub(radius));
                let entering = at(x + radius + 1);
                for channel in 0..4 {
                    sums[channel] = sums[channel] + entering[channel] - leaving[channel];
                }
            }
        }
    }

    fn reference_transpose(src: &[u8], dst: &mut [u8], width: usize, height: usize) {
        for y in 0..height {
            for x in 0..width {
                let from = (y * width + x) * 4;
                let to = (x * height + y) * 4;
                dst[to..to + 4].copy_from_slice(&src[from..from + 4]);
            }
        }
    }

    #[test]
    fn rounded_average_matches_division_for_every_window_sum() {
        for radius in 0..=128 {
            let filter = BoxFilter::new(radius);
            let window = 2 * radius + 1;
            for sum in 0..=255 * window {
                assert_eq!(
                    u32::from(filter.average(sum as u16)),
                    (sum + window / 2) / window,
                    "radius {radius}, sum {sum}"
                );
            }
        }
    }

    #[test]
    fn shadow_planes_match_rgba_byte_for_byte() {
        let colors = [
            Color::BLACK,
            Color::WHITE,
            Color::TRANSPARENT,
            Color::from_rgba8(113, 113, 113, 255),
            Color::from_rgba8(29, 217, 29, 255),
            Color::from_rgba8(63, 101, 238, 255),
            Color::from_rgba8(255, 0, 93, 128),
            Color::from_rgba(0.1, 0.3, 0.8, 0.5).unwrap(),
        ];
        let sizes = [
            (1, 1),
            (1, 51),
            (70, 1),
            (2, 49),
            (69, 2),
            (3, 5),
            (16, 17),
            (31, 32),
            (33, 47),
            (70, 50),
        ];
        let mut seed = 0x735a_d91bu32;
        for (width, height) in sizes {
            let mut source = Pixmap::new(width, height).unwrap();
            for pixel in source.pixels_mut() {
                seed ^= seed << 13;
                seed ^= seed >> 17;
                seed ^= seed << 5;
                *pixel = ColorU8::from_rgba(27, 149, 255, seed as u8).premultiply();
            }
            for radius in [0, 1, 2, 7, 31, 128] {
                for color in colors {
                    let mut expected = source.clone();
                    let mut actual = source.clone();
                    reference_shadow(&mut expected, color, radius);
                    shadow(&mut actual, color, radius);
                    assert_eq!(
                        actual.data(),
                        expected.data(),
                        "{width}x{height}, radius {radius}, color {color:?}"
                    );
                }
            }
        }
    }

    #[test]
    fn a_full_window_of_opaque_pixels_stays_opaque() {
        let mut pixmap = Pixmap::new(3, 2).unwrap();
        pixmap.fill(Color::WHITE);
        shadow(&mut pixmap, Color::WHITE, 128);
        assert!(pixmap.data().iter().all(|&value| value == 255));
    }
}
