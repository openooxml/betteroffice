//! The turn a camera notes in a photo, and the one case in which it counts.
//!
//! Office paints a picture's pixels as they are stored and turns them only by the rotation of
//! the picture's box, so every painter here leaves the tag alone. The exception is a photo
//! stored a quarter turn off in a box that stands where the stored photo lies, or the other way
//! round: that box was measured on the upright photo.

/// A box or a photo whose sides differ by less, as a ratio, neither stands nor lies.
const SQUARE: f32 = 0.02;

/// A JPEG whose camera tag asks for a quarter turn.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct QuarterTurn {
    /// The EXIF orientation, 5 to 8.
    orientation: u8,
    width: u16,
    height: u16,
}

/// Where the stored pixels of an upright photo go.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct UprightPhoto {
    /// Applied to `rect`, as `[a, b, c, d, e, f]`.
    pub matrix: [f32; 6],
    /// The box as `[x, y, width, height]` before the turn.
    pub rect: [f32; 4],
    /// The cropped parts as `[left, top, right, bottom]` of the stored pixels.
    pub crop: [f32; 4],
}

/// The EXIF orientation of a JPEG, 1 to 8, or `None` where there is none.
pub fn orientation(bytes: &[u8]) -> Option<u8> {
    head(bytes)?
        .orientation
        .filter(|note| (1..=8).contains(note))
}

impl QuarterTurn {
    /// The quarter turn noted in `bytes`, or `None` for every other picture.
    pub fn read(bytes: &[u8]) -> Option<Self> {
        let Head { orientation, size } = head(bytes)?;
        let (width, height) = size.filter(|&(width, height)| width > 0 && height > 0)?;
        orientation
            .filter(|turn| (5..=8).contains(turn))
            .map(|orientation| Self {
                orientation,
                width,
                height,
            })
    }

    /// The placement that shows the photo upright in `rect`, or `None` where the box decides.
    /// The box's own rotation and flip apply on top of either.
    pub fn upright(
        self,
        [x, y, w, h]: [f32; 4],
        [left, top, right, bottom]: [f32; 4],
    ) -> Option<UprightPhoto> {
        let shape = ((w / (1.0 - left - right)) / (h / (1.0 - top - bottom))).ln();
        let stored = (f32::from(self.width) / f32::from(self.height)).ln();
        let crossed = (shape > SQUARE && stored < -SQUARE) || (shape < -SQUARE && stored > SQUARE);
        if !crossed || !shape.is_finite() {
            return None;
        }
        let (center_x, center_y) = (x + w / 2.0, y + h / 2.0);
        let b = if matches!(self.orientation, 5 | 6) {
            1.0
        } else {
            -1.0
        };
        let c = if matches!(self.orientation, 5 | 8) {
            1.0
        } else {
            -1.0
        };
        let (crop_left, crop_right) = if b > 0.0 {
            (top, bottom)
        } else {
            (bottom, top)
        };
        let (crop_top, crop_bottom) = if c > 0.0 {
            (left, right)
        } else {
            (right, left)
        };
        Some(UprightPhoto {
            matrix: [
                0.0,
                b,
                c,
                0.0,
                center_x - c * center_y,
                center_y - b * center_x,
            ],
            rect: [center_x - h / 2.0, center_y - w / 2.0, h, w],
            crop: [crop_left, crop_top, crop_right, crop_bottom],
        })
    }
}

/// What is noted in front of the pixels of a JPEG.
struct Head {
    orientation: Option<u8>,
    size: Option<(u16, u16)>,
}

fn head(bytes: &[u8]) -> Option<Head> {
    let mut rest = bytes.strip_prefix(b"\xff\xd8")?;
    let (mut orientation, mut size) = (None, None);
    while let Some((kind, segment, behind)) = next_segment(rest) {
        rest = behind;
        match kind {
            0xe1 if orientation.is_none() => orientation = exif_orientation(segment),
            0xc0..=0xcf if size.is_none() && !matches!(kind, 0xc4 | 0xc8 | 0xcc) => {
                size = frame_size(segment);
            }
            _ => {}
        }
    }
    Some(Head { orientation, size })
}

/// The next segment in front of a photo's pixels: its kind, its content and what follows it.
fn next_segment(mut rest: &[u8]) -> Option<(u8, &[u8], &[u8])> {
    loop {
        let filling = rest.iter().position(|&byte| byte != 0xff)?;
        if filling == 0 {
            return None;
        }
        let kind = rest[filling];
        rest = &rest[filling + 1..];
        match kind {
            0x01 | 0xd0..=0xd8 => {}
            0xd9 | 0xda => return None,
            _ => {
                let length = usize::from(u16::from_be_bytes([*rest.first()?, *rest.get(1)?]));
                return Some((kind, rest.get(2..length)?, &rest[length..]));
            }
        }
    }
}

/// The width and height in a frame header.
fn frame_size(segment: &[u8]) -> Option<(u16, u16)> {
    let side = |at: usize| {
        Some(u16::from_be_bytes([
            *segment.get(at)?,
            *segment.get(at + 1)?,
        ]))
    };
    Some((side(3)?, side(1)?))
}

fn exif_orientation(segment: &[u8]) -> Option<u8> {
    let tiff = segment.strip_prefix(b"Exif\0\0")?;
    let little = match tiff.get(..4)? {
        b"II*\0" => true,
        b"MM\0*" => false,
        _ => return None,
    };
    let short = |at: usize| {
        let bytes = [*tiff.get(at)?, *tiff.get(at.checked_add(1)?)?];
        Some(if little {
            u16::from_le_bytes(bytes)
        } else {
            u16::from_be_bytes(bytes)
        })
    };
    let long = |at: usize| {
        let (first, second) = (u32::from(short(at)?), u32::from(short(at.checked_add(2)?)?));
        Some(if little {
            second << 16 | first
        } else {
            first << 16 | second
        })
    };
    let directory = usize::try_from(long(4)?).ok()?;
    for index in 0..usize::from(short(directory)?) {
        let entry = directory.checked_add(2 + index * 12)?;
        if short(entry)? == 0x0112 {
            return (short(entry + 2)? == 3 && long(entry + 4)? == 1)
                .then(|| short(entry + 8))
                .flatten()
                .and_then(|value| u8::try_from(value).ok());
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    fn photo(orientation: Option<u16>, little: bool, width: u16, height: u16) -> Vec<u8> {
        let mut bytes = b"\xff\xd8\xff\xe0\0\x04\0\0".to_vec();
        if let Some(value) = orientation {
            let short = |value: u16| {
                if little {
                    value.to_le_bytes()
                } else {
                    value.to_be_bytes()
                }
            };
            let long = |value: u32| {
                if little {
                    value.to_le_bytes()
                } else {
                    value.to_be_bytes()
                }
            };
            let mut exif = b"Exif\0\0".to_vec();
            exif.extend(if little { b"II*\0" } else { b"MM\0*" });
            exif.extend(long(8));
            exif.extend(short(1));
            exif.extend(short(0x0112));
            exif.extend(short(3));
            exif.extend(long(1));
            exif.extend(short(value));
            exif.extend([0; 6]);
            bytes.extend(b"\xff\xe1");
            bytes.extend((exif.len() as u16 + 2).to_be_bytes());
            bytes.extend(exif);
        }
        bytes.extend(b"\xff\xc0\0\x0b\x08");
        bytes.extend(height.to_be_bytes());
        bytes.extend(width.to_be_bytes());
        bytes.extend(b"\x01\x01\x11\0\xff\xda\0\x02");
        bytes
    }

    fn turn(orientation: u16) -> QuarterTurn {
        QuarterTurn::read(&photo(Some(orientation), true, 240, 120)).unwrap()
    }

    #[test]
    fn only_a_quarter_turn_in_a_jpeg_is_read() {
        for little in [true, false] {
            for orientation in 5..=8 {
                assert_eq!(
                    QuarterTurn::read(&photo(Some(orientation), little, 240, 120)),
                    Some(QuarterTurn {
                        orientation: orientation as u8,
                        width: 240,
                        height: 120
                    })
                );
            }
            for orientation in [0, 1, 2, 3, 4, 9, 0x0106] {
                assert_eq!(
                    QuarterTurn::read(&photo(Some(orientation), little, 240, 120)),
                    None
                );
            }
        }
        assert_eq!(QuarterTurn::read(&photo(None, true, 240, 120)), None);
        assert_eq!(QuarterTurn::read(b"\x89PNG\r\n\x1a\n"), None);
    }

    #[test]
    fn every_orientation_of_a_jpeg_is_read() {
        for little in [true, false] {
            for note in 1..=8 {
                let photo = photo(Some(note), little, 240, 120);
                assert_eq!(orientation(&photo), Some(note as u8));
            }
            for note in [0, 9, 0x0106] {
                assert_eq!(orientation(&photo(Some(note), little, 240, 120)), None);
            }
        }
        assert_eq!(orientation(&photo(None, true, 240, 120)), None);
        assert_eq!(orientation(b"\x89PNG\r\n\x1a\n"), None);
    }

    #[test]
    fn a_turn_noted_behind_the_size_is_read() {
        let tagged = photo(Some(6), true, 240, 120);
        let plain = photo(None, true, 240, 120);
        let tag = &tagged[8..8 + tagged.len() - plain.len()];
        let scan = plain.len() - 4;
        let late = [&plain[..scan], tag, &plain[scan..]].concat();
        assert_eq!(QuarterTurn::read(&late), Some(turn(6)));
    }

    #[test]
    fn a_cut_photo_is_read_without_a_turn() {
        let whole = photo(Some(6), true, 240, 120);
        let frame = whole
            .windows(2)
            .position(|pair| pair == b"\xff\xc0")
            .unwrap()
            + 9;
        for end in 0..frame {
            assert_eq!(QuarterTurn::read(&whole[..end]), None);
        }
        let mut far = whole;
        let directory = far.windows(4).position(|part| part == b"II*\0").unwrap() + 4;
        far[directory..directory + 4].fill(0xff);
        assert_eq!(QuarterTurn::read(&far), None);
    }

    #[test]
    fn the_box_decides_unless_it_stands_where_the_photo_lies() {
        let whole = [0.0; 4];
        let upright = |turn: QuarterTurn, w: f32, h: f32, crop: [f32; 4]| {
            turn.upright([10.0, 20.0, w, h], crop).is_some()
        };
        let standing = QuarterTurn::read(&photo(Some(8), true, 120, 240)).unwrap();
        for (w, h, expected) in [
            (60.0, 120.0, true),
            (60.0, 70.0, true),
            (60.0, 300.0, true),
            (60.0, 60.5, false),
            (60.0, 60.0, false),
            (120.0, 60.0, false),
            (70.0, 60.0, false),
            (0.0, 0.0, false),
            (0.0, 60.0, false),
        ] {
            assert_eq!(upright(turn(6), w, h, whole), expected, "{w}x{h}");
            assert_eq!(upright(standing, h, w, whole), expected, "{h}x{w}");
        }
        let near = QuarterTurn::read(&photo(Some(6), true, 101, 100)).unwrap();
        assert!(!upright(near, 60.0, 120.0, whole));
        let crop = [0.25, 0.0, 0.25, 0.0];
        assert!(upright(turn(6), 30.0, 120.0, crop));
        assert!(!upright(turn(6), 60.0, 120.0 * 0.9, crop));
    }

    #[test]
    fn every_quarter_turn_puts_the_stored_corner_in_its_place() {
        let crop = [0.1, 0.2, 0.3, 0.4];
        let rect = [10.0, 20.0, 60.0 * 0.6, 120.0 * 0.4];
        let [x, y, w, h] = rect;
        for (orientation, corner, expected) in [
            (5, [x, y], [0.2, 0.1, 0.4, 0.3]),
            (6, [x + w, y], [0.2, 0.3, 0.4, 0.1]),
            (7, [x + w, y + h], [0.4, 0.3, 0.2, 0.1]),
            (8, [x, y + h], [0.4, 0.1, 0.2, 0.3]),
        ] {
            let photo = turn(orientation).upright(rect, crop).unwrap();
            let [a, b, c, d, e, f] = photo.matrix;
            let [left, top, width, height] = photo.rect;
            assert_eq!([width, height], [h, w]);
            let placed = [a * left + c * top + e, b * left + d * top + f];
            assert!((placed[0] - corner[0]).abs() < 1e-4 && (placed[1] - corner[1]).abs() < 1e-4);
            assert_eq!(photo.crop, expected);
        }
    }
}
