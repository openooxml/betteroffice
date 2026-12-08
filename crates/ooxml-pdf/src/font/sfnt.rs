use std::collections::{BTreeMap, HashSet};

use crate::{Font, FontId, PdfError, Tag4};

use super::cff::Cff;

/// A checked SFNT directory and the tables needed for glyph access.
pub(super) struct Face<'a> {
    pub(super) tag: Tag4,
    pub(super) tables: BTreeMap<Tag4, &'a [u8]>,
    pub(super) standalone: Option<&'a [u8]>,
    pub(super) cff: Option<Cff<'a>>,
    pub(super) id: FontId,
    glyph_count: u16,
    metrics_count: u16,
    upem: u16,
    long_loca: bool,
    loca: Vec<usize>,
}

impl<'a> Face<'a> {
    /// Reads the selected face and validates the tables used for embedding.
    pub(super) fn parse(font: &'a Font, id: FontId) -> Result<Self, PdfError> {
        Self::read(&font.data, font.index, id).ok_or(PdfError::MalformedFont { font: id })
    }

    fn read(data: &'a [u8], index: u32, id: FontId) -> Option<Self> {
        let (start, collection_header) = if data.starts_with(b"ttcf") {
            collection_face(data, index)?
        } else if index == 0 {
            (0, 0)
        } else {
            return None;
        };
        let header = data.get(start..start.checked_add(12)?)?;
        let tag = read(header, 0)?;
        if !matches!(&tag, b"\0\x01\0\0" | b"true" | b"OTTO") {
            return None;
        }
        let count = usize::from(u16_at(header, 4)?);
        let directory_end = start.checked_add(12 + count * 16)?;
        let directory = data.get(start + 12..directory_end)?;
        let mut tables = BTreeMap::new();
        let mut ranges = Vec::new();
        for row in directory.as_chunks::<16>().0 {
            let offset = usize::try_from(u32_at(row, 8)?).ok()?;
            let end = offset.checked_add(usize::try_from(u32_at(row, 12)?).ok()?)?;
            let table = data.get(offset..end)?;
            if !table.is_empty() {
                if offset < collection_header || (offset < directory_end && start < end) {
                    return None;
                }
                ranges.push((offset, end));
            }
            if tables.insert(read(row, 0)?, table).is_some() {
                return None;
            }
        }
        ranges.sort_unstable();
        if ranges.windows(2).any(|pair| pair[0].1 > pair[1].0) {
            return None;
        }

        let head = *tables.get(b"head")?;
        let hhea = *tables.get(b"hhea")?;
        let hmtx = *tables.get(b"hmtx")?;
        let maxp = *tables.get(b"maxp")?;
        let upem = u16_at(head, 18)?;
        let glyph_count = u16_at(maxp, 4)?;
        let metrics_count = u16_at(hhea, 34)?;
        let long_loca = match u16_at(head, 50)? {
            0 => false,
            1 => true,
            _ => return None,
        };
        if head.len() < 54
            || u32_at(head, 0)? != 0x0001_0000
            || u32_at(head, 12)? != 0x5f0f_3cf5
            || !(16..=16384).contains(&upem)
            || u32_at(hhea, 0)? != 0x0001_0000
            || u16_at(hhea, 32)? != 0
            || glyph_count == 0
            || !(1..=glyph_count).contains(&metrics_count)
            || hmtx.len() < 2 * (usize::from(glyph_count) + usize::from(metrics_count))
        {
            return None;
        }
        match u32_at(maxp, 0)? {
            0x0000_5000 => {}
            0x0001_0000 if maxp.len() >= 32 => {}
            _ => return None,
        }

        let loca = match tables.get(b"glyf") {
            Some(glyf) => {
                if &tag == b"OTTO" || u32_at(maxp, 0)? != 0x0001_0000 {
                    return None;
                }
                read_loca(tables.get(b"loca")?, glyf, glyph_count, long_loca)?
            }
            None => Vec::new(),
        };
        let cff = match tables.get(b"CFF ") {
            Some(bytes) if &tag == b"OTTO" => Some(Cff::parse(bytes, glyph_count)?),
            Some(_) => return None,
            None => None,
        };

        let face = Self {
            tag,
            tables,
            standalone: (collection_header == 0).then_some(data),
            cff,
            id,
            glyph_count,
            metrics_count,
            upem,
            long_loca,
            loca,
        };
        super::subset::validate_glyphs(&face)?;
        Some(face)
    }

    /// Returns an SFNT table by tag.
    pub(super) fn table(&self, tag: &Tag4) -> Option<&'a [u8]> {
        self.tables.get(tag).copied()
    }

    /// Returns the original glyph count, including .notdef.
    pub(super) fn glyph_count(&self) -> u16 {
        self.glyph_count
    }

    /// Reports whether loca stores 32-bit offsets.
    pub(super) fn long_loca(&self) -> bool {
        self.long_loca
    }

    /// Returns the original glyph bytes, including any padding in loca.
    pub(super) fn glyph(&self, gid: u16) -> Option<&'a [u8]> {
        let index = usize::from(gid);
        self.table(b"glyf")?
            .get(*self.loca.get(index)?..*self.loca.get(index + 1)?)
    }

    /// Scales a font-unit metric to PDF glyph space.
    pub(super) fn scale(&self, units: f32) -> f32 {
        units * (1000.0 / f32::from(self.upem))
    }

    /// Returns the horizontal advance in PDF glyph space.
    pub(super) fn width(&self, gid: u16) -> Option<i32> {
        if gid >= self.glyph_count {
            return None;
        }
        let metric = usize::from(gid.min(self.metrics_count - 1));
        let advance = u16_at(self.table(b"hmtx")?, metric * 4)?;
        Some((f64::from(advance) * 1000.0 / f64::from(self.upem)).round() as i32)
    }

    /// Returns the PDF-compatible PostScript name, when supplied by the face.
    pub(super) fn name(&self) -> Option<String> {
        let name = self.table(b"name")?;
        let count = usize::from(u16_at(name, 2)?);
        let strings = name.get(usize::from(u16_at(name, 4)?)..)?;
        let records = name.get(6..6 + 12 * count)?;
        let mut seen = HashSet::new();
        records.as_chunks::<12>().0.iter().find_map(|row| {
            if u16_at(row, 6)? != 6 {
                return None;
            }
            let start = usize::from(u16_at(row, 10)?);
            let length = usize::from(u16_at(row, 8)?);
            if !(1..=63).contains(&length) {
                return None;
            }
            let bytes = strings.get(start..start + length)?;
            let utf16 = bytes[0] == 0;
            match u16_at(row, 0)? {
                0 | 3 if utf16 && length.is_multiple_of(2) => {}
                1 if !utf16 => {}
                _ => return None,
            }
            if !seen.insert((start, length)) {
                return None;
            }
            let ascii = if utf16 {
                bytes
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|pair| (pair[0] == 0).then_some(pair[1]))
                    .collect::<Option<Vec<_>>>()?
            } else {
                bytes.to_vec()
            };
            if !ascii
                .iter()
                .all(|byte| byte.is_ascii_graphic() && !b"[](){}<>/%".contains(byte))
            {
                return None;
            }
            String::from_utf8(ascii).ok()
        })
    }
}

/// Reads a fixed-width field without trusting its offset.
pub(super) fn read<const N: usize>(data: &[u8], offset: usize) -> Option<[u8; N]> {
    data.get(offset..offset.checked_add(N)?)?.try_into().ok()
}

/// Reads an SFNT unsigned 16-bit field.
pub(super) fn u16_at(data: &[u8], offset: usize) -> Option<u16> {
    read(data, offset).map(u16::from_be_bytes)
}

/// Reads an SFNT signed 16-bit field.
pub(super) fn i16_at(data: &[u8], offset: usize) -> Option<i16> {
    read(data, offset).map(i16::from_be_bytes)
}

/// Reads an SFNT unsigned 32-bit field.
pub(super) fn u32_at(data: &[u8], offset: usize) -> Option<u32> {
    read(data, offset).map(u32::from_be_bytes)
}

fn collection_face(data: &[u8], index: u32) -> Option<(usize, usize)> {
    let tail = match u32_at(data, 4)? {
        0x0001_0000 => 0,
        0x0002_0000 => 12,
        _ => return None,
    };
    let count = u32_at(data, 8)?;
    if index >= count {
        return None;
    }
    let end = 12usize.checked_add(usize::try_from(count).ok()?.checked_mul(4)?)?;
    let header_end = end.checked_add(tail)?;
    data.get(..header_end)?;
    let offset = 12 + usize::try_from(index).ok()? * 4;
    let start = usize::try_from(u32_at(data, offset)?).ok()?;
    (start >= header_end).then_some((start, header_end))
}

fn read_loca(loca: &[u8], glyf: &[u8], count: u16, long: bool) -> Option<Vec<usize>> {
    let mut offsets = Vec::with_capacity(usize::from(count) + 1);
    for index in 0..=usize::from(count) {
        let offset = if long {
            usize::try_from(u32_at(loca, index * 4)?).ok()?
        } else {
            usize::from(u16_at(loca, index * 2)?) * 2
        };
        if offset > glyf.len() || offsets.last().is_some_and(|&last| last > offset) {
            return None;
        }
        offsets.push(offset);
    }
    Some(offsets)
}
