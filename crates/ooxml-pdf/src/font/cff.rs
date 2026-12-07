use super::sfnt::{i16_at, read, u16_at};

/// The glyph addressing of a CFF 1 outline program.
pub(super) struct Cff<'a> {
    pub(super) registry: &'a [u8],
    pub(super) ordering: &'a [u8],
    pub(super) supplement: i32,
    charset: Option<Vec<u16>>,
}

impl<'a> Cff<'a> {
    /// Reads the Top DICT and the CID charset of a single OpenType CFF font.
    pub(super) fn parse(data: &'a [u8], glyph_count: u16) -> Option<Self> {
        let [major, minor, header, off_size] = read(data, 0)?;
        if major != 1 || minor != 0 || header < 4 || !(1..=4).contains(&off_size) {
            return None;
        }
        let (names, rest) = Index::parse(data.get(usize::from(header)..)?)?;
        let (top, rest) = Index::parse(rest)?;
        let (strings, rest) = Index::parse(rest)?;
        Index::parse(rest)?;
        if names.len() != 1 || top.len() != 1 {
            return None;
        }
        let dict = TopDict::parse(top.get(0)?)?;
        let (charstrings, _) = Index::parse(data.get(dict.charstrings?..)?)?;
        if charstrings.len() != usize::from(glyph_count) {
            return None;
        }
        if let Some([registry, ordering, supplement]) = dict.ros {
            let registry = strings.get(usize::try_from(registry.checked_sub(391)?).ok()?)?;
            let ordering = strings.get(usize::try_from(ordering.checked_sub(391)?).ok()?)?;
            if registry.is_empty() || ordering.is_empty() || supplement < 0 {
                return None;
            }
            let offset = dict.charset?;
            if offset < 3 {
                return None;
            }
            let charset = Some(read_charset(data.get(offset..)?, glyph_count)?);
            Some(Self {
                registry,
                ordering,
                supplement,
                charset,
            })
        } else {
            Some(Self {
                registry: b"Adobe",
                ordering: b"Identity",
                supplement: 0,
                charset: None,
            })
        }
    }

    /// Returns the native CFF CID of an original glyph.
    pub(super) fn cid(&self, gid: u16) -> u16 {
        self.charset
            .as_ref()
            .map_or(gid, |cids| cids[usize::from(gid)])
    }
}

struct Index<'a> {
    offsets: &'a [u8],
    size: usize,
    data: &'a [u8],
}

impl<'a> Index<'a> {
    fn parse(bytes: &'a [u8]) -> Option<(Self, &'a [u8])> {
        let count = usize::from(u16_at(bytes, 0)?);
        if count == 0 {
            return Some((
                Self {
                    offsets: &[],
                    size: 1,
                    data: &[],
                },
                bytes.get(2..)?,
            ));
        }
        let size = usize::from(*bytes.get(2)?);
        if !(1..=4).contains(&size) {
            return None;
        }
        let data_start = 3 + (count + 1) * size;
        let offsets = bytes.get(3..data_start)?;
        let mut previous = 1;
        for (index, chunk) in offsets.chunks_exact(size).enumerate() {
            let offset = index_offset(chunk)?;
            if offset < previous || (index == 0 && offset != 1) {
                return None;
            }
            previous = offset;
        }
        let end = data_start.checked_add(previous - 1)?;
        Some((
            Self {
                offsets,
                size,
                data: bytes.get(data_start..end)?,
            },
            bytes.get(end..)?,
        ))
    }

    fn len(&self) -> usize {
        (self.offsets.len() / self.size).saturating_sub(1)
    }

    fn get(&self, index: usize) -> Option<&'a [u8]> {
        if index >= self.len() {
            return None;
        }
        let offset = index * self.size;
        let first = index_offset(self.offsets.get(offset..offset + self.size)?)?;
        let last = index_offset(
            self.offsets
                .get(offset + self.size..offset + 2 * self.size)?,
        )?;
        self.data.get(first - 1..last - 1)
    }
}

fn index_offset(chunk: &[u8]) -> Option<usize> {
    let mut bytes = [0; 4];
    bytes
        .get_mut(4usize.checked_sub(chunk.len())?..)?
        .copy_from_slice(chunk);
    usize::try_from(u32::from_be_bytes(bytes)).ok()
}

#[derive(Default)]
struct TopDict {
    ros: Option<[i32; 3]>,
    charset: Option<usize>,
    charstrings: Option<usize>,
}

impl TopDict {
    fn parse(data: &[u8]) -> Option<Self> {
        let mut dict = Self::default();
        let mut args = Vec::new();
        let mut pos = 0;
        while let Some(&byte) = data.get(pos) {
            pos += 1;
            let operand = match byte {
                28 => {
                    let value = i16_at(data, pos)?;
                    pos += 2;
                    Some(i32::from(value))
                }
                29 => {
                    let value = read(data, pos).map(i32::from_be_bytes)?;
                    pos += 4;
                    Some(value)
                }
                30 => {
                    loop {
                        let byte = *data.get(pos)?;
                        pos += 1;
                        if byte >> 4 == 15 || byte & 15 == 15 {
                            break;
                        }
                    }
                    None
                }
                32..=246 => Some(i32::from(byte) - 139),
                247..=254 => {
                    let next = i32::from(*data.get(pos)?);
                    pos += 1;
                    Some(if byte <= 250 {
                        (i32::from(byte) - 247) * 256 + next + 108
                    } else {
                        -((i32::from(byte) - 251) * 256 + next + 108)
                    })
                }
                0..=21 => {
                    match byte {
                        12 => {
                            let op = *data.get(pos)?;
                            pos += 1;
                            if op == 30 {
                                let [Some(a), Some(b), Some(c)] = args.as_slice() else {
                                    return None;
                                };
                                dict.ros = Some([*a, *b, *c]);
                            }
                        }
                        15 | 17 => {
                            let [Some(offset)] = args.as_slice() else {
                                return None;
                            };
                            let offset = Some(usize::try_from(*offset).ok()?);
                            if byte == 15 {
                                dict.charset = offset;
                            } else {
                                dict.charstrings = offset;
                            }
                        }
                        _ => {}
                    }
                    args.clear();
                    continue;
                }
                _ => return None,
            };
            if args.len() == 48 {
                return None;
            }
            args.push(operand);
        }
        args.is_empty().then_some(dict)
    }
}

fn read_charset(data: &[u8], count: u16) -> Option<Vec<u16>> {
    let (&format, mut records) = data.split_first()?;
    let mut cids = vec![0];
    while cids.len() < usize::from(count) {
        let first = u16_at(records, 0)?;
        let (left, size) = match format {
            0 => (0, 2),
            1 => (u16::from(*records.get(2)?), 3),
            2 => (u16_at(records, 2)?, 4),
            _ => return None,
        };
        if cids.len() + usize::from(left) >= usize::from(count) {
            return None;
        }
        cids.extend(first..=first.checked_add(left)?);
        records = records.get(size..)?;
    }
    Some(cids)
}
