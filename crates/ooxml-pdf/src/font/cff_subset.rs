use std::collections::{BTreeMap, HashSet};

use super::{Cff, Index, entries, integer, take, u16_at};

const CHARSET: u16 = 15;
const CHAR_STRINGS: u16 = 17;
const PRIVATE: u16 = 18;
const SUBRS: u16 = 19;
const FD_ARRAY: u16 = 0x0c24;
const FD_SELECT: u16 = 0x0c25;
const LIMIT: usize = 32 * 1024 * 1024;

#[derive(Clone, Copy)]
enum Kind {
    Top,
    Font,
    Private,
}

#[derive(Default)]
struct Dict {
    bytes: Vec<u8>,
    offsets: BTreeMap<u16, (usize, usize)>,
    private_len: usize,
}

impl Dict {
    fn parse(data: &[u8], kind: Kind) -> Option<Self> {
        use Kind::*;

        u16::try_from(data.len()).ok()?;
        let mut dict = Self::default();
        let mut seen = HashSet::new();
        entries(data, |op, args, raw| {
            if !seen.insert(op) {
                return None;
            }
            let offset = match (kind, op, args) {
                (Top, CHARSET | CHAR_STRINGS | FD_ARRAY | FD_SELECT, [Some(n)])
                | (Private, SUBRS, [Some(n)]) => *n,
                (Font, PRIVATE, [Some(size), Some(n)]) => {
                    dict.private_len = usize::try_from(*size).ok()?;
                    dict.bytes.extend([29, 0, 0, 0, 0]);
                    *n
                }
                (Top, 0..=4 | 13 | 0x0c00..=0x0c05 | 0x0c08 | 0x0c15 | 0x0c16, [_])
                | (Top, 0x0c1e, [Some(_), Some(_), Some(_)])
                | (Top, 0x0c1f..=0x0c23, [_])
                | (Top | Font, 5, [_, _, _, _])
                | (Top | Font, 0x0c07, [_, _, _, _, _, _])
                | (Top | Font, 0x0c06, [Some(2)])
                | (Font, 0x0c26, [Some(_)])
                | (Private, 6..=9 | 0x0c0c | 0x0c0d, _)
                | (Private, 10 | 11 | 20 | 21, [_])
                | (Private, 0x0c09..=0x0c0b | 0x0c0e | 0x0c11..=0x0c13, [_]) => {
                    dict.bytes.extend_from_slice(raw);
                    return Some(());
                }
                _ => return None,
            };
            dict.bytes.push(29);
            dict.offsets
                .insert(op, (usize::try_from(offset).ok()?, dict.bytes.len()));
            dict.bytes.extend([0; 4]);
            if op > 255 {
                dict.bytes.extend(op.to_be_bytes());
            } else {
                dict.bytes.push(op as u8);
            }
            Some(())
        })?;
        u16::try_from(dict.bytes.len()).ok()?;
        Some(dict)
    }

    fn offset(&self, op: u16) -> Option<usize> {
        Some(self.offsets.get(&op)?.0)
    }

    fn relocate(&mut self, op: u16, value: usize) -> Option<()> {
        let pos = self.offsets.get(&op)?.1;
        self.bytes[pos..pos + 4].copy_from_slice(&i32::try_from(value).ok()?.to_be_bytes());
        if op == PRIVATE {
            self.bytes[pos - 5..pos - 1]
                .copy_from_slice(&i32::try_from(self.private_len).ok()?.to_be_bytes());
        }
        Some(())
    }
}

struct Reader<'a> {
    data: &'a [u8],
    ranges: BTreeMap<usize, usize>,
}

impl<'a> Reader<'a> {
    fn claim(&mut self, start: usize, len: usize) -> Option<&'a [u8]> {
        let end = start.checked_add(len)?;
        let bytes = self.data.get(start..end)?;
        if len != 0 {
            if self
                .ranges
                .range(..end)
                .next_back()
                .is_some_and(|(_, &last)| last > start)
            {
                return None;
            }
            self.ranges.insert(start, end);
        }
        Some(bytes)
    }

    fn index(&mut self, start: usize) -> Option<Index<'a>> {
        let data = self.data.get(start..)?;
        let (index, rest) = Index::parse(data)?;
        self.claim(start, data.len() - rest.len())?;
        Some(index)
    }

    fn select(&mut self, start: usize, count: usize) -> Option<Vec<u8>> {
        let data = self.data.get(start..)?;
        match data.first()? {
            0 => Some(self.claim(start, count + 1)?[1..].to_vec()),
            3 => {
                let ranges = usize::from(u16_at(data, 1)?);
                let records = self.claim(start, 5 + 3 * ranges)?;
                let mut select = Vec::with_capacity(count);
                for pos in (3..3 + ranges * 3).step_by(3) {
                    let first = usize::from(u16_at(records, pos)?);
                    let end = usize::from(u16_at(records, pos + 3)?);
                    if first != select.len() || end <= first || end > count {
                        return None;
                    }
                    select.resize(end, records[pos + 2]);
                }
                (select.len() == count).then_some(select)
            }
            _ => None,
        }
    }
}

struct FontDict<'a> {
    font: Dict,
    private: Dict,
    locals: Option<Subrs<'a>>,
}

struct Program<'a> {
    top: Dict,
    chars: Index<'a>,
    globals: Subrs<'a>,
    select: Vec<u8>,
    fonts: Vec<FontDict<'a>>,
    work: usize,
}

impl<'a> Program<'a> {
    fn parse(cff: &Cff<'a>) -> Option<Self> {
        if cff.data.len() > LIMIT {
            return None;
        }
        let mut reader = Reader {
            data: cff.data,
            ranges: BTreeMap::new(),
        };
        let top = Dict::parse(cff.top, Kind::Top)?;
        reader.claim(0, cff.index_end)?;
        reader.claim(top.offset(CHARSET)?, cff.charset_len)?;
        let chars = cff.charstrings;
        reader.claim(
            top.offset(CHAR_STRINGS)?,
            3 + chars.offsets.len() + chars.data.len(),
        )?;
        let array = reader.index(top.offset(FD_ARRAY)?)?;
        let select = reader.select(top.offset(FD_SELECT)?, chars.len())?;
        if array.len() > 256 || select.iter().any(|&fd| usize::from(fd) >= array.len()) {
            return None;
        }
        let mut fonts = Vec::new();
        for i in 0..array.len() {
            let font = Dict::parse(array.get(i)?, Kind::Font)?;
            let start = font.offset(PRIVATE)?;
            let private = Dict::parse(reader.claim(start, font.private_len)?, Kind::Private)?;
            let locals = match private.offset(SUBRS) {
                Some(n) => Some(Subrs::new(reader.index(start.checked_add(n)?)?)),
                None => None,
            };
            fonts.push(FontDict {
                font,
                private,
                locals,
            });
        }
        Some(Self {
            top,
            chars,
            globals: Subrs::new(cff.globals),
            select,
            fonts,
            work: LIMIT,
        })
    }

    fn trace(&mut self, gid: usize) -> Option<Trace> {
        let fd = self.fonts.get_mut(usize::from(*self.select.get(gid)?))?;
        let mut trace = Trace::default();
        trace.run(
            self.chars.get(gid)?,
            &mut self.globals,
            &mut fd.locals,
            &mut self.work,
            0,
        )?;
        Some(trace)
    }
}

struct Subrs<'a> {
    index: Index<'a>,
    used: Vec<bool>,
}

impl<'a> Subrs<'a> {
    fn new(index: Index<'a>) -> Self {
        Self {
            index,
            used: vec![false; index.len()],
        }
    }

    fn call(&mut self, operand: i32) -> Option<&'a [u8]> {
        let bias = match self.index.len() {
            0..1240 => 107,
            1240..33900 => 1131,
            _ => 32768,
        };
        let i = usize::try_from(operand.checked_add(bias)?).ok()?;
        *self.used.get_mut(i)? = true;
        self.index.get(i)
    }

    fn write(&self, out: &mut Vec<u8>) -> Option<()> {
        let mut objects = Vec::with_capacity(self.index.len());
        for (i, &used) in self.used.iter().enumerate() {
            objects.push(if used { self.index.get(i)? } else { &[11] });
        }
        write_index(out, &objects)?;
        Some(())
    }
}

#[derive(Default)]
struct Trace {
    stack: Vec<Option<i32>>,
    stems: usize,
    width_seen: bool,
    #[cfg(any(debug_assertions, test))]
    resolved: Vec<u8>,
}

impl Trace {
    /// True ends the glyph, false returns to the caller.
    fn run<'a>(
        &mut self,
        mut code: &[u8],
        globals: &mut Subrs<'a>,
        locals: &mut Option<Subrs<'a>>,
        work: &mut usize,
        depth: usize,
    ) -> Option<bool> {
        if depth > 10 || code.len() > 65535 {
            return None;
        }
        *work = work.checked_sub(code.len() + 2)?;
        #[cfg(any(debug_assertions, test))]
        {
            self.resolved.extend((code.len() as u16).to_be_bytes());
            self.resolved.extend_from_slice(code);
        }
        loop {
            let [op] = take::<1>(&mut code)?;
            let n = self.stack.len();
            match op {
                28 | 32..=255 if n < 48 => {
                    let number = if op == 255 {
                        let fixed = i32::from_be_bytes(take(&mut code)?);
                        (fixed & 0xffff == 0).then_some(fixed >> 16)
                    } else {
                        Some(integer(op, &mut code)?)
                    };
                    self.stack.push(number);
                    continue;
                }
                10 | 29 => {
                    let operand = self.stack.pop()??;
                    let sub = if op == 10 {
                        locals.as_mut()?.call(operand)?
                    } else {
                        globals.call(operand)?
                    };
                    if self.run(sub, globals, locals, work, depth + 1)? {
                        return Some(true);
                    }
                    continue;
                }
                11 if depth > 0 => return Some(false),
                14 if n == 0 || (!self.width_seen && n == 1) => return Some(true),
                1 | 3 | 18 | 19 | 20 | 23 => {
                    if self.width_seen && !n.is_multiple_of(2) {
                        return None;
                    }
                    self.stems += n / 2;
                    if self.stems > 96 {
                        return None;
                    }
                    if matches!(op, 19 | 20) {
                        code = code.get(self.stems.div_ceil(8)..)?;
                    }
                }
                4 | 22 if n == 1 || (!self.width_seen && n == 2) => {}
                21 if n == 2 || (!self.width_seen && n == 3) => {}
                5 if n >= 2 && n.is_multiple_of(2) => {}
                6 | 7 if n > 0 => {}
                8 if n >= 6 && n.is_multiple_of(6) => {}
                24 if n >= 8 && n % 6 == 2 => {}
                25 if n >= 8 && n.is_multiple_of(2) => {}
                26 | 27 | 30 | 31 if n >= 4 && n % 4 <= 1 => {}
                12 => match (take::<1>(&mut code)?[0], n) {
                    (34, 7) | (35, 13) | (36, 9) | (37, 11) => {}
                    _ => return None,
                },
                _ => return None,
            }
            self.width_seen = true;
            self.stack.clear();
        }
    }
}

fn write_index(out: &mut Vec<u8>, objects: &[&[u8]]) -> Option<usize> {
    out.extend(u16::try_from(objects.len()).ok()?.to_be_bytes());
    if objects.is_empty() {
        return Some(out.len());
    }
    let len = objects
        .iter()
        .try_fold(0usize, |n, b| n.checked_add(b.len()))?;
    if out.len().checked_add(len)? > LIMIT {
        return None;
    }
    let size = (len + 1).ilog2() as usize / 8 + 1;
    out.push(size as u8);
    let mut offset = 1u32;
    out.extend_from_slice(&offset.to_be_bytes()[4 - size..]);
    for object in objects {
        offset += object.len() as u32;
        out.extend_from_slice(&offset.to_be_bytes()[4 - size..]);
    }
    let start = out.len();
    for object in objects {
        out.extend_from_slice(object);
    }
    Some(start)
}

impl Program<'_> {
    fn write(&mut self, cff: &Cff<'_>, gids: &[usize], name: &str) -> Option<(Vec<u8>, String)> {
        let mut out = vec![1, 0, 4, 4];
        let name_pos = write_index(&mut out, &[format!("AAAAAA+{name}").as_bytes()])?;
        let top_pos = write_index(&mut out, &[&self.top.bytes])?;
        let strings = (0..cff.strings.len())
            .map(|i| cff.strings.get(i))
            .collect::<Option<Vec<_>>>()?;
        write_index(&mut out, &strings)?;
        self.globals.write(&mut out)?;

        self.top.relocate(CHARSET, out.len())?;
        out.push(0);
        let charset = cff.charset.as_ref()?;
        for &gid in gids.iter().skip(1) {
            out.extend(charset.get(gid)?.to_be_bytes());
        }
        self.top.relocate(CHAR_STRINGS, out.len())?;
        let chars = gids
            .iter()
            .map(|&gid| self.chars.get(gid))
            .collect::<Option<Vec<_>>>()?;
        write_index(&mut out, &chars)?;

        let mut remap = [None; 256];
        for &gid in gids {
            remap[usize::from(self.select[gid])] = Some(0);
        }
        let mut array = Vec::new();
        for (i, fd) in self.fonts.iter_mut().enumerate() {
            if remap[i].is_none() {
                continue;
            }
            remap[i] = Some(u8::try_from(array.len()).ok()?);
            fd.font.private_len = fd.private.bytes.len();
            fd.font.relocate(PRIVATE, out.len())?;
            if fd.locals.is_some() {
                fd.private.relocate(SUBRS, fd.font.private_len)?;
            }
            out.extend_from_slice(&fd.private.bytes);
            if let Some(locals) = &fd.locals {
                locals.write(&mut out)?;
            }
            array.push(fd.font.bytes.as_slice());
        }
        self.top.relocate(FD_ARRAY, out.len())?;
        write_index(&mut out, &array)?;
        self.top.relocate(FD_SELECT, out.len())?;
        out.push(0);
        for &gid in gids {
            out.push(remap[usize::from(self.select[gid])]?);
        }
        out[top_pos..top_pos + self.top.bytes.len()].copy_from_slice(&self.top.bytes);
        if out.len() >= cff.data.len() {
            return None;
        }
        let tag = crate::font::subset_tag(&out);
        out[name_pos..name_pos + 6].copy_from_slice(tag.as_bytes());
        Some((out, format!("{tag}+{name}")))
    }

    #[cfg(any(debug_assertions, test))]
    fn verify(&mut self, cff: &Cff<'_>, gids: &[usize], bytes: &[u8]) -> Option<()> {
        let subset = Cff::parse(bytes, u16::try_from(gids.len()).ok()?)?;
        let mut result = Program::parse(&subset)?;
        self.work = LIMIT;
        for (new, &old) in gids.iter().enumerate() {
            if subset.cid(new as u16) != cff.cid(old as u16)
                || self.trace(old)?.resolved != result.trace(new)?.resolved
            {
                return None;
            }
        }
        Some(())
    }
}

impl Cff<'_> {
    pub(in crate::font) fn subset(
        &self,
        used: impl Iterator<Item = u16>,
        name: &str,
    ) -> Option<(Vec<u8>, String)> {
        let mut gids = vec![0];
        gids.extend(used.filter(|&gid| gid != 0).map(usize::from));
        if gids.len() >= self.charstrings.len() {
            return None;
        }
        let mut program = Program::parse(self)?;
        for &gid in &gids {
            program.trace(gid)?;
        }
        let (bytes, name) = program.write(self, &gids, name)?;
        #[cfg(any(debug_assertions, test))]
        program.verify(self, &gids, &bytes)?;
        Some((bytes, name))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn indexes_use_the_smallest_offset_width_and_keep_the_call_bias() {
        for (len, size) in [(254, 1), (255, 2), (65534, 2), (65535, 3)] {
            let mut out = Vec::new();
            write_index(&mut out, &[&vec![11; len]]).unwrap();
            assert_eq!(out[2], size);
            assert_eq!(Index::parse(&out).unwrap().0.get(0).unwrap().len(), len);
        }
        for (count, bias) in [(1239, 107), (1240, 1131), (33899, 1131), (33900, 32768)] {
            let mut out = Vec::new();
            let mut objects = vec![&[139, 11][..]; count];
            objects[0] = &[140, 11];
            write_index(&mut out, &objects).unwrap();
            let mut subrs = Subrs::new(Index::parse(&out).unwrap().0);
            assert_eq!(subrs.call(-bias).unwrap(), &[140, 11]);
            let mut trimmed = Vec::new();
            subrs.write(&mut trimmed).unwrap();
            let index = Index::parse(&trimmed).unwrap().0;
            assert_eq!(index.len(), count);
            assert_eq!(index.get(0).unwrap(), &[140, 11]);
            assert_eq!(index.get(count - 1).unwrap(), &[11]);
        }
    }

    #[test]
    fn trace_bounds_the_whole_call_tree_and_accepts_ten_levels() {
        let calls: Vec<_> = (0..10).map(|i| [33 + i, 29, 11]).collect();
        let mut objects: Vec<&[u8]> = calls.iter().map(|call| call.as_slice()).collect();
        objects.push(&[11]);
        let mut out = Vec::new();
        write_index(&mut out, &objects).unwrap();
        let mut globals = Subrs::new(Index::parse(&out).unwrap().0);
        let mut run = |op, mut budget| {
            Trace::default().run(&[op, 29, 14], &mut globals, &mut None, &mut budget, 0)
        };
        assert_eq!(run(32, LIMIT), None);
        assert_eq!(run(33, LIMIT), Some(true));
        assert_eq!(run(33, 50), None);
    }

    #[test]
    fn fixed_point_and_two_byte_operands_can_cross_call_boundaries() {
        let mut out = Vec::new();
        write_index(&mut out, &[&[251, 0, 21, 11]]).unwrap();
        let mut globals = Subrs::new(Index::parse(&out).unwrap().0);
        let mut work = LIMIT;
        let code = [247, 0, 255, 255, 149, 0, 0, 29, 14];
        let mut trace = Trace::default();
        assert_eq!(
            trace.run(&code, &mut globals, &mut None, &mut work, 0),
            Some(true)
        );
        assert_eq!(globals.used, [true]);
    }
}
