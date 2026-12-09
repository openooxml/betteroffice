use alloc::collections::BTreeSet;
use alloc::vec::Vec;
use core::cell::Cell;
use core::mem::size_of;
use core::ops::Range;

use brotli_decompressor::{
    Allocator, BrotliDecompressStream, BrotliResult, BrotliState, SliceWrapper, SliceWrapperMut,
};

use crate::woff2t::{Reader, add, padded, scan_glyphs};
use crate::{DecodeError, Decoded, sfnt};

type Result<T> = core::result::Result<T, DecodeError>;
const INVALID: DecodeError = DecodeError::Woff2Reconstruction;
const MAX_TABLES: usize = 4095;
const BROTLI_HEAP_BUDGET: usize = 32 << 20;
const KNOWN_TAGS: [&[u8; 4]; 63] = [
    b"cmap", b"head", b"hhea", b"hmtx", b"maxp", b"name", b"OS/2", b"post", b"cvt ", b"fpgm",
    b"glyf", b"loca", b"prep", b"CFF ", b"VORG", b"EBDT", b"EBLC", b"gasp", b"hdmx", b"kern",
    b"LTSH", b"PCLT", b"VDMX", b"vhea", b"vmtx", b"BASE", b"GDEF", b"GPOS", b"GSUB", b"EBSC",
    b"JSTF", b"MATH", b"CBDT", b"CBLC", b"COLR", b"CPAL", b"SVG ", b"sbix", b"acnt", b"avar",
    b"bdat", b"bloc", b"bsln", b"cvar", b"fdsc", b"feat", b"fmtx", b"fvar", b"gvar", b"hsty",
    b"just", b"lcar", b"mort", b"morx", b"opbd", b"prop", b"trak", b"Zapf", b"Silf", b"Glat",
    b"Gloc", b"Feat", b"Sill",
];

pub(super) fn decode(bytes: &[u8], dict: Option<&[u8]>, limit: usize) -> Result<Decoded> {
    if dict.is_some() {
        return Err(INVALID);
    }
    let directory = Directory::parse(bytes, limit)?;
    let mut sfnt_bound = 0;
    let font = wuff::decompress_woff2_with_custom_brotli(bytes, &mut |compressed, expected| {
        let (output, bound) = directory
            .decompress(compressed, expected, limit)
            .map_err(|_| wuff::WuffErr::GenericError)?;
        sfnt_bound = bound;
        Ok(output)
    })
    .map_err(|_| INVALID)?;
    if font.len() > sfnt_bound {
        return Err(INVALID);
    }
    for table in sfnt::tables(&font).map_err(|_| INVALID)? {
        let _ = table.map_err(|_| INVALID)?;
    }
    Ok(Decoded {
        font,
        payload: None,
    })
}

struct Directory {
    stream_size: usize,
    fixed_size: usize,
    glyf: Option<Range<usize>>,
    loca_size: Option<usize>,
    hhea: Option<Range<usize>>,
    hmtx: bool,
}

impl Directory {
    fn parse(bytes: &[u8], limit: usize) -> Result<Self> {
        let mut input = Reader(bytes);
        let signature = input.take(4)?;
        let flavor = input.take(4)?;
        if signature != b"wOF2" || !sfnt::is_flavor(flavor) || input.u32()? != bytes.len() {
            return Err(INVALID);
        }
        let tables = input.u16()?;
        if !(1..=MAX_TABLES).contains(&tables) || input.u16()? != 0 {
            return Err(INVALID);
        }
        let header_size = 12 + 16 * tables;
        input.take(4)?;
        let compressed_size = input.u32()?;
        input.take(4)?;
        let meta_offset = input.u32()?;
        let meta_length = input.u32()?;
        input.u32()?;
        let priv_offset = input.u32()?;
        let priv_length = input.u32()?;

        let mut directory = Self {
            stream_size: 0,
            fixed_size: header_size,
            glyf: None,
            loca_size: None,
            hhea: None,
            hmtx: false,
        };
        directory.read_tables(&mut input, tables, limit)?;

        input.take(compressed_size)?;
        let compressed_end = bytes.len() - input.0.len();
        let meta_end = block_end(meta_offset, meta_length, compressed_end, bytes.len())?;
        block_end(priv_offset, priv_length, meta_end, bytes.len())?;
        Ok(directory)
    }

    fn read_tables(&mut self, input: &mut Reader<'_>, tables: usize, limit: usize) -> Result<()> {
        let mut tags = BTreeSet::new();
        let mut original_size = self.fixed_size;
        for _ in 0..tables {
            let flags = input.u8()?;
            let tag = match KNOWN_TAGS.get(usize::from(flags & 63)) {
                Some(&tag) => tag.as_slice(),
                None => input.take(4)?,
            };
            if !tags.insert(tag) {
                return Err(INVALID);
            }
            let transformed = match (tag, flags >> 6) {
                (b"glyf" | b"loca", 0) | (b"hmtx", 1) => true,
                (b"glyf" | b"loca", 3) | (_, 0) => false,
                _ => return Err(INVALID),
            };
            let original = input.base128()?;
            let stored = if transformed {
                input.base128()?
            } else {
                original
            };
            add(&mut original_size, padded(original)?, limit)?;
            let start = self.stream_size;
            add(&mut self.stream_size, stored, limit)?;
            let range = start..self.stream_size;
            match (tag, transformed) {
                (b"glyf", true) => self.glyf = Some(range),
                (b"loca", true) if stored == 0 => {
                    self.loca_size = Some(original);
                    add(&mut self.fixed_size, padded(original)?, limit)?;
                }
                (b"loca", true) => return Err(INVALID),
                (b"hmtx", true) => self.hmtx = true,
                _ => {
                    if tag == b"hhea" {
                        self.hhea = Some(range);
                    }
                    add(&mut self.fixed_size, padded(original)?, limit)?;
                }
            }
        }
        if self.glyf.is_some() != self.loca_size.is_some() {
            return Err(INVALID);
        }
        Ok(())
    }

    fn decompress(
        &self,
        compressed: &[u8],
        expected: usize,
        limit: usize,
    ) -> Result<(Vec<u8>, usize)> {
        if expected != self.stream_size {
            return Err(INVALID);
        }
        let output = decompress_brotli(compressed, expected, BROTLI_HEAP_BUDGET)?;
        let mut sfnt_size = self.fixed_size;
        let mut glyphs = None;
        if let Some(range) = &self.glyf {
            let glyf = output.get(range.clone()).ok_or(INVALID)?;
            let (glyf_size, loca_size) = scan_glyphs(glyf, limit, limit)?;
            let mut glyph_header = Reader(glyf);
            glyph_header.take(4)?;
            glyphs = Some(glyph_header.u16()?);
            let index_format = glyph_header.u16()?;
            if self.loca_size != Some(loca_size)
                || (index_format == 0 && glyf_size > usize::from(u16::MAX) * 2)
            {
                return Err(INVALID);
            }
            add(&mut sfnt_size, glyf_size, limit)?;
        }
        if self.hmtx {
            let glyphs = glyphs.ok_or(INVALID)?;
            let hhea = output
                .get(self.hhea.clone().ok_or(INVALID)?)
                .ok_or(INVALID)?;
            let mut input = Reader(hhea);
            input.take(34)?;
            let metrics = input.u16()?;
            if !(1..=glyphs).contains(&metrics) {
                return Err(INVALID);
            }
            add(&mut sfnt_size, padded(2 * (glyphs + metrics))?, limit)?;
        }
        Ok((output, sfnt_size))
    }
}

fn block_end(offset: usize, length: usize, previous_end: usize, file_len: usize) -> Result<usize> {
    match (offset, length) {
        (0, 0) => Ok(previous_end),
        (0, _) | (_, 0) => Err(INVALID),
        _ if offset < previous_end => Err(INVALID),
        _ => offset
            .checked_add(length)
            .filter(|&end| end <= file_len)
            .ok_or(INVALID),
    }
}

fn decompress_brotli(compressed: &[u8], expected: usize, budget: usize) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output.try_reserve_exact(expected).map_err(|_| INVALID)?;
    output.resize(expected, 0);
    let mut available_in = compressed.len();
    let mut input_offset = 0;
    let mut available_out = expected;
    let mut output_offset = 0;
    let mut total_out = 0;
    let budget = Cell::new(budget);
    let mut state = BrotliState::new_strict(Heap(&budget), Heap(&budget), Heap(&budget));
    let result = BrotliDecompressStream(
        &mut available_in,
        &mut input_offset,
        compressed,
        &mut available_out,
        &mut output_offset,
        &mut output,
        &mut total_out,
        &mut state,
    );
    let padding = compressed.get(input_offset..).ok_or(INVALID)?;
    if !matches!(result, BrotliResult::ResultSuccess)
        || output_offset != expected
        || padding.len() > 3
        || padding.iter().any(|&byte| byte != 0)
    {
        return Err(INVALID);
    }
    Ok(output)
}

struct Heap<'a>(&'a Cell<usize>);

#[derive(Default)]
struct Buffer<'a, T>(Vec<T>, Option<&'a Cell<usize>>);

impl<T> Drop for Buffer<'_, T> {
    fn drop(&mut self) {
        if let Some(budget) = self.1 {
            budget.set(budget.get() + self.0.len() * size_of::<T>());
        }
    }
}

impl<T> SliceWrapper<T> for Buffer<'_, T> {
    fn slice(&self) -> &[T] {
        &self.0
    }
}

impl<T> SliceWrapperMut<T> for Buffer<'_, T> {
    fn slice_mut(&mut self) -> &mut [T] {
        &mut self.0
    }
}

impl<'a, T: Clone + Default> Allocator<T> for Heap<'a> {
    type AllocatedMemory = Buffer<'a, T>;

    fn alloc_cell(&mut self, len: usize) -> Self::AllocatedMemory {
        let Some(remaining) = len
            .checked_mul(size_of::<T>())
            .and_then(|bytes| self.0.get().checked_sub(bytes))
        else {
            return Buffer::default();
        };
        let mut data = Vec::new();
        if data.try_reserve_exact(len).is_err() {
            return Buffer::default();
        }
        data.resize(len, T::default());
        self.0.set(remaining);
        Buffer(data, Some(self.0))
    }

    fn free_cell(&mut self, _: Self::AllocatedMemory) {}
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn brotli_allocations_stay_within_the_budget() {
        let budget = Cell::new(64);
        let mut heap = Heap(&budget);
        let held: Buffer<'_, u32> = heap.alloc_cell(12);
        assert_eq!(held.slice().len(), 12);
        let refused: Buffer<'_, u32> = heap.alloc_cell(5);
        assert!(refused.slice().is_empty());
        let overflow: Buffer<'_, u32> = heap.alloc_cell(usize::MAX);
        assert!(overflow.slice().is_empty());
        drop((refused, overflow));
        assert_eq!(budget.get(), 16);
        heap.free_cell(held);
        assert_eq!(budget.get(), 64);
    }

    #[test]
    fn refused_brotli_allocations_return_an_error() {
        let bytes = include_bytes!("../tests/fixtures/Synthetic-Regular.woff2");
        let mut input = Reader(bytes);
        input.take(12).unwrap();
        let tables = input.u16().unwrap();
        input.take(6).unwrap();
        let compressed_size = input.u32().unwrap();
        input.take(24).unwrap();
        let mut directory = Directory::parse(bytes, 1 << 20).unwrap();
        directory.stream_size = 0;
        directory.fixed_size = 0;
        directory
            .read_tables(&mut input, tables, 1 << 20)
            .unwrap();
        let compressed = input.take(compressed_size).unwrap();

        let mut refused = 0;
        for budget in (0..=BROTLI_HEAP_BUDGET).step_by(1024) {
            match decompress_brotli(compressed, directory.stream_size, budget) {
                Ok(output) => {
                    assert_eq!(output.len(), directory.stream_size);
                    break;
                }
                Err(error) => assert_eq!(error, INVALID),
            }
            refused += 1;
        }
        assert!((2..=BROTLI_HEAP_BUDGET / 1024).contains(&refused));
    }
}
