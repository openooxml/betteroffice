#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) struct Marks {
    pub(crate) lt: u64,
    pub(crate) gt: u64,
    pub(crate) quote: u64,
    pub(crate) not_plain: u64,
}

pub(crate) fn first_block(input: &[u8]) -> Marks {
    if let Some(block) = input.first_chunk::<64>() {
        return marks(block);
    }
    let mut tail = [0; 64];
    tail[..input.len()].copy_from_slice(input);
    marks(&tail)
}

#[cfg(not(any(
    target_arch = "x86_64",
    target_arch = "aarch64",
    target_arch = "wasm32"
)))]
compile_error!(
    "betteroffice-xlsx-parse supports 64-bit x86 (x86_64), 64-bit ARM (aarch64) and WebAssembly (wasm32)"
);

#[cfg(target_arch = "x86_64")]
pub(crate) fn marks(block: &[u8; 64]) -> Marks {
    // SAFETY: SSE2 is baseline on x86_64.
    unsafe { sse2(block) }
}

#[cfg(target_arch = "x86_64")]
#[target_feature(enable = "sse2")]
fn sse2(block: &[u8; 64]) -> Marks {
    use core::arch::x86_64::*;

    let mut out = Marks::default();
    for (i, chunk) in block.as_chunks::<16>().0.iter().enumerate() {
        let shift = i * 16;
        // SAFETY: each unaligned load spans exactly one 16-byte chunk.
        let bytes = unsafe { _mm_loadu_si128(chunk.as_ptr().cast()) };
        let eq = |b| _mm_cmpeq_epi8(bytes, _mm_set1_epi8(b as i8));
        let mask = |v| (_mm_movemask_epi8(v) as u64) << shift;
        out.lt |= mask(eq(b'<'));
        out.gt |= mask(eq(b'>'));
        out.quote |= mask(eq(b'"'));
        out.not_plain |= mask(_mm_or_si128(eq(b'&'), eq(b'\r')));
    }
    out
}

#[cfg(target_arch = "wasm32")]
#[target_feature(enable = "simd128")]
pub(crate) fn marks(block: &[u8; 64]) -> Marks {
    use core::arch::wasm32::*;

    let mut out = Marks::default();
    for (i, chunk) in block.as_chunks::<16>().0.iter().enumerate() {
        let shift = i * 16;
        // SAFETY: v128_load accepts an unaligned pointer to these 16 bytes.
        let bytes = unsafe { v128_load(chunk.as_ptr().cast()) };
        let eq = |b| u8x16_eq(bytes, u8x16_splat(b));
        let mask = |v| u64::from(u8x16_bitmask(v)) << shift;
        out.lt |= mask(eq(b'<'));
        out.gt |= mask(eq(b'>'));
        out.quote |= mask(eq(b'"'));
        out.not_plain |= mask(v128_or(eq(b'&'), eq(b'\r')));
    }
    out
}

#[cfg(target_arch = "aarch64")]
pub(crate) fn marks(block: &[u8; 64]) -> Marks {
    // SAFETY: NEON is baseline on aarch64.
    unsafe { neon(block) }
}

#[cfg(target_arch = "aarch64")]
#[target_feature(enable = "neon")]
fn neon(block: &[u8; 64]) -> Marks {
    use core::arch::aarch64::*;

    // SAFETY: the array has all eight lanes.
    let bits = unsafe { vld1_u8([1, 2, 4, 8, 16, 32, 64, 128].as_ptr()) };
    // SAFETY: the four contiguous 16-byte loads fit exactly in block.
    let v = unsafe { vld1q_u8_x4(block.as_ptr()) };
    let bytes = [v.0, v.1, v.2, v.3];
    let mask = |lanes: [uint8x16_t; 4]| {
        let [a, b, c, d] = lanes.map(|v| vandq_u8(v, vcombine_u8(bits, bits)));
        let fours = vpaddq_u8(vpaddq_u8(a, b), vpaddq_u8(c, d));
        let packed = vpadd_u8(vget_low_u8(fours), vget_high_u8(fours));
        vget_lane_u64::<0>(vreinterpret_u64_u8(packed)).to_le()
    };
    let eq = |byte| mask(bytes.map(|v| vceqq_u8(v, vdupq_n_u8(byte))));
    Marks {
        lt: eq(b'<'),
        gt: eq(b'>'),
        quote: eq(b'"'),
        not_plain: mask(bytes.map(|v| {
            let is = |byte| vceqq_u8(v, vdupq_n_u8(byte));
            vorrq_u8(is(b'&'), is(b'\r'))
        })),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// One byte after the other: the judge of the vector forms.
    fn scalar(block: &[u8; 64]) -> Marks {
        let mut out = Marks::default();
        for (i, &byte) in block.iter().enumerate() {
            let bit = 1u64 << i;
            match byte {
                b'<' => out.lt |= bit,
                b'>' => out.gt |= bit,
                b'"' => out.quote |= bit,
                b'&' | b'\r' => out.not_plain |= bit,
                _ => {}
            }
        }
        out
    }

    #[test]
    fn only_ampersand_and_carriage_return_interrupt_plain_text() {
        for byte in 0..=u8::MAX {
            let block = [byte; 64];
            let expected = if matches!(byte, b'&' | b'\r') {
                u64::MAX
            } else {
                0
            };
            assert_eq!(scalar(&block).not_plain, expected, "{byte}");
            assert_eq!(marks(&block), scalar(&block), "{byte}");
        }
    }

    #[test]
    fn matches_scalar_at_every_alignment_and_length() {
        let mut seed = 0x9812_34abu32;
        let wanted = b"<>\"&'\r\x80\xff";
        let mut data = [0; 263];
        for start in 0..64 {
            for len in 0..=200 {
                let input = &mut data[start..start + len];
                for byte in input.iter_mut() {
                    seed ^= seed << 13;
                    seed ^= seed >> 17;
                    seed ^= seed << 5;
                    *byte = if seed & 8 == 0 {
                        wanted[seed as usize & 7]
                    } else {
                        (seed >> 8) as u8
                    };
                }
                for offset in (0..=len).step_by(64) {
                    let rest = &input[offset..];
                    let mut block = [0; 64];
                    let n = rest.len().min(64);
                    block[..n].copy_from_slice(&rest[..n]);
                    assert_eq!(first_block(rest), scalar(&block), "{start} {len} {offset}");
                }
            }
        }
    }
}
