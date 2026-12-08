//! Digest adapted from openooxml/betteroffice#2522.

/// Deterministic 128-bit identifier derived from emitted content.
pub(crate) struct DocumentId {
    low: u64,
    high: u64,
}

impl DocumentId {
    const FNV_OFFSET: u64 = 0xcbf2_9ce4_8422_2325;
    const FNV_PRIME: u64 = 0x0000_0100_0000_01b3;

    /// Starts both digest lanes from fixed seeds.
    pub(crate) fn new() -> Self {
        Self {
            low: Self::FNV_OFFSET,
            high: Self::FNV_OFFSET.rotate_left(32) ^ 0xa5a5_5a5a_1234_5678,
        }
    }

    /// Hashes a length-prefixed chunk.
    pub(crate) fn update(&mut self, bytes: &[u8]) {
        self.mix(b'\x1e');
        for byte in (bytes.len() as u64).to_le_bytes() {
            self.mix(byte);
        }
        for &byte in bytes {
            self.mix(byte);
        }
    }

    fn mix(&mut self, byte: u8) {
        let byte = u64::from(byte);
        self.low = (self.low ^ byte).wrapping_mul(Self::FNV_PRIME);
        self.high = (self.high ^ byte)
            .wrapping_mul(Self::FNV_PRIME)
            .rotate_left(13);
    }

    /// Returns both lanes in a fixed byte order.
    pub(crate) fn finish(self) -> [u8; 16] {
        let mut id = [0; 16];
        id[..8].copy_from_slice(&self.low.to_be_bytes());
        id[8..].copy_from_slice(&self.high.to_be_bytes());
        id
    }
}
