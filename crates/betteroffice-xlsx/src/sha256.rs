//! SHA-256 of inputs that can be a whole file.

use sha2::{Digest, Sha256};

/// A browser swaps a WebAssembly function for its optimised form only when the function is
/// called again, so a whole file hashed in one call is hashed in the slow form to its end.
const PIECE: usize = 64 * 1024;

pub(crate) fn digest(bytes: impl AsRef<[u8]>) -> sha2::digest::Output<Sha256> {
    let mut hasher = Sha256::new();
    update(&mut hasher, bytes.as_ref());
    hasher.finalize()
}

pub(crate) fn update(hasher: &mut Sha256, bytes: &[u8]) {
    if bytes.len() <= PIECE {
        hasher.update(bytes);
        return;
    }
    for piece in bytes.chunks(PIECE) {
        update_piece(hasher, piece);
    }
}

#[inline(never)]
fn update_piece(hasher: &mut Sha256, piece: &[u8]) {
    hasher.update(piece);
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pieces_hash_like_the_whole() {
        for length in [
            0,
            1,
            63,
            64,
            65,
            PIECE - 1,
            PIECE,
            PIECE + 1,
            3 * PIECE + 17,
        ] {
            let bytes: Vec<u8> = (0..length).map(|at| (at % 251) as u8).collect();
            assert_eq!(digest(&bytes), Sha256::digest(&bytes), "{length}");
        }
    }
}
