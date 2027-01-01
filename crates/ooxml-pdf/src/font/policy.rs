use crate::Embedding;

use super::sfnt::{Face, u16_at};

/// Resolves fsType permissions against the available outline format.
pub(super) fn embedding(face: &Face<'_>) -> Embedding {
    let rights = match face.table(b"OS/2") {
        Some(table) => match fs_type(table) {
            Some(rights) => rights,
            None => return Embedding::Forbidden,
        },
        None => 0,
    };
    if rights & 0x0200 != 0
        || rights & 0x000e == 0x0002
        || face.table(b"CFF2").is_some()
        || (face.cff.is_none() && face.table(b"glyf").is_none())
    {
        Embedding::Forbidden
    } else if rights & 0x0100 != 0 || face.cff.as_ref().is_some_and(|cff| cff.charset.is_none()) {
        Embedding::Full
    } else {
        Embedding::Subset
    }
}

fn fs_type(table: &[u8]) -> Option<u16> {
    let length = match u16_at(table, 0)? {
        0 => 78,
        1 => 86,
        2..=4 => 96,
        5 => 100,
        _ => return None,
    };
    u16_at(table.get(..length)?, 8)
}
