type Result<T> = core::result::Result<T, &'static str>;

type Table<'a> = ([u8; 4], &'a [u8]);

pub(super) fn is_flavor(bytes: &[u8]) -> bool {
    matches!(bytes, b"\0\x01\0\0" | b"true" | b"OTTO")
}

pub(super) fn tables(bytes: &[u8]) -> Result<impl Iterator<Item = Result<Table<'_>>>> {
    let header = bytes.get(..12).ok_or("truncated sfnt header")?;
    if !is_flavor(&header[..4]) {
        return Err("invalid sfnt flavor");
    }
    let count = u16::from_be_bytes([header[4], header[5]]) as usize;
    Ok((0..count).map(move |index| {
        let record = bytes
            .get(12 + index * 16..28 + index * 16)
            .ok_or("truncated sfnt directory")?;
        let offset = u32::from_be_bytes([record[8], record[9], record[10], record[11]]) as usize;
        let length = u32::from_be_bytes([record[12], record[13], record[14], record[15]]) as usize;
        let end = offset
            .checked_add(length)
            .ok_or("invalid sfnt table range")?;
        let data = bytes.get(offset..end).ok_or("truncated sfnt table")?;
        Ok(([record[0], record[1], record[2], record[3]], data))
    }))
}
