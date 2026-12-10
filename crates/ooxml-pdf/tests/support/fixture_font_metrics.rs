fn u16_at(data: &[u8], offset: usize) -> u16 {
    u16::from_be_bytes(data[offset..offset + 2].try_into().unwrap())
}

fn u32_at(data: &[u8], offset: usize) -> u32 {
    u32::from_be_bytes(data[offset..offset + 4].try_into().unwrap())
}

fn font_table<'a>(data: &'a [u8], tag: &[u8; 4]) -> &'a [u8] {
    let count = usize::from(u16_at(data, 4));
    let entry = data[12..12 + count * 16]
        .as_chunks::<16>()
        .0
        .iter()
        .find(|entry| &entry[..4] == tag)
        .unwrap();
    let offset = u32_at(entry, 8) as usize;
    let length = u32_at(entry, 12) as usize;
    &data[offset..offset + length]
}

fn units_per_em(data: &[u8]) -> f32 {
    f32::from(u16_at(font_table(data, b"head"), 18))
}

fn horizontal_positions(
    data: &[u8],
    glyph_ids: impl IntoIterator<Item = u16>,
    size: f32,
) -> Vec<(u16, f32, f32)> {
    let metric_count = u16_at(font_table(data, b"hhea"), 34);
    let metrics = font_table(data, b"hmtx");
    let scale = size / units_per_em(data);
    glyph_ids
        .into_iter()
        .scan(0u32, |pen, id| {
            let advance = u16_at(metrics, usize::from(id.min(metric_count - 1)) * 4);
            let x = *pen as f32 * scale;
            *pen += u32::from(advance);
            Some((id, x, f32::from(advance) * scale))
        })
        .collect()
}
