pub(super) const MAX_DATA_URL_BYTES: u64 = 33_554_432;
pub(super) use ooxml_drawingml::media::{MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS};
pub(super) const MAX_IMAGE_CACHE_BYTES: u64 = 268_435_456;
pub(super) const MAX_PAGE_GLYPHS: u64 = 1_000_000;
pub(super) const MAX_PAGE_IMAGE_BYTES: u64 = 2 * MAX_IMAGE_BYTES;
pub(super) const MAX_PAGE_IMAGE_PIXELS: u64 = 2 * MAX_IMAGE_PIXELS;
pub(super) const MAX_PAGE_SVG_WORK: u64 = 7 * MAX_IMAGE_PIXELS;
pub(super) const MAX_PAGE_PIXELS: u64 = 16_777_216;
pub(super) const MAX_PAGE_SCRATCH_BYTES_PER_PIXEL: u64 = 32;
pub(super) const MIN_PAGE_SCRATCH_BYTES: u64 = 33_554_432;
pub(super) const PATH_SEGMENT_BYTES: u64 = 40;

pub(super) const MAX_WRITER_MEMORY: u64 =
    MAX_PAGE_IMAGE_BYTES + MAX_PAGE_PIXELS * MAX_PAGE_SCRATCH_BYTES_PER_PIXEL;

pub(super) fn page_path_segments(width: f32, height: f32) -> u64 {
    let pixels = (width.ceil() as u64)
        .saturating_mul(height.ceil() as u64)
        .min(MAX_PAGE_PIXELS);
    (pixels * MAX_PAGE_SCRATCH_BYTES_PER_PIXEL).max(MIN_PAGE_SCRATCH_BYTES) / PATH_SEGMENT_BYTES
}
