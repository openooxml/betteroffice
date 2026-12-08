#[cfg(feature = "raster")]
pub(super) use docx_raster::{
    MAX_DATA_URL_BYTES, MAX_IMAGE_BYTES, MAX_IMAGE_CACHE_BYTES, MAX_IMAGE_PIXELS, MAX_PAGE_GLYPHS,
    MAX_PAGE_IMAGE_BYTES, MAX_PAGE_IMAGE_PIXELS,
};
#[cfg(feature = "raster")]
use docx_raster::{
    MAX_PAGE_PIXELS, MAX_PAGE_SCRATCH_BYTES_PER_PIXEL, MIN_PAGE_SCRATCH_BYTES, PATH_SEGMENT_BYTES,
};

#[cfg(not(feature = "raster"))]
pub(super) const MAX_DATA_URL_BYTES: u64 = 33_554_432;
#[cfg(not(feature = "raster"))]
pub(super) use ooxml_drawingml::media::{MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS};
#[cfg(not(feature = "raster"))]
pub(super) const MAX_IMAGE_CACHE_BYTES: u64 = 268_435_456;
#[cfg(not(feature = "raster"))]
pub(super) const MAX_PAGE_GLYPHS: u64 = 1_000_000;
#[cfg(not(feature = "raster"))]
pub(super) const MAX_PAGE_IMAGE_BYTES: u64 = 2 * MAX_IMAGE_BYTES;
#[cfg(not(feature = "raster"))]
pub(super) const MAX_PAGE_IMAGE_PIXELS: u64 = 2 * MAX_IMAGE_PIXELS;
#[cfg(not(feature = "raster"))]
const MAX_PAGE_PIXELS: u64 = 16_777_216;
#[cfg(not(feature = "raster"))]
const MAX_PAGE_SCRATCH_BYTES_PER_PIXEL: u64 = 32;
#[cfg(not(feature = "raster"))]
const MIN_PAGE_SCRATCH_BYTES: u64 = 33_554_432;
#[cfg(not(feature = "raster"))]
const PATH_SEGMENT_BYTES: u64 = 40;

pub(super) const MAX_WRITER_MEMORY: u64 =
    MAX_PAGE_IMAGE_BYTES + MAX_PAGE_PIXELS * MAX_PAGE_SCRATCH_BYTES_PER_PIXEL;

pub(super) fn page_path_segments(width: f32, height: f32) -> u64 {
    let pixels = (width.ceil() as u64)
        .saturating_mul(height.ceil() as u64)
        .min(MAX_PAGE_PIXELS);
    (pixels * MAX_PAGE_SCRATCH_BYTES_PER_PIXEL).max(MIN_PAGE_SCRATCH_BYTES) / PATH_SEGMENT_BYTES
}
