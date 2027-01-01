use std::collections::{HashMap, hash_map::Entry};
use std::io::{Cursor, Write};

use flate2::Crc;
use image::codecs::jpeg::JpegDecoder;
use image::error::LimitErrorKind;
use image::metadata::Orientation;
use image::{
    ColorType, DynamicImage, GenericImage, ImageDecoder, ImageError, ImageFormat, ImageReader,
    ImageResult, Limits, RgbaImage,
};
use pdf_writer::{Dict, Filter, Name, Pdf, Ref};

use crate::page::{ImageData, ImageId, ImageSource};

use super::document::{Compressed, compress, too_many_objects};
use super::{MemoryBudget, MemoryReservation, PdfError};

const MAX_IMAGE_PIXELS: u64 = 32 * 1024 * 1024;
const MAX_IMAGE_DECODED_BYTES: u64 = 256 * 1024 * 1024;
const MAX_IMAGE_DIMENSION: u32 = 65_535;
const PNG_SIGNATURE: &[u8] = b"\x89PNG\r\n\x1a\n";

#[derive(Clone, Copy)]
pub(super) struct ImageRef {
    pub(super) object: i32,
    orientation: Orientation,
}

impl ImageRef {
    pub(super) fn transform(self) -> Option<[i8; 6]> {
        Some(match self.orientation {
            Orientation::NoTransforms => return None,
            Orientation::FlipHorizontal => [-1, 0, 0, 1, 1, 0],
            Orientation::Rotate180 => [-1, 0, 0, -1, 1, 1],
            Orientation::FlipVertical => [1, 0, 0, -1, 0, 1],
            Orientation::Rotate90FlipH => [0, -1, -1, 0, 1, 1],
            Orientation::Rotate90 => [0, -1, 1, 0, 0, 1],
            Orientation::Rotate270FlipH => [0, 1, 1, 0, 0, 0],
            Orientation::Rotate270 => [0, 1, -1, 0, 1, 0],
        })
    }
}

#[derive(PartialEq, Eq, Hash)]
enum SourceKey<'a> {
    Encoded(&'a [u8]),
    Rgba(u32, u32, &'a [u8]),
}

pub(super) struct ImageSet<'a> {
    sources: &'a [ImageData],
    by_id: HashMap<ImageId, Option<ImageRef>>,
    by_content: HashMap<SourceKey<'a>, Option<ImageRef>>,
}

impl<'a> ImageSet<'a> {
    pub(super) fn new(sources: &'a [ImageData]) -> Self {
        Self {
            sources,
            by_id: HashMap::new(),
            by_content: HashMap::new(),
        }
    }

    pub(super) fn get(
        &mut self,
        id: ImageId,
        embed: impl FnOnce(&ImageSource) -> Result<Option<ImageRef>, PdfError>,
    ) -> Result<Option<ImageRef>, PdfError> {
        if let Some(&image) = self.by_id.get(&id) {
            return Ok(image);
        }
        let source = &self.sources[id.0 as usize].source;
        let key = match source {
            ImageSource::Encoded(bytes) => SourceKey::Encoded(bytes),
            ImageSource::Rgba8 {
                width,
                height,
                pixels,
            } => SourceKey::Rgba(*width, *height, pixels),
        };
        let image = match self.by_content.entry(key) {
            Entry::Occupied(entry) => *entry.get(),
            Entry::Vacant(entry) => *entry.insert(embed(source)?),
        };
        self.by_id.insert(id, image);
        Ok(image)
    }
}

type Dimensions = (u32, u32);

fn rgba_size((width, height): Dimensions) -> Option<u64> {
    if width == 0 || height == 0 || width > MAX_IMAGE_DIMENSION || height > MAX_IMAGE_DIMENSION {
        return None;
    }
    let pixels = u64::from(width).checked_mul(u64::from(height))?;
    let bytes = pixels.checked_mul(4)?;
    (pixels <= MAX_IMAGE_PIXELS && bytes <= MAX_IMAGE_DECODED_BYTES).then_some(bytes)
}

pub(super) fn embed(
    source: &ImageSource,
    pdf: &mut Pdf,
    next: &mut i32,
    budget: &MemoryBudget,
) -> Result<Option<ImageRef>, PdfError> {
    let mut writer = ImageWriter {
        start: pdf.as_bytes().len(),
        pdf,
        next,
        budget,
    };
    let raster = match source {
        ImageSource::Encoded(bytes) => {
            if bytes.starts_with(b"\xff\xd8") {
                let mut icc = IccChunks {
                    chunks: [None; 255],
                    total: 0,
                    invalid: false,
                };
                if let Some(jpeg) = jpeg(bytes, &mut icc) {
                    if !validate_jpeg(&jpeg, budget)? {
                        return Ok(None);
                    }
                    return writer.jpeg(jpeg, &icc).map(Some);
                }
            }
            match decode(bytes, budget) {
                Err(PdfError::MemoryBudgetExceeded { .. }) if png_lacks_end(bytes) => None,
                raster => raster?,
            }
        }
        ImageSource::Rgba8 {
            width,
            height,
            pixels,
        } => {
            let dimensions = (*width, *height);
            if rgba_size(dimensions).and_then(|bytes| usize::try_from(bytes).ok())
                != Some(pixels.len())
            {
                return Ok(None);
            }
            Some(raster(
                dimensions,
                pixels,
                Orientation::NoTransforms,
                budget,
            )?)
        }
    };
    raster.map(|raster| writer.raster(raster)).transpose()
}

struct ImageWriter<'a> {
    start: usize,
    pdf: &'a mut Pdf,
    next: &'a mut i32,
    budget: &'a MemoryBudget,
}

impl ImageWriter<'_> {
    fn allocate(&mut self) -> Result<i32, PdfError> {
        let object = *self.next;
        *self.next = object.checked_add(1).ok_or_else(too_many_objects)?;
        Ok(object)
    }

    fn check_copy(&self, len: usize) -> Result<(), PdfError> {
        let written = self.pdf.as_bytes().len() - self.start;
        self.budget.check(written as u64 + len as u64)?;
        Ok(())
    }

    fn pixels(
        &mut self,
        dimensions: Dimensions,
        bytes: &[u8],
        filter: Filter,
        attributes: impl FnOnce(&mut Dict<'_>),
    ) -> Result<i32, PdfError> {
        self.check_copy(bytes.len())?;
        let object = self.allocate()?;
        let mut stream = self.pdf.stream(Ref::new(object), bytes);
        stream.filter(filter);
        stream.pair(Name(b"Type"), Name(b"XObject"));
        stream.pair(Name(b"Subtype"), Name(b"Image"));
        stream.pair(Name(b"Width"), dimensions.0 as i32);
        stream.pair(Name(b"Height"), dimensions.1 as i32);
        stream.pair(Name(b"BitsPerComponent"), 8);
        stream.pair(Name(b"Interpolate"), true);
        attributes(&mut stream);
        Ok(object)
    }

    fn jpeg(&mut self, jpeg: JpegImage<'_>, icc: &IccChunks<'_>) -> Result<ImageRef, PdfError> {
        let alternate = match jpeg.components {
            1 => Name(b"DeviceGray"),
            3 => Name(b"DeviceRGB"),
            _ => Name(b"DeviceCMYK"),
        };
        let profile = icc
            .profile(jpeg.components)
            .map(|chunks| self.icc(chunks, jpeg.components, alternate))
            .transpose()?;
        let object = self.pixels(jpeg.dimensions, jpeg.bytes, Filter::DctDecode, |stream| {
            if let Some(profile) = profile {
                let mut space = stream.insert(Name(b"ColorSpace")).array();
                space.item(Name(b"ICCBased")).item(Ref::new(profile));
            } else {
                stream.pair(Name(b"ColorSpace"), alternate);
            }
            if jpeg.raw_rgb {
                stream
                    .insert(Name(b"DecodeParms"))
                    .dict()
                    .pair(Name(b"ColorTransform"), 0);
            }
            if jpeg.inverted {
                let mut decode = stream.insert(Name(b"Decode")).array();
                for sample in [1, 0, 1, 0, 1, 0, 1, 0] {
                    decode.item(sample);
                }
            }
        })?;
        Ok(ImageRef {
            object,
            orientation: jpeg.orientation,
        })
    }

    fn icc(
        &mut self,
        (chunks, length): (&[Option<&[u8]>], usize),
        components: u8,
        alternate: Name<'_>,
    ) -> Result<i32, PdfError> {
        let _scratch = self.budget.reserve(length as u64)?;
        let mut profile = Vec::with_capacity(length);
        for chunk in chunks.iter().flatten() {
            profile.extend_from_slice(chunk);
        }
        self.check_copy(length)?;
        let object = self.allocate()?;
        let mut stream = self.pdf.stream(Ref::new(object), &profile);
        stream.pair(Name(b"N"), i32::from(components));
        stream.pair(Name(b"Alternate"), alternate);
        Ok(object)
    }

    fn raster(&mut self, raster: Raster<'_>) -> Result<ImageRef, PdfError> {
        let mask = raster
            .alpha
            .map(|alpha| {
                self.pixels(
                    raster.dimensions,
                    &alpha.bytes,
                    Filter::FlateDecode,
                    |stream| {
                        stream.pair(Name(b"ColorSpace"), Name(b"DeviceGray"));
                    },
                )
            })
            .transpose()?;
        let object = self.pixels(
            raster.dimensions,
            &raster.rgb.bytes,
            Filter::FlateDecode,
            |stream| {
                stream.pair(Name(b"ColorSpace"), Name(b"DeviceRGB"));
                if let Some(mask) = mask {
                    stream.pair(Name(b"SMask"), Ref::new(mask));
                }
            },
        )?;
        Ok(ImageRef {
            object,
            orientation: raster.orientation,
        })
    }
}

struct Raster<'a> {
    dimensions: Dimensions,
    orientation: Orientation,
    rgb: Compressed<'a>,
    alpha: Option<Compressed<'a>>,
}

fn raster<'a>(
    dimensions: Dimensions,
    pixels: &[u8],
    orientation: Orientation,
    budget: &'a MemoryBudget,
) -> Result<Raster<'a>, PdfError> {
    let rgb = compress_channels(pixels, [0, 1, 2], budget)?;
    let alpha = pixels
        .as_chunks::<4>()
        .0
        .iter()
        .any(|pixel| pixel[3] < 255)
        .then(|| compress_channels(pixels, [3], budget))
        .transpose()?;
    Ok(Raster {
        dimensions,
        orientation,
        rgb,
        alpha,
    })
}

fn compress_channels<'a, const N: usize>(
    pixels: &[u8],
    channels: [usize; N],
    budget: &'a MemoryBudget,
) -> Result<Compressed<'a>, PdfError> {
    compress(budget, |encoder| {
        let mut samples = [0; 3072];
        for block in pixels.chunks(4096) {
            let len = block.len() / 4 * N;
            for (pixel, output) in block
                .as_chunks::<4>()
                .0
                .iter()
                .zip(samples[..len].as_chunks_mut::<N>().0)
            {
                for (value, channel) in output.iter_mut().zip(channels) {
                    *value = pixel[channel];
                }
            }
            encoder.write_all(&samples[..len])?;
        }
        Ok(())
    })
}

fn limits(available: u64) -> Limits {
    let mut limits = Limits::default();
    limits.max_image_width = Some(MAX_IMAGE_DIMENSION);
    limits.max_image_height = Some(MAX_IMAGE_DIMENSION);
    limits.max_alloc = Some(available);
    limits
}

fn decoded<T>(
    result: ImageResult<T>,
    global_limit: bool,
    budget: &MemoryBudget,
) -> Result<Option<T>, PdfError> {
    match result {
        Ok(value) => Ok(Some(value)),
        Err(ImageError::Limits(error))
            if global_limit && error.kind() == LimitErrorKind::InsufficientMemory =>
        {
            Err(budget.exceeded())
        }
        Err(_) => Ok(None),
    }
}

fn decode<'a>(bytes: &[u8], budget: &'a MemoryBudget) -> Result<Option<Raster<'a>>, PdfError> {
    let mut closed_png = Vec::new();
    let mut unclosed_png = false;
    let Ok(mut reader) = ImageReader::new(Cursor::new(bytes)).with_guessed_format() else {
        return Ok(None);
    };
    let Some(
        format @ (ImageFormat::Bmp
        | ImageFormat::Gif
        | ImageFormat::Jpeg
        | ImageFormat::Png
        | ImageFormat::Tiff
        | ImageFormat::WebP),
    ) = reader.format()
    else {
        return Ok(None);
    };
    if format == ImageFormat::Png {
        let Some(header) = png_header(bytes) else {
            return Ok(None);
        };
        let [a, b, c, d, e, f, g, h, ..] = *header;
        let dimensions = (
            u32::from_be_bytes([a, b, c, d]),
            u32::from_be_bytes([e, f, g, h]),
        );
        let Some(rgba_bytes) = rgba_size(dimensions) else {
            return Ok(None);
        };
        if let Some(chunks) = after_png_thumbnail(bytes) {
            return decode_apng(bytes, chunks, dimensions, rgba_bytes, budget);
        }
        if png_decode_size(bytes, header, rgba_bytes)
            .is_none_or(|size| size > MAX_IMAGE_DECODED_BYTES)
        {
            return Ok(None);
        }
        unclosed_png = png_lacks_end(bytes);
        // The closed copy, the pixels and the channels all need room before the picture is read.
        let room = bytes.len() as u64 + 4 * rgba_bytes;
        if unclosed_png && budget.check(room).is_err() {
            return Ok(None);
        }
    }
    let input_copy = match format {
        ImageFormat::Jpeg => {
            if jpeg_dimensions(bytes).and_then(rgba_size).is_none() {
                return Ok(None);
            }
            bytes.len() as u64
        }
        ImageFormat::Png if unclosed_png => bytes.len() as u64 + 12,
        _ => 0,
    };
    let Some(image_limit) = MAX_IMAGE_DECODED_BYTES.checked_sub(input_copy) else {
        return Ok(None);
    };
    let input = budget.reserve(input_copy)?;
    if unclosed_png {
        closed_png.reserve_exact(input_copy as usize);
        closed_png.extend_from_slice(bytes);
        append_png_chunk(&mut closed_png, b"IEND", &[]);
        reader = ImageReader::with_format(Cursor::new(closed_png.as_slice()), format);
    }
    let Some(image) = read_rgba(reader, format, image_limit, budget)? else {
        return Ok(None);
    };
    drop(closed_png);
    drop(input);
    raster(
        image.pixels.dimensions(),
        image.pixels.as_raw(),
        image.orientation,
        budget,
    )
    .map(Some)
}

struct DecodedImage<'a> {
    pixels: RgbaImage,
    orientation: Orientation,
    memory: MemoryReservation<'a>,
}

fn read_rgba<'a>(
    mut reader: ImageReader<Cursor<&[u8]>>,
    format: ImageFormat,
    image_limit: u64,
    budget: &'a MemoryBudget,
) -> Result<Option<DecodedImage<'a>>, PdfError> {
    let available = image_limit.min(budget.remaining());
    if format == ImageFormat::Png {
        reader.limits(limits(available));
    } else {
        reader.no_limits();
    }
    let Some(mut decoder) = decoded(
        reader.into_decoder(),
        format == ImageFormat::Png && available < image_limit,
        budget,
    )?
    else {
        return Ok(None);
    };
    let Some(rgba_bytes) = rgba_size(decoder.dimensions()) else {
        return Ok(None);
    };
    let native_bytes = decoder.total_bytes();
    let conversion_bytes = if decoder.color_type() == ColorType::Rgba8 {
        0
    } else {
        rgba_bytes
    };
    if native_bytes.saturating_add(conversion_bytes) > image_limit {
        return Ok(None);
    }
    let conversion = budget.reserve(conversion_bytes)?;
    let native = budget.reserve(native_bytes)?;
    if decoded(
        decoder.set_limits(limits(available)),
        available < image_limit,
        budget,
    )?
    .is_none()
    {
        return Ok(None);
    }
    let orientation = if matches!(
        format,
        ImageFormat::Jpeg | ImageFormat::Png | ImageFormat::Tiff
    ) {
        decoder.orientation().unwrap_or(Orientation::NoTransforms)
    } else {
        Orientation::NoTransforms
    };
    let Some(image) = decoded(
        DynamicImage::from_decoder(decoder),
        available < image_limit,
        budget,
    )?
    else {
        return Ok(None);
    };
    let pixels = image.into_rgba8();
    let memory = if conversion_bytes == 0 {
        native
    } else {
        conversion
    };
    Ok(Some(DecodedImage {
        pixels,
        orientation,
        memory,
    }))
}

fn png_header(bytes: &[u8]) -> Option<&[u8; 13]> {
    bytes
        .strip_prefix(PNG_SIGNATURE)?
        .strip_prefix(b"\0\0\0\rIHDR")?
        .first_chunk()
}

fn png_decode_size(bytes: &[u8], header: &[u8; 13], rgba_bytes: u64) -> Option<u64> {
    let depth = header[8];
    let mut channels = match (header[9], depth) {
        (0, 1 | 2 | 4 | 8 | 16) => 1,
        (2, 8 | 16) | (3, 1 | 2 | 4 | 8) => 3,
        (4, 8 | 16) => 2,
        (6, 8 | 16) => 4,
        _ => return None,
    };
    if matches!(header[9], 0 | 2 | 3)
        && PngChunks(bytes.strip_prefix(PNG_SIGNATURE)?)
            .take_while(|chunk| chunk.kind != b"IDAT")
            .any(|chunk| chunk.kind == b"tRNS")
    {
        channels += 1;
    }
    let sample_bytes = u64::from(depth.max(8) / 8);
    if channels == 4 && sample_bytes == 1 {
        Some(rgba_bytes)
    } else {
        Some(rgba_bytes + rgba_bytes / 4 * channels * sample_bytes)
    }
}

#[derive(Clone)]
struct PngChunks<'a>(&'a [u8]);

struct PngChunk<'a> {
    kind: &'a [u8; 4],
    data: &'a [u8],
    checksum: u32,
}

impl<'a> Iterator for PngChunks<'a> {
    type Item = PngChunk<'a>;

    fn next(&mut self) -> Option<Self::Item> {
        let (header, bytes) = self.0.split_at_checked(8)?;
        let length = u32::from_be_bytes(*header.first_chunk()?) as usize;
        let kind = header.last_chunk()?;
        let (data, trailer) = bytes.split_at_checked(length)?;
        let checksum = u32::from_be_bytes(*trailer.first_chunk()?);
        self.0 = &trailer[4..];
        Some(PngChunk {
            kind,
            data,
            checksum,
        })
    }
}

/// Whether the file holds picture data and stops after a whole chunk without the closing one.
/// Browsers draw such a picture.
fn png_lacks_end(bytes: &[u8]) -> bool {
    let Some(rest) = bytes.strip_prefix(PNG_SIGNATURE) else {
        return false;
    };
    let mut chunks = PngChunks(rest);
    let mut data = false;
    let closed = chunks.any(|chunk| {
        data |= chunk.kind == b"IDAT";
        chunk.kind == b"IEND"
    });
    data && !closed && chunks.0.is_empty()
}

fn png_crc(kind: &[u8; 4], data: &[u8]) -> u32 {
    let mut crc = Crc::new();
    crc.update(kind);
    crc.update(data);
    crc.sum()
}

fn append_png_chunk(bytes: &mut Vec<u8>, kind: &[u8; 4], data: &[u8]) {
    bytes.extend((data.len() as u32).to_be_bytes());
    bytes.extend(kind);
    bytes.extend(data);
    bytes.extend(png_crc(kind, data).to_be_bytes());
}

fn after_png_thumbnail(bytes: &[u8]) -> Option<PngChunks<'_>> {
    let mut animated = false;
    let mut chunks = PngChunks(bytes.strip_prefix(PNG_SIGNATURE)?);
    for chunk in chunks.by_ref() {
        match chunk.kind {
            b"acTL" => animated = true,
            b"fcTL" => return None,
            b"IDAT" => break,
            _ => {}
        }
    }
    animated.then_some(chunks)
}

fn decode_apng<'a>(
    bytes: &[u8],
    mut chunks: PngChunks<'_>,
    dimensions: Dimensions,
    rgba_bytes: u64,
    budget: &'a MemoryBudget,
) -> Result<Option<Raster<'a>>, PdfError> {
    let Some(control) = chunks.find(|chunk| matches!(chunk.kind, b"fcTL" | b"IEND")) else {
        return Ok(None);
    };
    if control.kind != b"fcTL"
        || control.data.len() != 26
        || !control.data.starts_with(&[0; 4])
        || png_crc(control.kind, control.data) != control.checksum
    {
        return Ok(None);
    }
    let Some(words) = control.data[4..20].as_chunks::<4>().0.first_chunk::<4>() else {
        return Ok(None);
    };
    let [width, height, x, y] = (*words).map(u32::from_be_bytes);
    if u64::from(x) + u64::from(width) > u64::from(dimensions.0)
        || u64::from(y) + u64::from(height) > u64::from(dimensions.1)
    {
        return Ok(None);
    }
    let Some(frame_bytes) = rgba_size((width, height)) else {
        return Ok(None);
    };
    let partial = (width, height) != dimensions;
    let canvas_scratch = if partial { rgba_bytes } else { 0 };
    let properties = PngChunks(&bytes[PNG_SIGNATURE.len()..])
        .take_while(|chunk| chunk.kind != b"IDAT")
        .filter(|chunk| match chunk.kind {
            b"PLTE" | b"tRNS" => true,
            b"eXIf" => png_crc(chunk.kind, chunk.data) == chunk.checksum,
            _ => false,
        });
    let data = chunks
        .take_while(|chunk| !matches!(chunk.kind, b"fcTL" | b"IEND"))
        .filter(|chunk| chunk.kind == b"fdAT");
    let Some(mut header) = png_header(bytes).copied() else {
        return Ok(None);
    };
    let header_len = (PNG_SIGNATURE.len() + header.len() + 2 * 12) as u64;
    let Some(length) = data
        .clone()
        .enumerate()
        .try_fold(header_len, |length, (index, chunk)| {
            let length = length.checked_add(chunk.data.len() as u64 + 8)?;
            let sequence = u32::try_from(index).ok()?.checked_add(1)?;
            if length > MAX_IMAGE_DECODED_BYTES
                || !chunk.data.starts_with(&sequence.to_be_bytes())
                || png_crc(chunk.kind, chunk.data) != chunk.checksum
            {
                return None;
            }
            Some(length)
        })
    else {
        return Ok(None);
    };
    let Some(length) = properties.clone().try_fold(length, |length, chunk| {
        length.checked_add(chunk.data.len() as u64 + 12)
    }) else {
        return Ok(None);
    };
    let Some(image_limit) = MAX_IMAGE_DECODED_BYTES
        .checked_sub(canvas_scratch)
        .and_then(|limit| limit.checked_sub(length))
    else {
        return Ok(None);
    };
    if png_decode_size(bytes, &header, frame_bytes).is_none_or(|size| size > image_limit) {
        return Ok(None);
    }
    let canvas_memory = budget.reserve(canvas_scratch)?;
    let png_memory = budget.reserve(length)?;
    let mut frame_png = Vec::with_capacity(length as usize);
    frame_png.extend_from_slice(PNG_SIGNATURE);
    header[..4].copy_from_slice(&width.to_be_bytes());
    header[4..8].copy_from_slice(&height.to_be_bytes());
    append_png_chunk(&mut frame_png, b"IHDR", &header);
    for chunk in properties {
        append_png_chunk(&mut frame_png, chunk.kind, chunk.data);
    }
    for chunk in data {
        append_png_chunk(&mut frame_png, b"IDAT", &chunk.data[4..]);
    }
    append_png_chunk(&mut frame_png, b"IEND", &[]);
    let reader = ImageReader::with_format(Cursor::new(frame_png.as_slice()), ImageFormat::Png);
    let Some(DecodedImage {
        mut pixels,
        orientation,
        memory,
    }) = read_rgba(reader, ImageFormat::Png, image_limit, budget)?
    else {
        return Ok(None);
    };
    drop(frame_png);
    drop(png_memory);
    let _memory = if partial {
        let mut canvas = RgbaImage::new(dimensions.0, dimensions.1);
        if canvas.copy_from(&pixels, x, y).is_err() {
            return Ok(None);
        }
        pixels = canvas;
        drop(memory);
        canvas_memory
    } else {
        memory
    };
    raster(dimensions, pixels.as_raw(), orientation, budget).map(Some)
}

struct JpegImage<'a> {
    bytes: &'a [u8],
    dimensions: Dimensions,
    components: u8,
    inverted: bool,
    raw_rgb: bool,
    orientation: Orientation,
}

fn validate_jpeg(jpeg: &JpegImage<'_>, budget: &MemoryBudget) -> Result<bool, PdfError> {
    let input_bytes = jpeg.bytes.len() as u64;
    let Some(image_limit) = MAX_IMAGE_DECODED_BYTES.checked_sub(input_bytes) else {
        return Ok(false);
    };
    let (width, height) = jpeg.dimensions;
    let channels = if jpeg.components == 1 { 1 } else { 3 };
    if u64::from(width) * u64::from(height) * channels > image_limit {
        return Ok(false);
    }
    let _input = budget.reserve(input_bytes)?;
    let Ok(mut decoder) = JpegDecoder::new(Cursor::new(jpeg.bytes)) else {
        return Ok(false);
    };
    let native_bytes = decoder.total_bytes();
    if native_bytes > image_limit {
        return Ok(false);
    }
    let available = image_limit.min(budget.remaining());
    let _native = budget.reserve(native_bytes)?;
    let global_limit = available < image_limit;
    if decoded(decoder.set_limits(limits(available)), global_limit, budget)?.is_none() {
        return Ok(false);
    }
    let mut pixels = vec![0; native_bytes as usize];
    Ok(decoded(decoder.read_image(&mut pixels), global_limit, budget)?.is_some())
}

struct IccChunks<'a> {
    chunks: [Option<&'a [u8]>; 255],
    total: u8,
    invalid: bool,
}

impl<'a> IccChunks<'a> {
    fn push(&mut self, payload: &'a [u8]) {
        if let [sequence, total, chunk @ ..] = payload
            && (1..=*total).contains(sequence)
            && (self.total == 0 || self.total == *total)
            && !chunk.is_empty()
        {
            self.total = *total;
            self.invalid |= self.chunks[usize::from(*sequence - 1)]
                .replace(chunk)
                .is_some();
        } else {
            self.invalid = true;
        }
    }

    fn profile(&self, components: u8) -> Option<(&[Option<&'a [u8]>], usize)> {
        let chunks = &self.chunks[..usize::from(self.total)];
        if self.invalid || !chunks.iter().all(Option::is_some) {
            return None;
        }
        let length: usize = chunks.iter().flatten().map(|chunk| chunk.len()).sum();
        if length < 128 {
            return None;
        }
        let space = match components {
            1 => b"GRAY",
            3 => b"RGB ",
            4 => b"CMYK",
            _ => return None,
        };
        let mut header = [0; 40];
        for (byte, value) in header
            .iter_mut()
            .zip(chunks.iter().flatten().flat_map(|chunk| chunk.iter()))
        {
            *byte = *value;
        }
        let size = u32::from_be_bytes(*header.first_chunk()?);
        (size as usize == length && &header[16..20] == space && &header[36..40] == b"acsp")
            .then_some((chunks, length))
    }
}

struct JpegFrame {
    dimensions: Dimensions,
    ids: [u8; 4],
    components: u8,
}

impl JpegFrame {
    fn parse(segment: &[u8]) -> Option<Self> {
        let [bits, _, _, _, _, components] = *segment.first_chunk()?;
        let dimensions = jpeg_frame_dimensions(segment)?;
        rgba_size(dimensions)?;
        if bits != 8 || !matches!(components, 1 | 3 | 4) {
            return None;
        }
        let (channels, rest) = segment[6..].as_chunks::<3>();
        if channels.len() != usize::from(components) || !rest.is_empty() {
            return None;
        }
        let mut ids = [0; 4];
        let mut blocks = 0;
        for (index, &[id, sampling, _]) in channels.iter().enumerate() {
            let (horizontal, vertical) = (sampling >> 4, sampling & 0x0f);
            if ids[..index].contains(&id)
                || !(1..=4).contains(&horizontal)
                || !(1..=4).contains(&vertical)
            {
                return None;
            }
            blocks += horizontal * vertical;
            ids[index] = id;
        }
        if blocks > 10 {
            return None;
        }
        Some(Self {
            dimensions,
            ids,
            components,
        })
    }

    fn scan_components(&self, segment: &[u8]) -> Option<u8> {
        let (&count, scan) = segment.split_first()?;
        if count == 0 || count > self.components || scan.len() != 3 + 2 * usize::from(count) {
            return None;
        }
        let ids = &self.ids[..usize::from(self.components)];
        let mut scanned = 0;
        for &[id, _] in scan[..2 * usize::from(count)].as_chunks::<2>().0 {
            let bit = 1 << ids.iter().position(|&component| component == id)?;
            if scanned & bit != 0 {
                return None;
            }
            scanned |= bit;
        }
        Some(scanned)
    }
}

fn jpeg_segment<'a>(rest: &mut &'a [u8]) -> Option<&'a [u8]> {
    let length = usize::from(u16::from_be_bytes(*rest.first_chunk()?));
    let segment = rest.get(2..length)?;
    *rest = rest.get(length..)?;
    Some(segment)
}

fn jpeg_frame_dimensions(segment: &[u8]) -> Option<Dimensions> {
    let [_, hh, hl, wh, wl] = *segment.first_chunk()?;
    Some((
        u32::from(u16::from_be_bytes([wh, wl])),
        u32::from(u16::from_be_bytes([hh, hl])),
    ))
}

fn jpeg_dimensions(bytes: &[u8]) -> Option<Dimensions> {
    let mut rest = bytes.strip_prefix(b"\xff\xd8")?;
    loop {
        let marker = jpeg_marker(&mut rest, false)?;
        match marker {
            0x01 => continue,
            0xd0..=0xda => return None,
            0xc0..=0xc3 | 0xc5..=0xc7 | 0xc9..=0xcb | 0xcd..=0xcf => {
                return jpeg_frame_dimensions(jpeg_segment(&mut rest)?);
            }
            _ => {
                jpeg_segment(&mut rest)?;
            }
        }
    }
}

fn jpeg<'a>(bytes: &'a [u8], icc: &mut IccChunks<'a>) -> Option<JpegImage<'a>> {
    let bytes = &bytes[..bytes.len().min(i32::MAX as usize)];
    let mut rest = bytes.strip_prefix(b"\xff\xd8")?;
    let mut frame: Option<JpegFrame> = None;
    let mut in_scan = false;
    let mut scanned = 0;
    let mut quantization = false;
    let mut huffman = false;
    let mut orientation = None;
    let mut adobe = None;
    loop {
        let marker = jpeg_marker(&mut rest, in_scan)?;
        in_scan = false;
        match marker {
            0xd9 => {
                let JpegFrame {
                    dimensions,
                    ids,
                    components,
                } = frame?;
                if scanned != (1 << components) - 1 {
                    return None;
                }
                let raw_rgb = match (components, adobe) {
                    (3, None) => ids[..3] == *b"RGB",
                    (3, Some(0)) => true,
                    (1, Some(0)) | (3, Some(1)) | (4, Some(0 | 2)) | (_, None) => false,
                    _ => return None,
                };
                let end = bytes.len() - rest.len();
                return Some(JpegImage {
                    bytes: &bytes[..end],
                    dimensions,
                    components,
                    inverted: components == 4 && adobe.is_some(),
                    raw_rgb,
                    orientation: orientation.unwrap_or(Orientation::NoTransforms),
                });
            }
            0xc0..=0xc2 | 0xc4 | 0xda | 0xdb | 0xdd | 0xe0..=0xef | 0xfe => {}
            _ => return None,
        }
        let segment = jpeg_segment(&mut rest)?;
        match marker {
            0xc0..=0xc2 => {
                if frame.is_some() {
                    return None;
                }
                frame = Some(JpegFrame::parse(segment)?);
            }
            0xc4 => huffman |= !segment.is_empty(),
            0xdb => quantization |= !segment.is_empty(),
            0xda => {
                if !quantization || !huffman {
                    return None;
                }
                scanned |= frame.as_ref()?.scan_components(segment)?;
                in_scan = true;
            }
            0xe1 if orientation.is_none() => {
                orientation = segment
                    .strip_prefix(b"Exif\0\0")
                    .and_then(Orientation::from_exif_chunk);
            }
            0xe2 => {
                if let Some(payload) = segment.strip_prefix(b"ICC_PROFILE\0") {
                    icc.push(payload);
                }
            }
            0xee if segment.starts_with(b"Adobe") => {
                let transform = *segment.get(11)?;
                if adobe.is_some_and(|previous| previous != transform) {
                    return None;
                }
                adobe = Some(transform);
            }
            _ => {}
        }
    }
}

fn jpeg_marker(rest: &mut &[u8], in_scan: bool) -> Option<u8> {
    let mut scan_data = false;
    loop {
        if in_scan {
            let skipped = rest.iter().position(|&byte| byte == 0xff)?;
            scan_data |= skipped > 0;
            *rest = &rest[skipped..];
        }
        let after_prefix = rest.strip_prefix(&[0xff])?;
        let marker_index = after_prefix.iter().position(|&byte| byte != 0xff)?;
        let (&marker, bytes) = after_prefix[marker_index..].split_first()?;
        *rest = bytes;
        match marker {
            0 if in_scan => scan_data = true,
            0xd0..=0xd7 if in_scan => {}
            _ => return (!in_scan || scan_data).then_some(marker),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn image_caps() {
        assert_eq!(MAX_IMAGE_PIXELS, 33_554_432);
        assert_eq!(MAX_IMAGE_DECODED_BYTES, 268_435_456);
    }

    #[test]
    fn jpeg_scan_marker_skips_stuffing_and_restarts() {
        let mut bytes = &b"\xff\x00\xd9\xff\xd0\x80\xff\xd7\xff\xff\xd9trailing"[..];
        assert_eq!(jpeg_marker(&mut bytes, true), Some(0xd9));
        assert_eq!(bytes, b"trailing");
        let mut restart_only = &b"\xff\xd0\xff\xd7\xff\xd9"[..];
        assert_eq!(jpeg_marker(&mut restart_only, true), None);
    }
}
