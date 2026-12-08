use std::io::{Cursor, Read, Write};

use flate2::{Compression, read::ZlibDecoder, write::ZlibEncoder};
use image::codecs::{
    bmp::BmpEncoder, gif::GifEncoder, jpeg::JpegEncoder, tiff::TiffEncoder, webp::WebPEncoder,
};
use image::{ExtendedColorType, Frame, ImageEncoder, RgbaImage};
use ooxml_pdf::{
    Document, ImageData, ImageId, ImageSource, Op, Page, PdfError, PdfOutput, Rect, Warning,
    WarningKind, WriteOptions, write,
};

const RECT: Rect = Rect {
    x: 7.0,
    y: 11.0,
    width: 40.0,
    height: 20.0,
};

fn image_op(id: u32, opacity: f32) -> Op {
    Op::Image {
        image: ImageId(id),
        rect: RECT,
        opacity,
        alt: None,
    }
}

fn document(source: ImageSource) -> Document {
    Document {
        images: vec![ImageData { source }],
        pages: vec![Page {
            width: 120.0,
            height: 80.0,
            ops: vec![image_op(0, 1.0)],
            label: None,
            artifacts: Vec::new(),
        }],
        ..Document::default()
    }
}

fn encoded(bytes: Vec<u8>) -> Document {
    document(ImageSource::Encoded(bytes.into()))
}

fn render(doc: &Document) -> PdfOutput {
    write(doc, &WriteOptions::default()).unwrap()
}

struct Stream<'a> {
    dict: &'a str,
    data: &'a [u8],
}

impl Stream<'_> {
    fn inflate(&self) -> Vec<u8> {
        assert!(self.dict.contains("/FlateDecode"), "{}", self.dict);
        let mut data = Vec::new();
        ZlibDecoder::new(self.data).read_to_end(&mut data).unwrap();
        data
    }
}

fn find(bytes: &[u8], needle: &[u8]) -> Option<usize> {
    bytes.windows(needle.len()).position(|part| part == needle)
}

fn streams(mut bytes: &[u8]) -> Vec<Stream<'_>> {
    let mut result = Vec::new();
    while let Some(header) = find(bytes, b"\nstream\n") {
        let start = bytes[..header]
            .windows(5)
            .rposition(|part| part == b" obj\n")
            .unwrap()
            + 5;
        let dict = std::str::from_utf8(&bytes[start..header]).unwrap();
        let length: usize = dict
            .split_once("/Length ")
            .unwrap()
            .1
            .split_whitespace()
            .next()
            .unwrap()
            .parse()
            .unwrap();
        let data = &bytes[header + b"\nstream\n".len()..][..length];
        result.push(Stream { dict, data });
        bytes = &bytes[header + b"\nstream\n".len() + length..];
    }
    result
}

fn image_streams(bytes: &[u8]) -> Vec<Stream<'_>> {
    streams(bytes)
        .into_iter()
        .filter(|stream| stream.dict.contains("/Subtype /Image"))
        .collect()
}

fn page_content(bytes: &[u8]) -> String {
    let stream = streams(bytes)
        .into_iter()
        .find(|stream| !stream.dict.contains("/Subtype") && !stream.dict.contains("/N "))
        .unwrap();
    String::from_utf8(stream.inflate()).unwrap()
}

fn warning(page: u32, image: u32) -> Warning {
    Warning {
        page: Some(page),
        kind: WarningKind::ImageUndecodable {
            image: ImageId(image),
        },
    }
}

fn assert_placeholder(doc: &Document) {
    let output = render(doc);
    assert_eq!(output.warnings, vec![warning(0, 0)]);
    assert!(image_streams(&output.bytes).is_empty());
    assert!(page_content(&output.bytes).contains("0.75 g\n7 11 40 20 re\nf"));
}

fn assert_jpeg(input: &[u8], space: &str) -> PdfOutput {
    let output = render(&encoded(input.to_vec()));
    assert!(output.warnings.is_empty(), "{:?}", output.warnings);
    let images = image_streams(&output.bytes);
    assert_eq!(images.len(), 1);
    let image = &images[0];
    assert!(image.dict.contains(space), "{}", image.dict);
    assert!(image.dict.contains("/DCTDecode"));
    assert!(image.dict.contains("/BitsPerComponent 8"));
    assert_eq!(image.data, input);
    output
}

fn assert_rgb(doc: &Document, rgb: &[u8], alpha: Option<&[u8]>) {
    let output = render(doc);
    assert!(output.warnings.is_empty(), "{:?}", output.warnings);
    let images = image_streams(&output.bytes);
    assert_eq!(images.len(), 1 + usize::from(alpha.is_some()));
    let rgb_image = images
        .iter()
        .find(|stream| stream.dict.contains("/DeviceRGB"))
        .unwrap();
    assert!(rgb_image.dict.contains("/BitsPerComponent 8"));
    assert_eq!(rgb_image.inflate(), rgb);
    assert_eq!(rgb_image.dict.contains("/SMask "), alpha.is_some());
    if let Some(alpha) = alpha {
        let mask = images
            .iter()
            .find(|stream| stream.dict.contains("/DeviceGray"))
            .unwrap();
        assert!(mask.dict.contains("/BitsPerComponent 8"));
        assert_eq!(mask.inflate(), alpha);
    }
}

fn baseline_jpeg() -> Vec<u8> {
    let mut bytes = Vec::new();
    JpegEncoder::new(&mut bytes)
        .encode(&[80; 18], 3, 2, ExtendedColorType::Rgb8)
        .unwrap();
    bytes
}

fn jpeg_segment(bytes: &mut Vec<u8>, marker: u8, data: &[u8]) {
    bytes.extend([0xff, marker]);
    bytes.extend(u16::try_from(data.len() + 2).unwrap().to_be_bytes());
    bytes.extend(data);
}

fn jpeg_scan(bytes: &mut Vec<u8>, components: &[u8], range: [u8; 2], coded: u8) {
    let mut scan = vec![components.len() as u8];
    for &component in components {
        scan.extend([component, 0]);
    }
    scan.extend([range[0], range[1], 0]);
    jpeg_segment(bytes, 0xda, &scan);
    bytes.push(coded);
}

fn jpeg_frame(marker: u8, bits: u8, width: u16, height: u16, channels: u8) -> Vec<u8> {
    let mut bytes = vec![0xff, 0xd8];
    let mut quantization = [1; 65];
    quantization[0] = 0;
    jpeg_segment(&mut bytes, 0xdb, &quantization);
    let mut frame = vec![bits];
    frame.extend(height.to_be_bytes());
    frame.extend(width.to_be_bytes());
    frame.push(channels);
    let components: Vec<_> = (1..=channels).collect();
    for &component in &components {
        frame.extend([component, 0x11, 0]);
    }
    jpeg_segment(&mut bytes, marker, &frame);
    let mut table = [0; 18];
    table[1] = 1;
    jpeg_segment(&mut bytes, 0xc4, &table);
    table[0] = 0x10;
    jpeg_segment(&mut bytes, 0xc4, &table);
    if marker == 0xc2 {
        jpeg_scan(&mut bytes, &components, [0, 0], 0xff >> channels);
        for component in components {
            jpeg_scan(&mut bytes, &[component], [1, 63], 0x7f);
        }
    } else {
        let coded = (0xffu16 >> (2 * u16::from(channels))) as u8;
        jpeg_scan(&mut bytes, &components, [0, 63], coded);
    }
    bytes.extend([0xff, 0xd9]);
    bytes
}

fn with_segments(jpeg: &[u8], segments: &[(u8, &[u8])]) -> Vec<u8> {
    let mut bytes = jpeg[..2].to_vec();
    for &(marker, data) in segments {
        jpeg_segment(&mut bytes, marker, data);
    }
    bytes.extend(&jpeg[2..]);
    bytes
}

#[test]
fn jpeg_baseline_progressive_and_gray_are_passthrough() {
    assert_jpeg(&baseline_jpeg(), "/DeviceRGB");
    assert_jpeg(&jpeg_frame(0xc1, 8, 3, 2, 3), "/DeviceRGB");
    assert_jpeg(&jpeg_frame(0xc2, 8, 3, 2, 3), "/DeviceRGB");
    assert_jpeg(&jpeg_frame(0xc0, 8, 3, 2, 1), "/DeviceGray");
}

#[test]
fn jpeg_adobe_cmyk_and_ycck_decode_arrays() {
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 4);
    let output = assert_jpeg(&jpeg, "/DeviceCMYK");
    assert!(!image_streams(&output.bytes)[0].dict.contains("/Decode ["));
    for transform in [0, 2] {
        let mut adobe = *b"Adobe\x00\x64\x00\x00\x00\x00\x00";
        adobe[11] = transform;
        let output = assert_jpeg(&with_segments(&jpeg, &[(0xee, &adobe)]), "/DeviceCMYK");
        assert!(
            image_streams(&output.bytes)[0]
                .dict
                .contains("/Decode [1 0 1 0 1 0 1 0]")
        );
    }
}

#[test]
fn jpeg_icc_chunks_are_reassembled_or_ignored() {
    let jpeg = baseline_jpeg();
    let abc = &b"ICC_PROFILE\0\x01\x02abc"[..];
    let def = &b"ICC_PROFILE\0\x02\x02def"[..];
    let profile = Some(&b"abcdef"[..]);
    for (parts, profile) in [
        (vec![&b"ICC_PROFILE\0\x01\x01abcdef"[..]], profile),
        (vec![def, abc], profile),
        (vec![abc], None),
        (vec![abc, &b"ICC_PROFILE\0\x02\x03def"[..]], None),
        (vec![abc, &b"ICC_PROFILE\0\x01\x02def"[..]], None),
    ] {
        let segments: Vec<_> = parts.into_iter().map(|part| (0xe2, part)).collect();
        let space = if profile.is_some() {
            "/ICCBased"
        } else {
            "/DeviceRGB"
        };
        let output = assert_jpeg(&with_segments(&jpeg, &segments), space);
        let objects = streams(&output.bytes);
        let icc = objects.iter().find(|stream| stream.dict.contains("/N 3"));
        assert_eq!(icc.map(|stream| stream.data), profile);
        if let Some(icc) = icc {
            assert!(icc.dict.contains("/Alternate /DeviceRGB"));
        }
    }
}

#[test]
fn jpeg_exif_orientations_fill_the_placed_box() {
    let jpeg = baseline_jpeg();
    let orientations = [
        "",
        "-1 0 0 1 1 0 cm\n",
        "-1 0 0 -1 1 1 cm\n",
        "1 0 0 -1 0 1 cm\n",
        "0 -1 -1 0 1 1 cm\n",
        "0 -1 1 0 0 1 cm\n",
        "0 1 1 0 0 0 cm\n",
        "0 1 -1 0 1 0 cm\n",
    ];
    for (i, transform) in orientations.into_iter().enumerate() {
        let mut exif = b"Exif\0\0II\x2a\0\x08\0\0\0\x01\0\x12\x01\x03\0\x01\0\0\0".to_vec();
        exif.extend([(i + 1) as u8, 0, 0, 0, 0, 0, 0, 0]);
        let output = assert_jpeg(&with_segments(&jpeg, &[(0xe1, &exif)]), "/DeviceRGB");
        let images = image_streams(&output.bytes);
        assert!(images[0].dict.contains("/Width 3"));
        assert!(images[0].dict.contains("/Height 2"));
        let content = page_content(&output.bytes);
        let expected = format!("1 0 0 -1 0 80 cm\nq\n40 0 0 -20 7 31 cm\n{transform}/Im");
        assert!(content.contains(&expected), "{content}");
    }
}

#[test]
fn jpeg_unsupported_precision_and_sof_do_not_pass_through() {
    for (marker, bits) in [(0xc1, 12), (0xc3, 8), (0xc9, 8), (0xca, 8), (0xcb, 8)] {
        let output = render(&encoded(jpeg_frame(marker, bits, 3, 2, 3)));
        assert_flate_or_placeholder(&output);
    }
}

#[test]
fn jpeg_eoi_ignores_trailing_data_and_markers_inside_app_segments() {
    let input = with_segments(&baseline_jpeg(), &[(0xe3, b"metadata\xff\xd9")]);
    let mut trailing = input.clone();
    trailing.extend(b"trailing garbage\xff\xd9");
    let output = render(&encoded(trailing));
    assert!(output.warnings.is_empty());
    let images = image_streams(&output.bytes);
    assert_eq!(images.len(), 1);
    assert!(images[0].dict.contains("/DCTDecode"));
    assert_eq!(images[0].data, input.as_slice());
}

fn assert_flate_or_placeholder(output: &PdfOutput) {
    let images = image_streams(&output.bytes);
    if images.is_empty() {
        assert_eq!(output.warnings, vec![warning(0, 0)]);
    } else {
        assert!(output.warnings.is_empty());
        assert!(
            images
                .iter()
                .all(|stream| stream.dict.contains("/FlateDecode"))
        );
    }
}

#[test]
fn jpeg_prefixes_never_pass_through_without_real_eoi() {
    let input = with_segments(&baseline_jpeg(), &[(0xe3, b"metadata\xff\xd9")]);
    for length in 0..input.len() {
        let output = render(&encoded(input[..length].to_vec()));
        assert_flate_or_placeholder(&output);
    }
}

#[test]
fn hostile_dimensions_and_garbage_draw_placeholders() {
    assert_placeholder(&encoded(jpeg_frame(0xc0, 8, 0, 1, 3)));
    assert_placeholder(&encoded(jpeg_frame(0xc2, 8, 65535, 65535, 3)));
    for (width, height) in [(100_000, 100_000), (65_535, 65_535), (0, 1)] {
        let bytes = png(width, height, 8, 6, &[], &[0; 5]);
        assert_placeholder(&encoded(bytes));
    }
    assert_placeholder(&document(ImageSource::Rgba8 {
        width: u32::MAX,
        height: u32::MAX,
        pixels: [].into(),
    }));
    assert_placeholder(&encoded(b"not an image".to_vec()));
}

fn zlib(bytes: &[u8]) -> Vec<u8> {
    let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
    encoder.write_all(bytes).unwrap();
    encoder.finish().unwrap()
}

fn png_chunk(bytes: &mut Vec<u8>, kind: &[u8; 4], data: &[u8]) {
    bytes.extend((data.len() as u32).to_be_bytes());
    bytes.extend(kind);
    bytes.extend(data);
    let mut crc = !0u32;
    for &byte in kind.iter().chain(data) {
        crc ^= u32::from(byte);
        for _ in 0..8 {
            crc = (crc >> 1) ^ (0xedb8_8320 & (0u32.wrapping_sub(crc & 1)));
        }
    }
    bytes.extend((!crc).to_be_bytes());
}

fn png_header(width: u32, height: u32, depth: u8, color: u8) -> Vec<u8> {
    let mut bytes = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut header = width.to_be_bytes().to_vec();
    header.extend(height.to_be_bytes());
    header.extend([depth, color, 0, 0, 0]);
    png_chunk(&mut bytes, b"IHDR", &header);
    bytes
}

fn png(
    width: u32,
    height: u32,
    depth: u8,
    color: u8,
    chunks: &[(&[u8; 4], &[u8])],
    raw: &[u8],
) -> Vec<u8> {
    let mut bytes = png_header(width, height, depth, color);
    for &(kind, data) in chunks {
        png_chunk(&mut bytes, kind, data);
    }
    png_chunk(&mut bytes, b"IDAT", &zlib(raw));
    png_chunk(&mut bytes, b"IEND", &[]);
    bytes
}

#[test]
fn png_opaque_and_translucent_use_rgb_and_optional_soft_mask() {
    for (alpha, mask) in [(255, None), (64, Some(&[64][..]))] {
        assert_rgb(
            &encoded(png(1, 1, 8, 6, &[], &[0, 24, 80, 160, alpha])),
            &[24, 80, 160],
            mask,
        );
    }
}

#[test]
fn png_16_bit_samples_are_reduced_to_eight_bits() {
    let samples = [0, 0x20, 0x20, 0x80, 0x80, 0xff, 0xff, 0x42, 0x42];
    assert_rgb(
        &encoded(png(1, 1, 16, 6, &[], &samples)),
        &[32, 128, 255],
        Some(&[66]),
    );
}

#[test]
fn png_color_metadata_preserves_raw_device_samples() {
    let mut profile = [0u8; 132];
    profile[..4].copy_from_slice(&132u32.to_be_bytes());
    profile[8..12].copy_from_slice(&[4, 0x30, 0, 0]);
    profile[12..24].copy_from_slice(b"mntrRGB XYZ ");
    profile[36..40].copy_from_slice(b"acsp");
    let mut iccp = b"Test profile\0\0".to_vec();
    iccp.extend(zlib(&profile));
    let gamma = 100_000u32.to_be_bytes();
    let chromaticity: Vec<_> = [
        31_270u32, 32_900, 64_000, 33_000, 30_000, 60_000, 15_000, 6_000,
    ]
    .into_iter()
    .flat_map(u32::to_be_bytes)
    .collect();
    let png = png(
        1,
        1,
        8,
        2,
        &[
            (b"gAMA", &gamma),
            (b"cHRM", &chromaticity),
            (b"iCCP", &iccp),
        ],
        &[0, 16, 99, 212],
    );
    assert_rgb(&encoded(png), &[16, 99, 212], None);
}

#[test]
fn png_deflate_bomb_is_rejected_from_its_declared_size() {
    let bytes = png(8192, 8192, 8, 6, &[], &vec![0; 128 * 1024]);
    assert!(bytes.len() < 1024);
    assert_placeholder(&encoded(bytes));
}

#[test]
fn gif_uses_first_animation_frame() {
    let mut bytes = Vec::new();
    {
        let mut gif = GifEncoder::new(&mut bytes);
        let frames = [[241, 53, 12, 255], [3, 92, 83, 255]]
            .map(|pixel| Frame::new(RgbaImage::from_raw(1, 1, pixel.to_vec()).unwrap()));
        gif.encode_frames(frames).unwrap();
    }
    assert_rgb(&encoded(bytes), &[241, 53, 12], None);
}

fn apng_frame(sequence: u32) -> [u8; 26] {
    let mut control = [0; 26];
    control[..4].copy_from_slice(&sequence.to_be_bytes());
    control[7] = 1;
    control[11] = 1;
    control
}

#[test]
fn apng_uses_first_animation_frame_even_after_default_image() {
    for (thumbnail, depth) in [(false, 8), (true, 8), (false, 16), (true, 16)] {
        let scanline = |pixel: [u8; 4]| {
            let mut raw = vec![0];
            for sample in pixel {
                raw.push(sample);
                if depth == 16 {
                    raw.push(sample);
                }
            }
            zlib(&raw)
        };
        let mut bytes = png_header(1, 1, depth, 6);
        png_chunk(&mut bytes, b"acTL", &[0, 0, 0, 2, 0, 0, 0, 0]);
        let first = scanline([241, 53, 12, 255]);
        let mut sequence = 0;
        if thumbnail {
            png_chunk(&mut bytes, b"IDAT", &scanline([144, 132, 143, 255]));
            png_chunk(&mut bytes, b"fcTL", &apng_frame(sequence));
            sequence += 1;
            let mut frame = sequence.to_be_bytes().to_vec();
            frame.extend(first);
            png_chunk(&mut bytes, b"fdAT", &frame);
            sequence += 1;
        } else {
            png_chunk(&mut bytes, b"fcTL", &apng_frame(sequence));
            sequence += 1;
            png_chunk(&mut bytes, b"IDAT", &first);
        }
        png_chunk(&mut bytes, b"fcTL", &apng_frame(sequence));
        let mut frame = (sequence + 1).to_be_bytes().to_vec();
        frame.extend(scanline([3, 92, 83, 255]));
        png_chunk(&mut bytes, b"fdAT", &frame);
        png_chunk(&mut bytes, b"IEND", &[]);
        assert_rgb(&encoded(bytes), &[241, 53, 12], None);
    }
}

#[test]
fn apng_partial_first_frame_uses_the_transparent_canvas() {
    let mut bytes = png_header(2, 1, 8, 6);
    png_chunk(&mut bytes, b"acTL", &[0, 0, 0, 1, 0, 0, 0, 0]);
    png_chunk(
        &mut bytes,
        b"IDAT",
        &zlib(&[0, 13, 61, 93, 255, 13, 61, 93, 255]),
    );
    let mut control = apng_frame(0);
    control[15] = 1;
    control[25] = 1;
    png_chunk(&mut bytes, b"fcTL", &control);
    let mut frame = 1u32.to_be_bytes().to_vec();
    frame.extend(zlib(&[0, 241, 53, 12, 160]));
    png_chunk(&mut bytes, b"fdAT", &frame);
    png_chunk(&mut bytes, b"IEND", &[]);
    assert_rgb(&encoded(bytes), &[0, 0, 0, 241, 53, 12], Some(&[0, 160]));
}

fn tiff_directory(bytes: &mut Vec<u8>, offset: u32, next: u32, value: u8) {
    let tags = [
        (256u16, 4u16, 1u32),
        (257, 4, 1),
        (258, 3, 8),
        (259, 3, 1),
        (262, 3, 1),
        (273, 4, offset + 114),
        (277, 3, 1),
        (278, 4, 1),
        (279, 4, 1),
    ];
    assert_eq!(bytes.len(), offset as usize);
    bytes.extend((tags.len() as u16).to_le_bytes());
    for (tag, kind, value) in tags {
        bytes.extend(tag.to_le_bytes());
        bytes.extend(kind.to_le_bytes());
        bytes.extend(1u32.to_le_bytes());
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend(next.to_le_bytes());
    bytes.extend([value, 0]);
}

#[test]
fn tiff_uses_first_page() {
    let mut bytes = b"II\x2a\0\x08\0\0\0".to_vec();
    tiff_directory(&mut bytes, 8, 124, 37);
    tiff_directory(&mut bytes, 124, 0, 219);
    assert_rgb(&encoded(bytes), &[37, 37, 37], None);
}

#[test]
fn bmp_tiff_and_lossless_webp_use_flate() {
    let rgb = [13, 61, 93];
    let mut bmp = Vec::new();
    BmpEncoder::new(&mut bmp)
        .encode(&rgb, 1, 1, ExtendedColorType::Rgb8)
        .unwrap();
    let mut tiff = Cursor::new(Vec::new());
    TiffEncoder::new(&mut tiff)
        .encode(&rgb, 1, 1, ExtendedColorType::Rgb8)
        .unwrap();
    let mut webp = Vec::new();
    WebPEncoder::new_lossless(&mut webp)
        .write_image(&rgb, 1, 1, ExtendedColorType::Rgb8)
        .unwrap();
    for bytes in [bmp, tiff.into_inner(), webp] {
        assert_rgb(&encoded(bytes), &rgb, None);
    }
}

#[test]
fn rgba_wrong_length_warns_once_per_page_per_image() {
    let mut doc = document(ImageSource::Rgba8 {
        width: 1,
        height: 1,
        pixels: [1, 2, 3].into(),
    });
    assert_placeholder(&doc);
    doc.images.push(doc.images[0].clone());
    doc.pages[0].ops.push(image_op(0, 0.5));
    doc.pages.push(doc.pages[0].clone());
    doc.pages[1].ops.push(image_op(1, 1.0));
    let output = render(&doc);
    assert_eq!(
        output.warnings,
        vec![warning(0, 0), warning(1, 0), warning(1, 1)]
    );
    assert_eq!(page_content(&output.bytes).matches("0.75 g").count(), 2);
}

#[test]
fn images_deduplicate_across_ids_pages_and_forms() {
    let source = || ImageSource::Rgba8 {
        width: 2,
        height: 1,
        pixels: [13, 61, 93, 255, 13, 61, 93, 255].into(),
    };
    let mut doc = document(source());
    doc.images.push(ImageData { source: source() });
    doc.pages[0].ops.push(image_op(0, 1.0));
    doc.pages[0].ops.push(Op::Group {
        opacity: 1.0,
        ops: vec![image_op(1, 1.0)],
    });
    doc.pages.push(doc.pages[0].clone());
    let output = render(&doc);
    assert!(output.warnings.is_empty());
    assert_eq!(image_streams(&output.bytes).len(), 1);
    assert_eq!(page_content(&output.bytes).matches("/Im").count(), 2);
    let forms: Vec<_> = streams(&output.bytes)
        .into_iter()
        .filter(|stream| stream.dict.contains("/Subtype /Form"))
        .collect();
    assert_eq!(forms.len(), 2);
    assert!(forms.iter().all(|form| form.dict.contains("/Im")));
    assert_eq!(output, render(&doc));
}

#[test]
fn rgba_dedup_keeps_distinct_dimensions() {
    let source = |width, height| ImageSource::Rgba8 {
        width,
        height,
        pixels: [13, 61, 93, 255, 13, 61, 93, 255].into(),
    };
    let mut doc = document(source(2, 1));
    doc.images.push(ImageData {
        source: source(1, 2),
    });
    doc.pages[0].ops.push(image_op(1, 1.0));
    let output = render(&doc);
    let images = image_streams(&output.bytes);
    assert_eq!(images.len(), 2);
    assert!(images[0].dict.contains("/Width 2"));
    assert!(images[1].dict.contains("/Height 2"));
}

#[test]
fn image_opacity_uses_nonstroking_alpha_and_skips_nonpositive_ops() {
    let mut doc = encoded(baseline_jpeg());
    doc.pages[0].ops = vec![image_op(0, 0.5), image_op(0, 0.0), image_op(0, -0.5)];
    let output = render(&doc);
    assert!(output.warnings.is_empty());
    assert!(find(&output.bytes, b"/ca 0.5").is_some());
    let content = page_content(&output.bytes);
    assert_eq!(content.matches(" gs\n").count(), 1);
    assert_eq!(content.matches(" Do\n").count(), 1);
}

#[test]
fn image_decode_respects_document_memory_budget() {
    let png = png(256, 256, 8, 6, &[], &vec![0; 256 * (1 + 256 * 4)]);
    let mut jpeg = jpeg_frame(0xc9, 8, 3, 2, 3);
    jpeg.resize(128 * 1024, 0);
    let limit = 16_384;
    for bytes in [png, jpeg] {
        assert_eq!(
            write(&encoded(bytes), &WriteOptions::default().max_memory(limit)),
            Err(PdfError::MemoryBudgetExceeded { limit })
        );
    }
}
