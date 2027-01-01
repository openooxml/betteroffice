use std::io::{Cursor, Read, Write};

use flate2::{Compression, read::ZlibDecoder, write::ZlibEncoder};
use image::codecs::{
    bmp::BmpEncoder, gif::GifEncoder, jpeg::JpegEncoder, tiff::TiffEncoder, webp::WebPEncoder,
};
use image::{ExtendedColorType, Frame, ImageEncoder, RgbaImage};
use ooxml_pdf::{
    Affine, Document, ImageData, ImageId, ImageSource, Op, Page, PdfError, PdfOutput, Rect,
    Warning, WarningKind, WriteOptions, write,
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
    assert_placeholder_with_options(doc, &WriteOptions::default());
}

fn assert_placeholder_with_options(doc: &Document, options: &WriteOptions) {
    let output = write(doc, options).unwrap();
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

fn encode_jpeg(pixels: &[u8], width: u32, height: u32, color: ExtendedColorType) -> Vec<u8> {
    let mut bytes = Vec::new();
    JpegEncoder::new(&mut bytes)
        .encode(pixels, width, height, color)
        .unwrap();
    bytes
}

fn baseline_jpeg() -> Vec<u8> {
    encode_jpeg(&[80; 18], 3, 2, ExtendedColorType::Rgb8)
}

fn grayscale_jpeg() -> Vec<u8> {
    encode_jpeg(&[80; 6], 3, 2, ExtendedColorType::L8)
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
    let mut baseline = baseline_jpeg();
    assert_jpeg(&baseline, "/DeviceRGB");
    let sof = find(&baseline, b"\xff\xc0").unwrap();
    baseline[sof + 1] = 0xc1;
    assert_jpeg(&baseline, "/DeviceRGB");
    assert_jpeg(&jpeg_frame(0xc2, 8, 3, 2, 3), "/DeviceRGB");
    assert_jpeg(&grayscale_jpeg(), "/DeviceGray");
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
        assert!(
            !image_streams(&output.bytes)[0]
                .dict
                .contains("/DecodeParms")
        );
    }
}

#[test]
fn jpeg_rgb_color_transform_follows_component_ids_and_adobe() {
    let numbered = baseline_jpeg();
    let mut rgb = numbered.clone();
    let sof = find(&rgb, b"\xff\xc0").unwrap();
    let sos = find(&rgb, b"\xff\xda").unwrap();
    for (index, id) in b"RGB".iter().copied().enumerate() {
        rgb[sof + 10 + 3 * index] = id;
        rgb[sos + 5 + 2 * index] = id;
    }
    let adobe_rgb = b"Adobe\x00\x64\x00\x00\x00\x00\x00";
    let adobe_ycbcr = b"Adobe\x00\x64\x00\x00\x00\x00\x01";
    for (jpeg, raw_rgb) in [
        (numbered.clone(), false),
        (with_segments(&numbered, &[(0xee, adobe_rgb)]), true),
        (with_segments(&numbered, &[(0xee, adobe_ycbcr)]), false),
        (with_segments(&rgb, &[(0xee, adobe_ycbcr)]), false),
        (rgb, true),
    ] {
        let output = assert_jpeg(&jpeg, "/DeviceRGB");
        let images = image_streams(&output.bytes);
        assert_eq!(images[0].dict.contains("/DecodeParms"), raw_rgb);
        assert_eq!(images[0].dict.contains("/ColorTransform 0"), raw_rgb);
    }
}

#[test]
fn jpeg_adobe_grayscale_is_passthrough() {
    let adobe = b"Adobe\x00\x64\x00\x00\x00\x00\x00";
    let jpeg = with_segments(&grayscale_jpeg(), &[(0xee, adobe)]);
    let output = assert_jpeg(&jpeg, "/DeviceGray");
    assert!(
        !image_streams(&output.bytes)[0]
            .dict
            .contains("/DecodeParms")
    );
}

#[test]
fn jpeg_rejects_short_adobe_markers_and_invalid_transforms() {
    let adobe = b"Adobe\x00\x64\x00\x00\x00\x00\x00";
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 3);
    for length in 5..adobe.len() {
        let jpeg = with_segments(&jpeg, &[(0xee, &adobe[..length])]);
        assert_flate_or_placeholder(&render(&encoded(jpeg)));
    }
    for (channels, transform) in [(1, 1), (1, 2), (3, 2), (3, 3), (4, 1), (4, 3)] {
        let mut adobe = *adobe;
        adobe[11] = transform;
        let jpeg = jpeg_frame(0xc0, 8, 3, 2, channels);
        assert_flate_or_placeholder(&render(&encoded(with_segments(&jpeg, &[(0xee, &adobe)]))));
    }
}

fn icc_header(space: &[u8; 4]) -> [u8; 128] {
    let mut profile = [0; 128];
    profile[..4].copy_from_slice(&128u32.to_be_bytes());
    profile[16..20].copy_from_slice(space);
    profile[36..40].copy_from_slice(b"acsp");
    profile
}

fn icc_segment(sequence: u8, total: u8, profile: &[u8]) -> Vec<u8> {
    let mut bytes = b"ICC_PROFILE\0".to_vec();
    bytes.extend([sequence, total]);
    bytes.extend(profile);
    bytes
}

#[test]
fn jpeg_icc_chunks_are_reassembled_or_ignored() {
    let jpeg = baseline_jpeg();
    let header = icc_header(b"RGB ");
    let first = icc_segment(1, 2, &header[..18]);
    let second = icc_segment(2, 2, &header[18..]);
    for (parts, profile) in [
        (vec![icc_segment(1, 1, &header)], Some(&header[..])),
        (vec![second.clone(), first.clone()], Some(&header[..])),
        (vec![icc_segment(1, 1, b"abcdef")], None),
        (
            vec![icc_segment(2, 2, b"def"), icc_segment(1, 2, b"abc")],
            None,
        ),
        (vec![first.clone()], None),
        (vec![first.clone(), icc_segment(2, 3, &header[18..])], None),
        (vec![first.clone(), first, second], None),
    ] {
        let segments: Vec<_> = parts.iter().map(|part| (0xe2, part.as_slice())).collect();
        let space = if profile.is_some() {
            "/ICCBased"
        } else {
            "/DeviceRGB"
        };
        let output = assert_jpeg(&with_segments(&jpeg, &segments), space);
        assert_eq!(
            image_streams(&output.bytes)[0].dict.contains("/ICCBased"),
            profile.is_some()
        );
        let objects = streams(&output.bytes);
        let icc = objects.iter().find(|stream| stream.dict.contains("/N 3"));
        assert_eq!(icc.map(|stream| stream.data), profile);
        if let Some(icc) = icc {
            assert!(icc.dict.contains("/Alternate /DeviceRGB"));
        }
    }
}

#[test]
fn jpeg_icc_requires_matching_color_space() {
    for (jpeg, incompatible, space) in [
        (grayscale_jpeg(), b"RGB ", "/DeviceGray"),
        (baseline_jpeg(), b"CMYK", "/DeviceRGB"),
    ] {
        let profile = icc_segment(1, 1, &icc_header(incompatible));
        let output = assert_jpeg(&with_segments(&jpeg, &[(0xe2, &profile)]), space);
        assert!(!image_streams(&output.bytes)[0].dict.contains("/ICCBased"));
    }
}

#[test]
fn jpeg_icc_requires_signature_and_exact_declared_size() {
    for (size, signature) in [(128u32, b"nope"), (127, b"acsp"), (129, b"acsp")] {
        let mut header = icc_header(b"RGB ");
        header[..4].copy_from_slice(&size.to_be_bytes());
        header[36..40].copy_from_slice(signature);
        let profile = icc_segment(1, 1, &header);
        let jpeg = with_segments(&baseline_jpeg(), &[(0xe2, &profile)]);
        let output = assert_jpeg(&jpeg, "/DeviceRGB");
        assert!(!image_streams(&output.bytes)[0].dict.contains("/ICCBased"));
    }
}

fn big_endian_exif(orientation: u8) -> [u8; 26] {
    let mut exif = *b"MM\0\x2a\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0\0\0\0\0\0\0\0";
    exif[19] = orientation;
    exif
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
        let orientation = (i + 1) as u8;
        let mut little_endian =
            *b"II\x2a\0\x08\0\0\0\x01\0\x12\x01\x03\0\x01\0\0\0\0\0\0\0\0\0\0\0";
        little_endian[18] = orientation;
        for header in [little_endian, big_endian_exif(orientation)] {
            let mut exif = b"Exif\0\0".to_vec();
            exif.extend(header);
            let output = assert_jpeg(&with_segments(&jpeg, &[(0xe1, &exif)]), "/DeviceRGB");
            let images = image_streams(&output.bytes);
            assert!(images[0].dict.contains("/Width 3"));
            assert!(images[0].dict.contains("/Height 2"));
            let content = page_content(&output.bytes);
            let expected = format!("1 0 0 -1 0 80 cm\nq\n40 0 0 -20 7 31 cm\n{transform}/Im");
            assert!(content.contains(&expected), "{content}");
        }
    }
}

#[test]
fn jpeg_exif_ifd_offset_outside_app1_is_ignored() {
    let mut header = big_endian_exif(6);
    header[4..8].copy_from_slice(&u32::MAX.to_be_bytes());
    let mut exif = b"Exif\0\0".to_vec();
    exif.extend(header);
    let jpeg = with_segments(&baseline_jpeg(), &[(0xe1, &exif)]);
    let output = assert_jpeg(&jpeg, "/DeviceRGB");
    assert!(page_content(&output.bytes).contains("40 0 0 -20 7 31 cm\n/Im"));
}

#[test]
fn jpeg_unsupported_precision_and_sof_do_not_pass_through() {
    for (marker, bits) in [
        (0xc1, 12),
        (0xc3, 8),
        (0xc5, 8),
        (0xc6, 8),
        (0xc7, 8),
        (0xc9, 8),
        (0xca, 8),
        (0xcb, 8),
        (0xcd, 8),
        (0xce, 8),
        (0xcf, 8),
    ] {
        let output = render(&encoded(jpeg_frame(marker, bits, 3, 2, 3)));
        assert_flate_or_placeholder(&output);
    }
}

#[test]
fn jpeg_rejects_invalid_frame_components_and_sampling() {
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 3);
    let sof = find(&jpeg, b"\xff\xc0").unwrap();
    for sampling in [0x01, 0x10, 0x51, 0x15] {
        let mut invalid = jpeg.clone();
        invalid[sof + 11] = sampling;
        assert_flate_or_placeholder(&render(&encoded(invalid)));
    }
    let mut duplicate_id = jpeg.clone();
    duplicate_id[sof + 13] = duplicate_id[sof + 10];
    assert_flate_or_placeholder(&render(&encoded(duplicate_id)));
    assert_flate_or_placeholder(&render(&encoded(jpeg_frame(0xc0, 8, 3, 2, 2))));
    let scan = find(&jpeg, b"\xff\xda").unwrap();
    let mut duplicate_frame = jpeg.clone();
    duplicate_frame.splice(scan..scan, jpeg[sof..sof + 19].iter().copied());
    assert_flate_or_placeholder(&render(&encoded(duplicate_frame)));
    assert_flate_or_placeholder(&render(&encoded(jpeg[2..].to_vec())));
}

#[test]
fn jpeg_requires_quantization_and_huffman_tables_before_the_first_scan() {
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 3);
    let sof = find(&jpeg, b"\xff\xc0").unwrap();
    let dht = find(&jpeg, b"\xff\xc4").unwrap();
    let sos = find(&jpeg, b"\xff\xda").unwrap();
    for range in [2..sof, dht..sos] {
        let mut missing = jpeg.clone();
        let tables: Vec<_> = missing.drain(range).collect();
        assert_flate_or_placeholder(&render(&encoded(missing.clone())));
        let eoi = missing.len() - 2;
        missing.splice(eoi..eoi, tables);
        assert_flate_or_placeholder(&render(&encoded(missing)));
    }
}

#[test]
fn jpeg_rejects_garbage_quantization_table() {
    let jpeg = with_segments(&baseline_jpeg(), &[(0xdb, &[0])]);
    assert_placeholder(&encoded(jpeg));
}

#[test]
fn jpeg_rejects_undefined_quantization_selector() {
    let mut jpeg = baseline_jpeg();
    let sof = find(&jpeg, b"\xff\xc0").unwrap();
    jpeg[sof + 12] = 3;
    assert_placeholder(&encoded(jpeg));
}

#[test]
fn jpeg_rejects_more_than_ten_sampling_blocks() {
    let mut jpeg = baseline_jpeg();
    let sof = find(&jpeg, b"\xff\xc0").unwrap();
    jpeg[sof + 11] = 0x44;
    assert_flate_or_placeholder(&render(&encoded(jpeg)));
}

#[test]
fn jpeg_rejects_unknown_duplicate_and_empty_scan_components() {
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 3);
    let sos = find(&jpeg, b"\xff\xda").unwrap();
    for ids in [&[1, 2, 5][..], &[1, 2, 2], &[]] {
        let mut invalid = jpeg[..sos].to_vec();
        jpeg_scan(&mut invalid, ids, [0, 63], 0x03);
        invalid.extend([0xff, 0xd9]);
        assert_flate_or_placeholder(&render(&encoded(invalid)));
    }
}

#[test]
fn jpeg_progressive_requires_every_component_to_appear_in_a_scan() {
    let jpeg = jpeg_frame(0xc2, 8, 3, 2, 3);
    let sos = find(&jpeg, b"\xff\xda").unwrap();
    let mut incomplete = jpeg[..sos].to_vec();
    jpeg_scan(&mut incomplete, &[1, 2], [0, 0], 0x3f);
    jpeg_scan(&mut incomplete, &[1], [1, 63], 0x7f);
    incomplete.extend([0xff, 0xd9]);
    assert_flate_or_placeholder(&render(&encoded(incomplete)));
}

#[test]
fn jpeg_sequential_requires_every_component_to_appear_in_a_scan() {
    for marker in [0xc0, 0xc1] {
        let jpeg = jpeg_frame(marker, 8, 3, 2, 3);
        let sos = find(&jpeg, b"\xff\xda").unwrap();
        let mut incomplete = jpeg[..sos].to_vec();
        jpeg_scan(&mut incomplete, &[1], [0, 63], 0x3f);
        incomplete.extend([0xff, 0xd9]);
        assert_flate_or_placeholder(&render(&encoded(incomplete)));
    }
}

#[test]
fn jpeg_rejects_unsupported_and_reserved_markers() {
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 3);
    let mut tem = jpeg[..2].to_vec();
    tem.extend([0xff, 0x01]);
    tem.extend(&jpeg[2..]);
    assert_flate_or_placeholder(&render(&encoded(tem)));
    for marker in [0x02, 0xbf, 0xc8, 0xcc, 0xdc, 0xde, 0xdf, 0xf0, 0xfd] {
        let invalid = with_segments(&jpeg, &[(marker, &[0, 1])]);
        assert_flate_or_placeholder(&render(&encoded(invalid)));
    }
}

#[test]
fn jpeg_rejects_tem_in_entropy_data() {
    let mut jpeg = baseline_jpeg();
    let eoi = jpeg.len() - 2;
    jpeg.splice(eoi..eoi, [0xff, 0x01]);
    assert_flate_or_placeholder(&render(&encoded(jpeg)));
}

#[test]
fn jpeg_rejects_scans_with_no_entropy_data() {
    let jpeg = jpeg_frame(0xc0, 8, 3, 2, 3);
    let mut missing = jpeg[..jpeg.len() - 3].to_vec();
    missing.extend([0xff, 0xd0, 0xff, 0xd9]);
    assert_flate_or_placeholder(&render(&encoded(missing)));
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
fn png_without_its_closing_chunk_is_drawn_and_one_cut_inside_a_chunk_is_not() {
    let whole = png(1, 1, 8, 6, &[], &[0, 24, 80, 160, 255]);
    let closing = 12;
    let unclosed = &whole[..whole.len() - closing];
    assert_rgb(&encoded(unclosed.to_vec()), &[24, 80, 160], None);
    assert_placeholder(&encoded(unclosed[..unclosed.len() - 1].to_vec()));
}

#[test]
fn png_without_its_closing_chunk_never_fails_an_export_for_memory() {
    let row = [&[0], [24, 80, 160, 255].repeat(256).as_slice()].concat();
    let solid = png(256, 256, 8, 6, &[], &row.repeat(256));
    let mut noise = 1u32;
    let mut raw = Vec::new();
    for pixel in 0..128 * 128 * 2 {
        if pixel % 256 == 0 {
            raw.push(0);
        }
        noise ^= noise << 13;
        noise ^= noise >> 17;
        noise ^= noise << 5;
        raw.extend(noise.to_le_bytes());
    }
    let noise = png(128, 128, 16, 6, &[], &raw);
    let text = png(
        1,
        1,
        8,
        6,
        &[(b"tEXt", &[b'a'; 16 * 1024])],
        &[0, 1, 2, 3, 255],
    );
    for (name, closed) in [("solid", solid), ("noise", noise), ("text", text)] {
        let unclosed = encoded(closed[..closed.len() - 12].to_vec());
        let mut drawn = 0;
        for limit in (8..2048).step_by(8).map(|kib| kib * 1024) {
            let options = WriteOptions::default().max_memory(limit);
            let output = write(&unclosed, &options).unwrap_or_else(|error| {
                panic!("{name} under {limit} bytes: {error}");
            });
            drawn += usize::from(output.warnings.is_empty());
        }
        assert!(drawn > 0, "{name}");
    }

    let mut damaged = png_header(1, 1, 8, 6);
    *damaged.last_mut().unwrap() ^= 1;
    png_chunk(&mut damaged, b"tEXt", &[b'a'; 16 * 1024]);
    let options = WriteOptions::default().max_memory(8192);
    assert_placeholder_with_options(&encoded(damaged), &options);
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
fn png_16_bit_rgba_over_decode_cap_is_a_placeholder() {
    let doc = encoded(png(5000, 5000, 16, 6, &[], &[0; 9]));
    assert_placeholder(&doc);
}

#[test]
fn png_16_bit_rgba_over_decode_cap_takes_precedence_over_the_budget() {
    let doc = encoded(png(5000, 5000, 16, 6, &[], &[0; 9]));
    for limit in [128 * 1024 * 1024, 8192] {
        assert_placeholder_with_options(&doc, &WriteOptions::default().max_memory(limit));
    }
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
    let bytes = zero_rgba_png(8192, 8192);
    assert!(bytes.len() < 1024 * 1024);
    let doc = encoded(bytes);
    assert_placeholder(&doc);
    assert_placeholder_with_options(&doc, &WriteOptions::default().max_memory(8192));
}

fn zero_rgba_png(width: u32, height: u32) -> Vec<u8> {
    let row = vec![0; 1 + width as usize * 4];
    let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
    for _ in 0..height {
        encoder.write_all(&row).unwrap();
    }
    let mut bytes = png_header(width, height, 8, 6);
    png_chunk(&mut bytes, b"IDAT", &encoder.finish().unwrap());
    png_chunk(&mut bytes, b"IEND", &[]);
    bytes
}

#[test]
fn png_4096_rgba_decodes_with_default_options() {
    let output = render(&encoded(zero_rgba_png(4096, 4096)));
    assert!(output.warnings.is_empty());
    let images = image_streams(&output.bytes);
    assert_eq!(images.len(), 2);
    assert!(images.iter().all(|image| {
        image.dict.contains("/Width 4096") && image.dict.contains("/Height 4096")
    }));
}

#[test]
fn oversized_bmp_gif_and_webp_headers_are_placeholders_with_a_memory_budget() {
    let mut bmp = Vec::new();
    BmpEncoder::new(&mut bmp)
        .encode(&[0; 3], 1, 1, ExtendedColorType::Rgb8)
        .unwrap();
    bmp[18..22].copy_from_slice(&10_000u32.to_le_bytes());
    bmp[22..26].copy_from_slice(&10_000u32.to_le_bytes());

    let mut gif = Vec::new();
    GifEncoder::new(&mut gif)
        .encode(&[0; 3], 1, 1, ExtendedColorType::Rgb8)
        .unwrap();
    gif[6..8].copy_from_slice(&10_000u16.to_le_bytes());
    gif[8..10].copy_from_slice(&10_000u16.to_le_bytes());

    let dimensions = 9999u32 | (9999 << 14);
    let mut webp = b"RIFF\x12\0\0\0WEBPVP8L\x05\0\0\0\x2f".to_vec();
    webp.extend(dimensions.to_le_bytes());
    webp.push(0);

    let options = WriteOptions::default().max_memory(128 * 1024 * 1024);
    for bytes in [bmp, gif, webp] {
        let mut reader = image::ImageReader::new(Cursor::new(&bytes))
            .with_guessed_format()
            .unwrap();
        reader.no_limits();
        assert_eq!(reader.into_dimensions().unwrap(), (10_000, 10_000));
        assert_placeholder_with_options(&encoded(bytes), &options);
    }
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

#[test]
fn apng_decode_cap_includes_the_canvas_and_native_frame() {
    let mut bytes = png_header(5000, 5000, 16, 6);
    png_chunk(&mut bytes, b"acTL", &[0, 0, 0, 1, 0, 0, 0, 0]);
    png_chunk(&mut bytes, b"IDAT", &zlib(&[0; 9]));
    let mut control = apng_frame(0);
    control[4..8].copy_from_slice(&4500u32.to_be_bytes());
    control[8..12].copy_from_slice(&4500u32.to_be_bytes());
    png_chunk(&mut bytes, b"fcTL", &control);
    let mut frame = 1u32.to_be_bytes().to_vec();
    frame.extend(zlib(&[0; 9]));
    png_chunk(&mut bytes, b"fdAT", &frame);
    png_chunk(&mut bytes, b"IEND", &[]);
    let options = WriteOptions::default().max_memory(64 * 1024 * 1024);
    assert_placeholder_with_options(&encoded(bytes), &options);
}

fn tiff_directory(
    bytes: &mut Vec<u8>,
    offset: u32,
    next: u32,
    value: u8,
    orientation: Option<u16>,
) {
    let mut tags = vec![
        (256u16, 4u16, 1u32),
        (257, 4, 1),
        (258, 3, 8),
        (259, 3, 1),
        (262, 3, 1),
        (273, 4, 0),
        (277, 3, 1),
        (278, 4, 1),
        (279, 4, 1),
    ];
    if let Some(orientation) = orientation {
        tags.insert(6, (274, 3, u32::from(orientation)));
    }
    tags[5].2 = offset + 6 + 12 * tags.len() as u32;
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
    tiff_directory(&mut bytes, 8, 124, 37, None);
    tiff_directory(&mut bytes, 124, 0, 219, None);
    assert_rgb(&encoded(bytes), &[37, 37, 37], None);
}

#[test]
fn png_and_tiff_orientation_matches_rasterizers() {
    let exif = big_endian_exif(6);
    let png = png(2, 1, 8, 2, &[(b"eXIf", &exif)], &[0, 1, 2, 3, 4, 5, 6]);
    let mut tiff = b"II\x2a\0\x08\0\0\0".to_vec();
    tiff_directory(&mut tiff, 8, 0, 37, Some(6));
    for bytes in [png, tiff] {
        let output = render(&encoded(bytes));
        assert!(output.warnings.is_empty());
        let content = page_content(&output.bytes);
        assert!(content.contains("40 0 0 -20 7 31 cm\n0 -1 1 0 0 1 cm\n/Im"));
    }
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
        .write_image(&rgb, 1, 1, ExtendedColorType::Rgb8)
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
fn images_with_zero_area_or_singular_ctms_are_not_embedded() {
    let mut doc = encoded(baseline_jpeg());
    let image = |rect| Op::Image {
        image: ImageId(0),
        rect,
        opacity: 0.5,
        alt: None,
    };
    doc.pages[0].ops = vec![
        image(Rect { width: 0.0, ..RECT }),
        image(Rect {
            height: -0.0,
            ..RECT
        }),
        Op::Transform(Affine([1.0, 2.0, 2.0, 4.0, 0.0, 0.0])),
        image(RECT),
    ];
    let output = render(&doc);
    assert!(output.warnings.is_empty());
    assert!(image_streams(&output.bytes).is_empty());
    assert!(find(&output.bytes, b"/XObject").is_none());
    let content = page_content(&output.bytes);
    assert!(!content.contains(" Do\n"));
    assert!(!content.contains(" gs\n"));
}

#[test]
fn image_decode_respects_document_memory_budget() {
    let png = zero_rgba_png(256, 256);
    let mut jpeg = jpeg_frame(0xc9, 8, 3, 2, 3);
    jpeg.resize(128 * 1024, 0);
    let limit = 16_384;
    for bytes in [png.clone(), jpeg] {
        assert_eq!(
            write(&encoded(bytes), &WriteOptions::default().max_memory(limit)),
            Err(PdfError::MemoryBudgetExceeded { limit })
        );
    }
    let limit = 256 * 256 * 4 + 768;
    let output = write(&encoded(png), &WriteOptions::default().max_memory(limit)).unwrap();
    assert!(output.warnings.is_empty());
    assert_eq!(image_streams(&output.bytes).len(), 2);
}

#[test]
fn jpeg_validation_respects_document_memory_budget() {
    let jpeg = encode_jpeg(&vec![80; 256 * 256], 256, 256, ExtendedColorType::L8);
    let limit = 16_384;
    assert_eq!(
        write(&encoded(jpeg), &WriteOptions::default().max_memory(limit)),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );
}
