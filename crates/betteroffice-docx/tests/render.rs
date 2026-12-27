#![cfg(feature = "raster")]

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;
use std::io::Write;

use betteroffice_docx::{
    DisplayList, Document, ImageScope, MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, NoteKind,
};
use serde_json::{Value, json};

#[global_allocator]
static ALLOCATOR: CountingAllocator = CountingAllocator;

struct CountingAllocator;

thread_local! {
    static ALLOCATED: Cell<u64> = const { Cell::new(0) };
}

unsafe impl GlobalAlloc for CountingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        let _ = ALLOCATED.try_with(|counter| counter.set(counter.get() + layout.size() as u64));
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, pointer: *mut u8, layout: Layout) {
        unsafe { System.dealloc(pointer, layout) }
    }
}

/// Bytes this thread allocated while `body` ran. Tests share the process, so
/// the counter is per thread.
fn allocated_by<T>(body: impl FnOnce() -> T) -> (T, u64) {
    let before = ALLOCATED.with(Cell::get);
    let value = body();
    (value, ALLOCATED.with(Cell::get) - before)
}

/// A solid RGBA PNG of any extent, streamed a row at a time.
fn solid_png(width: u32, height: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut bytes, width, height);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        encoder.set_compression(png::Compression::Fast);
        let mut writer = encoder.write_header().expect("png header");
        let mut stream = writer.stream_writer().expect("png stream");
        let row: Vec<u8> = [0x11_u8, 0x66, 0xcc, 0xff].repeat(width as usize);
        for _ in 0..height {
            stream.write_all(&row).expect("png row");
        }
        stream.finish().expect("png finish");
    }
    bytes
}

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
const SMALL_FONT: &[u8] =
    include_bytes!("../../../packages/fonts/assets/NotoSansHebrew-Regular.ttf");

/// A 4x4 opaque red PNG, as `docx-parse` hands embedded media to layout.
const RED_PNG_DATA_URL: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAYAAACp8Z5+AAAAEklEQVR42mP4z8DwHxkzkC4AADxAH+Ea86VIAAAAAElFTkSuQmCC";

const PNG_MAGIC: &[u8] = &[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

/// 4x4 solid PNGs, registered as the media an unresolved `rId` stands for.
const RED_PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x04, 0x00, 0x00, 0x00, 0x04, 0x08, 0x02, 0x00, 0x00, 0x00, 0x26, 0x93, 0x09,
    0x29, 0x00, 0x00, 0x00, 0x10, 0x49, 0x44, 0x41, 0x54, 0x78, 0xDA, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
    0x47, 0x0C, 0xC4, 0x71, 0x00, 0xAE, 0x93, 0x0F, 0xF1, 0x38, 0x5E, 0x8C, 0x11, 0x00, 0x00, 0x00,
    0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];
const BLUE_PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x04, 0x00, 0x00, 0x00, 0x04, 0x08, 0x02, 0x00, 0x00, 0x00, 0x26, 0x93, 0x09,
    0x29, 0x00, 0x00, 0x00, 0x10, 0x49, 0x44, 0x41, 0x54, 0x78, 0xDA, 0x63, 0x60, 0x60, 0xF8, 0x8F,
    0x84, 0x88, 0xE2, 0x00, 0x00, 0x8E, 0xB3, 0x0F, 0xF1, 0x5B, 0xA2, 0x80, 0xBC, 0x00, 0x00, 0x00,
    0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];

fn minimal_docx() -> Vec<u8> {
    docx_with_body(r#"<w:p w14:paraId="11111111"><w:r><w:t>Hello</w:t></w:r></w:p>"#)
}

fn docx_with_body(body: &str) -> Vec<u8> {
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/document.xml".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}</w:body></w:document>"#).into_bytes(),
        ),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn document() -> Document {
    open_test_document(&minimal_docx())
}

fn open_test_document(bytes: &[u8]) -> Document {
    let options = betteroffice_docx::OpenOptions::default();
    #[cfg(feature = "fonts")]
    let options = betteroffice_docx::OpenOptions {
        font_source: betteroffice_docx::fonts::FontSource::Backstop,
        ..options
    };
    Document::open_with_options(bytes, &options).unwrap()
}

fn page(primitives: Vec<Value>) -> DisplayList {
    sized_page(64, 32, primitives)
}

fn sized_page(width: u64, height: u64, primitives: Vec<Value>) -> DisplayList {
    serde_json::from_value(json!({
        "contractVersion": 1,
        "pages": [{
            "pageIndex": 0,
            "width": width,
            "height": height,
            "primitives": primitives
        }]
    }))
    .unwrap()
}

/// One `rId9` image in the body and another in a header whose part is `rId7`.
/// Word hands out relationship ids per part, so these are different media.
fn shared_relationship_id_page() -> DisplayList {
    serde_json::from_value(json!({
        "contractVersion": 1,
        "pages": [{
            "pageIndex": 0,
            "width": 64,
            "height": 32,
            "primitives": [
                {"kind": "image", "relId": "rId9", "x": 0, "y": 0, "w": 16, "h": 16}
            ],
            "header": {
                "rId": "rId7",
                "kind": "header",
                "y": 0,
                "height": 16,
                "primitives": [
                    {"kind": "image", "relId": "rId9", "x": 32, "y": 0, "w": 16, "h": 16}
                ]
            }
        }]
    }))
    .unwrap()
}

fn repeated_image_page(count: usize, rel_id: &str) -> DisplayList {
    page(
        (0..count)
            .map(|index| json!({"kind":"image","relId":rel_id,"x":index,"y":0,"w":16,"h":16}))
            .collect(),
    )
}

/// A note area that leaves `kind` out, which the display list does for
/// footnotes.
fn unnamed_note_area_page() -> DisplayList {
    serde_json::from_value(json!({
        "contractVersion": 1,
        "pages": [{
            "pageIndex": 0,
            "width": 64,
            "height": 32,
            "primitives": [],
            "noteAreas": [{
                "y": 0,
                "height": 16,
                "primitives": [
                    {"kind": "image", "relId": "rId9", "x": 0, "y": 0, "w": 16, "h": 16}
                ]
            }]
        }]
    }))
    .unwrap()
}

fn embedded_image_page() -> DisplayList {
    page(vec![json!({
        "kind": "image",
        "relId": RED_PNG_DATA_URL,
        "x": 0,
        "y": 0,
        "w": 32,
        "h": 32
    })])
}

fn text_page() -> DisplayList {
    page(vec![json!({
        "kind": "text",
        "text": "Ao",
        "x": 2,
        "baselineY": 20,
        "width": 24,
        "font": "400 16px Carlito, sans-serif",
        "color": "#101010"
    })])
}

/// Latin and Hebrew in one run, so the chain resolves a glyph per face.
fn mixed_script_page() -> DisplayList {
    sized_page(
        96,
        32,
        vec![json!({
            "kind": "text",
            "text": "A\u{05d0}o\u{05d1}",
            "x": 2,
            "baselineY": 20,
            "width": 90,
            "font": "400 16px Carlito, sans-serif",
            "color": "#101010"
        })],
    )
}

fn decode(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .expect("png header");
    let mut pixels = vec![0_u8; reader.output_buffer_size().expect("buffer size")];
    let info = reader.next_frame(&mut pixels).expect("png frame");
    assert_eq!(info.color_type, png::ColorType::Rgba);
    pixels.truncate(info.buffer_size());
    (info.width, info.height, pixels)
}

fn pixel(width: u32, pixels: &[u8], x: u32, y: u32) -> [u8; 4] {
    let start = ((y * width + x) * 4) as usize;
    pixels[start..start + 4].try_into().expect("rgba pixel")
}

/// The fill of the placeholder drawn in the frame of a picture that cannot be drawn.
const PLACEHOLDER_FILL: [u8; 4] = [242, 242, 242, 255];

#[test]
fn renders_an_embedded_image_from_its_data_url_without_an_image_map() {
    let document = document();
    let rendered = document
        .render_display_list_png(&embedded_image_page(), 0)
        .unwrap();
    assert_eq!(rendered.skipped_images, 0);
    assert_eq!(&rendered.bytes[..8], PNG_MAGIC);
    let (width, height, pixels) = decode(&rendered.bytes);
    assert_eq!((width, height), (64, 32));
    assert_eq!(pixel(width, &pixels, 16, 16), [255, 0, 0, 255]);
    assert_eq!(pixel(width, &pixels, 48, 16), [255, 255, 255, 255]);
}

#[test]
fn renders_text_only_once_its_family_is_registered() {
    let mut document = document();
    let strict = betteroffice_docx::RenderOptions {
        fonts: betteroffice_docx::FontPolicy::Strict,
        ..Default::default()
    };
    let error = document
        .render_display_list_png_with_options(&text_page(), 0, &strict)
        .unwrap_err();
    assert_eq!(error.to_string(), "missing font chain for `carlito|0|0`");
    let fallback = document.render_display_list_png(&text_page(), 0).unwrap();
    assert_eq!(fallback.substitutions.len(), 1);
    assert_eq!(fallback.substitutions[0].requested, "Carlito");

    let id = document
        .register_font("Carlito", false, false, CARLITO)
        .unwrap();
    assert_eq!(id, 0);
    let rendered = document.render_display_list_png(&text_page(), 0).unwrap();
    assert_eq!(&rendered.bytes[..8], PNG_MAGIC);
    let (_, _, pixels) = decode(&rendered.bytes);
    let (quads, _) = pixels.as_chunks::<4>();
    let painted = quads.iter().filter(|p| **p != [255, 255, 255, 255]).count();
    assert!(painted > 0, "no glyphs were painted");
}

#[test]
fn docx_bold_with_only_a_regular_face_adds_ink_without_moving_glyphs() {
    use std::collections::BTreeMap;

    use docx_edit::layout_request::{measurement, region_layout_request};
    use docx_layout::display_list::{GlyphRunPrimitive, Primitive};

    let mut fonts = ooxml_text::FontStore::new();
    let face = fonts.register_slice(CARLITO).unwrap().to_u32();
    let chains = BTreeMap::from([
        ("carlito|0|0".to_owned(), vec![face]),
        ("carlito|1|0".to_owned(), vec![face]),
    ]);
    let mut render = |bold: &str| {
        let bytes = docx_with_body(&format!(
            r#"<w:p w14:paraId="11111111"><w:r><w:rPr>
                <w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/>{bold}<w:sz w:val="60"/>
            </w:rPr><w:t>HHHHHH</w:t></w:r></w:p>
            <w:sectPr><w:pgSz w:w="4800" w:h="2700"/>
                <w:pgMar w:top="360" w:right="360" w:bottom="360" w:left="360"
                    w:header="0" w:footer="0" w:gutter="0"/>
            </w:sectPr>"#
        ));
        let (parsed, parts, depth, _) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
            &bytes,
            docx_parse::S9ParseOptions {
                detect_variables: false,
                source_ordinals: true,
                ..Default::default()
            },
            &docx_parse::ParseLimits::default(),
            |_| None,
        )
        .unwrap();
        let package = serde_json::to_value(&parsed.document.package).unwrap();
        let mut request = region_layout_request(&package, 24.0);
        request["measurement"] = measurement(&package);
        request["measurement"]["fontChains"] = json!(&chains);
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth).unwrap();
        let (display, unreadable) = docx_layout::with_measure_font_store(&mut fonts, || {
            engine
                .layout_document_with_regions_retained(&request.to_string())
                .unwrap();
            engine.retained_page_display_list(&chains, 0).unwrap()
        });
        assert!(unreadable.is_empty());
        assert_eq!(display.pages.len(), 1);

        let mut document = open_test_document(&bytes);
        assert_eq!(
            document
                .register_font("Carlito", false, false, CARLITO)
                .unwrap(),
            face
        );
        let page = document.render_display_list_png(&display, 0).unwrap();
        let found: Vec<_> = display.pages[0]
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::GlyphRun(run) => Some((run.font_id, run.text.clone())),
                _ => None,
            })
            .collect();
        let runs: Vec<_> = display
            .pages
            .into_iter()
            .flat_map(|page| page.primitives)
            .filter_map(|primitive| match primitive {
                Primitive::GlyphRun(run) if run.font_id == face => Some(run),
                _ => None,
            })
            .collect();
        assert!(!runs.is_empty(), "no Carlito glyph runs among {found:?}");
        (runs, decode(&page.bytes))
    };
    let (plain, (plain_width, plain_height, plain_pixels)) = render("");
    let (bold, (bold_width, bold_height, bold_pixels)) = render("<w:b/>");

    assert_eq!((bold_width, bold_height), (plain_width, plain_height));
    let ink_pixels = |pixels: &[u8]| {
        let (rgba, _) = pixels.as_chunks::<4>();
        rgba.iter()
            .filter(|pixel| **pixel != [255, 255, 255, 255])
            .count()
    };
    let plain_ink = ink_pixels(&plain_pixels);
    let bold_ink = ink_pixels(&bold_pixels);
    assert!(plain_ink > 0, "the plain page has no text ink");
    assert!(
        bold_ink > plain_ink,
        "bold page has {bold_ink} ink pixels, plain page has {plain_ink}"
    );
    assert!(
        bold_pixels != plain_pixels,
        "the page images have identical pixels"
    );

    let glyph_geometry = |runs: &[GlyphRunPrimitive]| {
        runs.iter()
            .flat_map(|run| &run.glyphs)
            .map(|glyph| (glyph.id, glyph.x, glyph.y, glyph.advance))
            .collect::<Vec<_>>()
    };
    let plain_glyphs = glyph_geometry(&plain);
    assert!(!plain_glyphs.is_empty());
    assert_eq!(glyph_geometry(&bold), plain_glyphs);
    for (runs, expected) in [(plain, false), (bold, true)] {
        for run in runs {
            let value = serde_json::to_value(run).unwrap();
            assert_eq!(value["syntheticBold"].as_bool().unwrap_or(false), expected);
        }
    }
}

#[test]
fn docx_italic_with_only_an_upright_face_shears_glyphs_without_moving_advances() {
    use std::collections::BTreeMap;

    use docx_edit::layout_request::{measurement, region_layout_request};
    use docx_layout::display_list::{GlyphRunPrimitive, Primitive};

    let mut fonts = ooxml_text::FontStore::new();
    let face = fonts.register_slice(CARLITO).unwrap().to_u32();
    let chains = BTreeMap::from([
        ("carlito|0|0".to_owned(), vec![face]),
        ("carlito|0|1".to_owned(), vec![face]),
    ]);
    let mut render = |italic: &str| {
        let bytes = docx_with_body(&format!(
            r#"<w:p w14:paraId="11111111"><w:r><w:rPr>
                <w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/>{italic}<w:sz w:val="60"/>
            </w:rPr><w:t>HHHHHH</w:t></w:r></w:p>
            <w:sectPr><w:pgSz w:w="4800" w:h="2700"/>
                <w:pgMar w:top="360" w:right="360" w:bottom="360" w:left="360"
                    w:header="0" w:footer="0" w:gutter="0"/>
            </w:sectPr>"#
        ));
        let (parsed, parts, depth, _) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
            &bytes,
            docx_parse::S9ParseOptions {
                detect_variables: false,
                source_ordinals: true,
                ..Default::default()
            },
            &docx_parse::ParseLimits::default(),
            |_| None,
        )
        .unwrap();
        let package = serde_json::to_value(&parsed.document.package).unwrap();
        let mut request = region_layout_request(&package, 24.0);
        request["measurement"] = measurement(&package);
        request["measurement"]["fontChains"] = json!(&chains);
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth).unwrap();
        let (display, unreadable) = docx_layout::with_measure_font_store(&mut fonts, || {
            engine
                .layout_document_with_regions_retained(&request.to_string())
                .unwrap();
            engine.retained_page_display_list(&chains, 0).unwrap()
        });
        assert!(unreadable.is_empty());
        assert_eq!(display.pages.len(), 1);

        let mut document = open_test_document(&bytes);
        assert_eq!(
            document
                .register_font("Carlito", false, false, CARLITO)
                .unwrap(),
            face
        );
        let page = document.render_display_list_png(&display, 0).unwrap();
        let runs: Vec<_> = display
            .pages
            .into_iter()
            .flat_map(|page| page.primitives)
            .filter_map(|primitive| match primitive {
                Primitive::GlyphRun(run) if run.font_id == face => Some(run),
                _ => None,
            })
            .collect();
        assert!(!runs.is_empty());
        (runs, decode(&page.bytes))
    };
    let (plain, (plain_width, plain_height, plain_pixels)) = render("");
    let (italic, (italic_width, italic_height, italic_pixels)) = render("<w:i/>");

    assert_eq!((italic_width, italic_height), (plain_width, plain_height));
    let right_ink_edge = |width: u32, pixels: &[u8]| {
        let (rgba, _) = pixels.as_chunks::<4>();
        rgba.iter()
            .enumerate()
            .filter(|(_, pixel)| **pixel != [255, 255, 255, 255])
            .map(|(index, _)| index as u32 % width)
            .max()
            .expect("rendered ink")
    };
    assert!(italic_pixels != plain_pixels);
    assert!(
        right_ink_edge(italic_width, &italic_pixels) > right_ink_edge(plain_width, &plain_pixels),
        "sheared italic ink extends further right than upright ink"
    );

    let glyph_geometry = |runs: &[GlyphRunPrimitive]| {
        runs.iter()
            .flat_map(|run| &run.glyphs)
            .map(|glyph| (glyph.id, glyph.x, glyph.y, glyph.advance))
            .collect::<Vec<_>>()
    };
    let plain_glyphs = glyph_geometry(&plain);
    assert!(!plain_glyphs.is_empty());
    assert_eq!(glyph_geometry(&italic), plain_glyphs);
    for (runs, expected) in [(plain, false), (italic, true)] {
        for run in runs {
            let value = serde_json::to_value(run).unwrap();
            assert_eq!(
                value["syntheticItalic"].as_bool().unwrap_or(false),
                expected
            );
        }
    }
}

/// The glyph cache outlives every page and keys on font id, so a face
/// registered mid-export must take a new id rather than renumber the outlines
/// already cached under the old ones. A document whose cache was warmed before
/// the registration has to paint what one that registered both faces up front
/// paints.
#[test]
fn a_face_registered_between_pages_leaves_the_cached_outlines_alone() {
    let mut warmed = document();
    assert_eq!(
        warmed
            .register_font("Carlito", false, false, CARLITO)
            .unwrap(),
        0
    );
    let latin = warmed
        .render_display_list_png(&text_page(), 0)
        .unwrap()
        .bytes;
    assert_eq!(
        warmed
            .register_font("Carlito", false, false, SMALL_FONT)
            .unwrap(),
        1
    );

    let mut cold = document();
    cold.register_font("Carlito", false, false, CARLITO)
        .unwrap();
    cold.register_font("Carlito", false, false, SMALL_FONT)
        .unwrap();

    let page = mixed_script_page();
    assert_eq!(
        warmed.render_display_list_png(&page, 0).unwrap().bytes,
        cold.render_display_list_png(&page, 0).unwrap().bytes
    );
    assert_eq!(
        warmed
            .render_display_list_png(&text_page(), 0)
            .unwrap()
            .bytes,
        latin
    );
}

/// Font ids are store-local. Two documents registering different faces under
/// one family name must not paint each other's outlines.
#[test]
fn two_documents_sharing_a_family_name_paint_their_own_faces() {
    let mut latin = document();
    latin
        .register_font("Carlito", false, false, CARLITO)
        .unwrap();
    let mut hebrew = document();
    hebrew
        .register_font("Carlito", false, false, SMALL_FONT)
        .unwrap();

    let page = mixed_script_page();
    assert_ne!(
        latin.render_display_list_png(&page, 0).unwrap().bytes,
        hebrew.render_display_list_png(&page, 0).unwrap().bytes
    );
}

#[test]
fn rejects_a_page_ordinal_past_the_end() {
    let error = document()
        .render_display_list_png(&embedded_image_page(), 1)
        .unwrap_err();
    assert_eq!(error.to_string(), "page ordinal 1 is out of range");
}

#[test]
fn an_unresolvable_image_draws_a_placeholder_rather_than_failing_the_page() {
    let document = document();
    let rendered = document
        .render_display_list_png(&shared_relationship_id_page(), 0)
        .unwrap();
    assert_eq!(rendered.skipped_images, 2);
    let (width, _, pixels) = decode(&rendered.bytes);
    assert_eq!(pixel(width, &pixels, 8, 8), PLACEHOLDER_FILL);
    assert_eq!(pixel(width, &pixels, 40, 8), PLACEHOLDER_FILL);
}

#[test]
fn a_registered_image_resolves_per_part_so_a_shared_id_stays_distinct() {
    let mut document = document();
    document
        .register_image(ImageScope::Body, "rId9", RED_PNG)
        .unwrap();
    document
        .register_image(ImageScope::HeaderFooter("rId7"), "rId9", BLUE_PNG)
        .unwrap();
    let rendered = document
        .render_display_list_png(&shared_relationship_id_page(), 0)
        .unwrap();
    assert_eq!(rendered.skipped_images, 0);
    let (width, _, pixels) = decode(&rendered.bytes);
    assert_eq!(pixel(width, &pixels, 8, 8), [255, 0, 0, 255]);
    assert_eq!(pixel(width, &pixels, 40, 8), [0, 0, 255, 255]);
}

#[test]
fn a_registration_does_not_leak_into_another_part() {
    let mut document = document();
    document
        .register_image(ImageScope::HeaderFooter("rId7"), "rId9", BLUE_PNG)
        .unwrap();
    let rendered = document
        .render_display_list_png(&shared_relationship_id_page(), 0)
        .unwrap();
    assert_eq!(rendered.skipped_images, 1);
    let (width, _, pixels) = decode(&rendered.bytes);
    assert_eq!(pixel(width, &pixels, 8, 8), PLACEHOLDER_FILL);
    assert_eq!(pixel(width, &pixels, 40, 8), [0, 0, 255, 255]);
}

#[test]
fn a_note_image_resolves_for_an_area_that_omits_its_kind() {
    let mut document = document();
    document
        .register_image(ImageScope::Notes(NoteKind::Footnote), "rId9", RED_PNG)
        .unwrap();
    let rendered = document
        .render_display_list_png(&unnamed_note_area_page(), 0)
        .unwrap();
    assert_eq!(rendered.skipped_images, 0);
    let (width, _, pixels) = decode(&rendered.bytes);
    assert_eq!(pixel(width, &pixels, 8, 8), [255, 0, 0, 255]);
}

#[test]
fn rejects_an_image_registration_the_backend_could_never_match() {
    let mut document = document();
    let error = document
        .register_image(ImageScope::Body, "", RED_PNG)
        .unwrap_err();
    assert_eq!(error.to_string(), "image relationship id is empty");

    let oversized = vec![0_u8; 32 * 1024 * 1024 + 1];
    let error = document
        .register_image(ImageScope::Body, "rId9", &oversized)
        .unwrap_err();
    assert_eq!(error.to_string(), "image exceeds 33554432 bytes");

    for index in 0..256 {
        document
            .register_image(ImageScope::Body, &format!("rId{index}"), RED_PNG)
            .unwrap_or_else(|error| panic!("image {index} was refused: {error}"));
    }
    let error = document
        .register_image(ImageScope::Body, "rIdOneTooMany", RED_PNG)
        .unwrap_err();
    assert_eq!(error.to_string(), "more than 256 images");
}

#[test]
fn rejects_a_page_wider_than_the_per_side_budget() {
    let error = document()
        .render_display_list_png(&sized_page(MAX_PIXMAP_DIM as u64 + 1, 1, vec![]), 0)
        .unwrap_err();
    assert_eq!(
        error.to_string(),
        "requested render is 16385x1px, exceeds the 16384px per-side cap; lower the page dimensions"
    );
}

#[test]
fn rejects_a_page_over_the_area_budget_that_fits_the_per_side_budget() {
    let error = document()
        .render_display_list_png(&sized_page(4096, 4097, vec![]), 0)
        .unwrap_err();
    assert_eq!(
        error.to_string(),
        "requested render is 4096x4097px, exceeds the 16777216-pixel allocation cap; lower the page dimensions"
    );
    const { assert!(4096_u64 * 4097 > MAX_PIXMAP_PIXELS) };
}

/// Ordering probe. Which error wins survives a reorder, so this watches the
/// surface instead: the backend allocates the page before it paints anything,
/// and the budget has to return before that.
#[test]
fn refuses_an_oversized_page_before_the_backend_allocates_its_surface() {
    let document = document();
    for (width, height, message) in [
        (
            u64::from(MAX_PIXMAP_DIM) + 1,
            256,
            "requested render is 16385x256px, exceeds the 16384px per-side cap; lower the page dimensions",
        ),
        (
            4096,
            4097,
            "requested render is 4096x4097px, exceeds the 16777216-pixel allocation cap; lower the page dimensions",
        ),
    ] {
        let page = sized_page(width, height, vec![]);
        let (error, allocated) =
            allocated_by(|| document.render_display_list_png(&page, 0).unwrap_err());
        assert_eq!(error.to_string(), message);
        assert!(
            allocated < 1 << 20,
            "{width}x{height} allocated {allocated} bytes before the budget refused it"
        );
    }
}

/// A reference is 59 bytes of display list and a decode is milliseconds, so
/// repeated references to one image have to cost one decode.
#[test]
fn repeated_references_to_one_image_decode_once() {
    let mut document = document();
    document
        .register_image(ImageScope::Body, "rId9", &solid_png(512, 512))
        .unwrap();
    let list = repeated_image_page(32, "rId9");
    let (rendered, allocated) =
        allocated_by(|| document.render_display_list_png(&list, 0).unwrap());
    assert_eq!(rendered.skipped_images, 0);
    assert!(
        allocated < 4 * 512 * 512 * 4,
        "32 references to one image allocated {allocated} bytes, more than a single decode"
    );
}

#[test]
fn rejects_a_font_over_the_size_budget() {
    let mut document = document();
    let mut oversized = CARLITO.to_vec();
    oversized.resize(32 * 1024 * 1024 + 1, 0);
    let error = document
        .register_font("Carlito", false, false, &oversized)
        .unwrap_err();
    assert_eq!(error.to_string(), "font exceeds 33554432 bytes");
}

fn distinct_face(index: u32) -> Vec<u8> {
    let mut bytes = SMALL_FONT.to_vec();
    bytes.extend_from_slice(&index.to_le_bytes());
    bytes
}

#[test]
fn rejects_more_faces_than_the_budget_allows() {
    let mut document = document();
    for index in 0..256 {
        document
            .register_font(
                &format!("Family{index}"),
                false,
                false,
                &distinct_face(index),
            )
            .unwrap_or_else(|error| panic!("face {index} was refused: {error}"));
    }
    let error = document
        .register_font("OneTooMany", false, false, &distinct_face(256))
        .unwrap_err();
    assert_eq!(error.to_string(), "more than 256 font faces");
    document
        .register_font("Alias", true, false, &distinct_face(9))
        .expect("a face already held is not a new one");
}

#[test]
fn one_face_under_many_families_is_held_once() {
    let mut document = document();
    document
        .register_font("Carlito", false, false, CARLITO)
        .unwrap();
    let (_, allocated) = allocated_by(|| {
        for index in 0..300 {
            document
                .register_font(&format!("Alias{index}"), index % 2 == 1, false, CARLITO)
                .unwrap_or_else(|error| panic!("alias {index} was refused: {error}"));
        }
    });
    assert!(
        allocated < CARLITO.len() as u64,
        "300 aliases allocated {allocated} bytes for a {} byte face",
        CARLITO.len()
    );
}

#[test]
fn rejects_an_empty_family_and_malformed_font_bytes() {
    let mut document = document();
    let error = document
        .register_font("  ", false, false, CARLITO)
        .unwrap_err();
    assert_eq!(error.to_string(), "font family is empty");
    assert!(
        document
            .register_font("Carlito", false, false, b"not a font")
            .is_err()
    );
}

#[test]
fn grouped_picture_skips_only_unsupported_picture_primitive_in_native_png() {
    let sibling = json!({
        "kind": "shape", "x": 32, "y": 0, "w": 32, "h": 32,
        "geometryPath": [{"type": "move", "x": 32, "y": 0},
            {"type": "line", "x": 64, "y": 0}, {"type": "line", "x": 64, "y": 32},
            {"type": "line", "x": 32, "y": 32}, {"type": "close"}], "fill": "#ff0000"
    });
    for src in [Some(RED_PNG_DATA_URL), None] {
        let picture = json!({
            "kind": "shape", "x": 0, "y": 0, "w": 32, "h": 32,
            "geometryPath": [], "fillPaint": {"kind": "picture", "pictureSrc": src, "pictureRelId": "rId7"}
        });
        let rendered = document()
            .render_display_list_png(&page(vec![picture, sibling.clone()]), 0)
            .unwrap();
        let (width, _, pixels) = decode(&rendered.bytes);
        assert_eq!(pixel(width, &pixels, 48, 16), [255, 0, 0, 255]);
        assert_eq!(pixel(width, &pixels, 16, 16), [255, 255, 255, 255]);
    }
}

#[test]
fn page_targets_validate_indexes_and_scale_dimensions() {
    let mut document = document();
    document
        .register_font("Calibri", false, false, CARLITO)
        .unwrap();
    let target = betteroffice_docx::PngTarget { page: 0 };
    let first = document
        .render_png(target, &betteroffice_docx::RenderOptions::default())
        .unwrap();
    let second = document
        .render_png(
            target,
            &betteroffice_docx::RenderOptions {
                scale: 2.0,
                ..Default::default()
            },
        )
        .unwrap();
    let (width, height, _) = decode(&first.bytes);
    let (scaled_width, scaled_height, _) = decode(&second.bytes);
    assert_eq!((scaled_width, scaled_height), (width * 2, height * 2));
    assert!(
        document
            .render_png(
                betteroffice_docx::PngTarget { page: usize::MAX },
                &betteroffice_docx::RenderOptions::default()
            )
            .is_err()
    );
    for scale in [0.0, -1.0, f32::NAN, f32::INFINITY] {
        assert!(
            document
                .render_png(
                    target,
                    &betteroffice_docx::RenderOptions {
                        scale,
                        ..Default::default()
                    }
                )
                .is_err()
        );
    }
}

#[test]
fn png_uses_the_document_theme_accent() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../docx-edit/tests/fixtures/layout-request/theme-accent.docx");
    let bytes = std::fs::read(path).unwrap();
    let mut document = Document::open(&bytes).unwrap();
    document
        .register_font("Calibri", false, false, CARLITO)
        .unwrap();
    document
        .register_font("Calibri", true, false, CARLITO)
        .unwrap();
    let rendered = document
        .render_png(
            betteroffice_docx::PngTarget { page: 0 },
            &betteroffice_docx::RenderOptions::default(),
        )
        .unwrap();
    let (_, _, pixels) = decode(&rendered.bytes);
    let close = |pixel: &[u8], color: [u8; 3]| {
        pixel[..3]
            .iter()
            .zip(color)
            .all(|(&value, target)| value.abs_diff(target) <= 12)
    };
    assert!(
        pixels
            .as_chunks::<4>()
            .0
            .iter()
            .any(|pixel| close(pixel, [255, 0, 0]))
    );
    assert!(
        !pixels
            .as_chunks::<4>()
            .0
            .iter()
            .any(|pixel| close(pixel, [0x44, 0x72, 0xc4]))
    );
}

fn footnoted_docx() -> Vec<u8> {
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let main = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relationships}/officeDocument" Target="word/document.xml"/></Relationships>"#).into_bytes(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relationships}/footnotes" Target="footnotes.xml"/></Relationships>"#).into_bytes(),
        ),
        (
            "word/document.xml".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {main}><w:body><w:p w14:paraId="11111111"><w:r><w:t>Body</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p></w:body></w:document>"#).into_bytes(),
        ),
        (
            "word/footnotes.xml".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {main}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p w14:paraId="22222222"><w:r><w:t>Note</w:t></w:r></w:p></w:footnote></w:footnotes>"#).into_bytes(),
        ),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_document_with_a_footnote_renders_to_png() {
    let options = betteroffice_docx::OpenOptions::default();
    #[cfg(feature = "fonts")]
    let options = betteroffice_docx::OpenOptions {
        font_source: betteroffice_docx::fonts::FontSource::Backstop,
        ..options
    };
    let mut document = Document::open_with_options(&footnoted_docx(), &options).unwrap();
    document
        .register_font("Calibri", false, false, CARLITO)
        .unwrap();
    let page = document
        .render_png(
            betteroffice_docx::PngTarget { page: 0 },
            &betteroffice_docx::RenderOptions::default(),
        )
        .unwrap();
    let (width, height, _) = decode(&page.bytes);
    assert!(width > 0 && height > 0);
}

/// The revision color a tracked insertion's rule is drawn in.
const REVISION_GREEN: [u8; 3] = [0x2e, 0x7d, 0x32];

/// A 4 by 2 inch page whose one paragraph holds `content` that Ada inserted as a tracked change,
/// in 36 pt Calibri.
fn inserted_docx(paragraph_properties: &str, content: &str) -> Vec<u8> {
    docx_with_body(&format!(
        r#"<w:p w14:paraId="11111111">{paragraph_properties}<w:ins w:id="1" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="72"/></w:rPr>{content}</w:r></w:ins></w:p><w:sectPr><w:pgSz w:w="5760" w:h="2880"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>"#
    ))
}

/// The first page of `bytes` through `render_png` at 4x, Carlito standing in for Calibri: the
/// image's width and its pixels.
fn rendered_page(bytes: &[u8]) -> (u32, Vec<[u8; 4]>) {
    let mut document = open_test_document(bytes);
    document
        .register_font("Calibri", false, false, CARLITO)
        .unwrap();
    let options = betteroffice_docx::RenderOptions {
        scale: 4.0,
        ..Default::default()
    };
    let page = document
        .render_png(betteroffice_docx::PngTarget { page: 0 }, &options)
        .unwrap();
    let (width, _, pixels) = decode(&page.bytes);
    (width, pixels.as_chunks::<4>().0.to_vec())
}

fn in_revision_green(pixel: &[u8; 4]) -> bool {
    pixel[..3]
        .iter()
        .zip(REVISION_GREEN)
        .all(|(&value, target)| value.abs_diff(target) <= 10)
}

fn dark(pixel: &[u8; 4]) -> bool {
    pixel[..3].iter().all(|&value| value < 60)
}

#[test]
fn an_inserted_run_renders_in_its_own_color_over_one_dashed_revision_rule() {
    use std::collections::BTreeSet;

    let (width, pixels) = rendered_page(&inserted_docx("", "<w:t>HEH</w:t>"));

    let green: Vec<(u32, u32)> = (0_u32..)
        .zip(&pixels)
        .filter(|(_, pixel)| in_revision_green(pixel))
        .map(|(index, _)| (index % width, index / width))
        .collect();
    let rows: BTreeSet<u32> = green.iter().map(|&(_, y)| y).collect();
    let rule_bottom = *rows.last().expect("nothing drew in the revision color");
    let rule_top = (0..=rule_bottom)
        .rev()
        .take_while(|y| rows.contains(y))
        .last()
        .unwrap();
    let rule_row = (rule_top + rule_bottom) / 2;
    let rule: Vec<u32> = green
        .iter()
        .filter(|&&(_, y)| y == rule_row)
        .map(|&(x, _)| x)
        .collect();
    let (&first, &last) = (rule.first().unwrap(), rule.last().unwrap());
    let widest_gap = rule
        .windows(2)
        .map(|pair| pair[1] - pair[0] - 1)
        .max()
        .unwrap_or(0);
    assert!(
        widest_gap >= 3,
        "the rule from x {first} to {last} is not dashed: widest gap is {widest_gap} px"
    );
    assert!(
        !green.iter().any(|&(_, y)| y < rule_top),
        "the inserted words drew in the revision color"
    );

    let words: Vec<u32> = (0_u32..)
        .zip(&pixels)
        .filter(|(_, pixel)| dark(pixel))
        .map(|(index, _)| (index % width, index / width))
        .filter(|&(_, y)| y < rule_top)
        .map(|(x, _)| x)
        .collect();
    assert!(
        !words.is_empty(),
        "the inserted words drew nothing in their own color"
    );
    assert!(
        words
            .iter()
            .all(|x| (first..=last + widest_gap).contains(x)),
        "the rule from x {first} to {last} does not span the words"
    );
}

#[test]
fn an_inserted_tabs_dot_leader_renders_in_the_runs_own_color() {
    let tabs =
        r#"<w:pPr><w:tabs><w:tab w:val="left" w:leader="dot" w:pos="2880"/></w:tabs></w:pPr>"#;
    let (_, pixels) = rendered_page(&inserted_docx(tabs, "<w:tab/>"));
    assert!(pixels.iter().any(dark), "the leader drew no dark dots");
    assert!(
        !pixels.iter().any(in_revision_green),
        "the leader drew a dot in the revision color"
    );
}
