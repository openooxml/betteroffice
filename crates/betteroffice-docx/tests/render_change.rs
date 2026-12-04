#![cfg(all(
    feature = "raster",
    feature = "fonts-latin",
    feature = "fonts-intl",
    feature = "fonts-cjk"
))]

use betteroffice_docx::structured::Anchor;
use betteroffice_docx::{
    ChangeRef, CompareOptions, CompareView, Compared, Document, EditRequest, Error, Margin,
    PixelRect, PngTarget, Rect, RenderAround, RenderOptions,
};
use ooxml_raster::{CAPTION, FRAME, GUTTER, OUTLINE, OUTLINE_WIDTH};
use serde_json::json;

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
const PARAGRAPHS: usize = 36;
const SPLIT: usize = 16;

fn id(index: usize) -> String {
    format!("{:08X}", 0x1000_0000 + index)
}

fn sentence(index: usize, words: usize) -> String {
    let body: Vec<String> = (0..words)
        .map(|word| format!("word{index}x{word}"))
        .collect();
    body.join(" ")
}

fn fixture() -> Vec<u8> {
    fixture_with_margin(1440)
}

fn fixture_with_margin(left: u32) -> Vec<u8> {
    let mut body = String::new();
    for index in 0..PARAGRAPHS {
        let words = if index == SPLIT { 500 } else { 12 };
        body.push_str(&format!(
            r#"<w:p w14:paraId="{}"><w:r><w:t>{}</w:t></w:r></w:p>"#,
            id(index),
            sentence(index, words)
        ));
    }
    body.push_str(&format!(r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="{left}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>"#));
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

fn open() -> Document {
    let mut document = Document::open(&fixture()).unwrap();
    for bold in [false, true] {
        document
            .register_font("Calibri", bold, false, CARLITO)
            .unwrap();
    }
    document
}

fn paragraph(index: usize) -> Anchor {
    Anchor::Paragraph {
        story: "body".to_owned(),
        para_id: id(index),
    }
}

fn around(index: usize) -> RenderAround {
    RenderAround {
        anchor: paragraph(index),
        margin: Margin::Lines(2.0),
        scale: 1.0,
        max_width: None,
        max_height: None,
    }
}

fn batch(steps: serde_json::Value) -> EditRequest {
    serde_json::from_value(json!({ "expectVersion": "opened", "steps": steps })).unwrap()
}

fn replace(index: usize, text: &str) -> EditRequest {
    batch(json!([{
        "op": "replaceText",
        "target": { "kind": "paragraph", "story": "body", "paraId": id(index) },
        "text": text,
    }]))
}

fn decode(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width, info.height, pixels)
}

fn cut(page: &[u8], bounds: &Rect, scale: f32) -> (u32, u32, Vec<u8>) {
    let (width, _, pixels) = decode(page);
    let scale = f64::from(scale);
    let (x, y) = ((bounds.x * scale).round(), (bounds.y * scale).round());
    let (w, h) = (
        (bounds.width * scale).round() as usize,
        (bounds.height * scale).round() as usize,
    );
    let mut out = Vec::new();
    for row in 0..h {
        let start = ((y as usize + row) * width as usize + x as usize) * 4;
        out.extend_from_slice(&pixels[start..start + w * 4]);
    }
    (w as u32, h as u32, out)
}

fn half(image: &(u32, u32, Vec<u8>), from: u32, to: u32) -> (u32, u32, Vec<u8>) {
    let mut out = Vec::new();
    for row in 0..image.1 as usize {
        let start = (row * image.0 as usize + from as usize) * 4;
        out.extend_from_slice(&image.2[start..start + (to - from) as usize * 4]);
    }
    (to - from, image.1, out)
}

fn page_cut(document: &Document, bounds: &Rect) -> (u32, u32, Vec<u8>) {
    let page = document
        .render_png(PngTarget { page: 0 }, &RenderOptions { scale: 1.0 })
        .unwrap();
    cut(&page.bytes, bounds, 1.0)
}

const EDITED: usize = 8;
const REPLACEMENT: &str = "A reviewed sentence that replaces the old one";

const FILL: [u8; 4] = [224, 224, 224, 255];

fn region(image: &(u32, u32, Vec<u8>), at: PixelRect) -> Vec<[u8; 4]> {
    let mut out = Vec::new();
    for y in at.y..at.y + at.height {
        let start = (y * image.0 + at.x) as usize * 4;
        out.extend_from_slice(
            image.2[start..start + at.width as usize * 4]
                .as_chunks::<4>()
                .0,
        );
    }
    out
}

fn pixels(image: &(u32, u32, Vec<u8>)) -> Vec<[u8; 4]> {
    image.2.as_chunks::<4>().0.to_vec()
}

fn check_options(
    composed: &[u8],
    compared: Compared,
    before: &(u32, u32, Vec<u8>),
    after: &(u32, u32, Vec<u8>),
    options: &CompareOptions,
) {
    let image = decode(composed);
    let first = compared.before.unwrap_or(compared.after);
    assert_eq!(first.x > 0, options.borders);
    let edge = first.x;
    assert_eq!(first.y > edge, options.labels);
    let band = first.y - edge;

    let before_at = compared.before.unwrap();
    assert_eq!((before_at.width, before_at.height), (before.0, before.1));
    assert_eq!(region(&image, before_at), pixels(before));

    assert_eq!(
        (compared.after.width, compared.after.height),
        (after.0, after.1)
    );
    let mut outlined = 0;
    for (shown, plain) in region(&image, compared.after).iter().zip(pixels(after)) {
        if *shown != plain {
            assert_eq!(*shown, OUTLINE);
            outlined += 1;
        }
    }
    assert_eq!(outlined > 0, options.changes);

    for half in [before_at, compared.after] {
        let (left, top) = (half.x - edge, half.y - edge - band);
        let (width, height) = (half.width + 2 * edge, half.height + 2 * edge);
        let mut captions = 0;
        for y in top..top + band {
            for x in left..left + width {
                let at = (y * image.0 + x) as usize * 4;
                let pixel: [u8; 4] = image.2[at..at + 4].try_into().unwrap();
                if pixel == CAPTION {
                    captions += 1;
                } else {
                    assert_eq!(pixel, FILL, "band pixel at ({x}, {y})");
                }
            }
        }
        assert_eq!(captions > 0, options.labels);
        if options.borders {
            for y in top + band..top + band + height {
                for x in left..left + width {
                    let inside = x >= half.x
                        && x < half.x + half.width
                        && y >= half.y
                        && y < half.y + half.height;
                    if !inside {
                        let at = (y * image.0 + x) as usize * 4;
                        assert_eq!(image.2[at..at + 4], FRAME, "frame pixel at ({x}, {y})");
                    }
                }
            }
        }
    }
}

fn every_option() -> Vec<CompareOptions> {
    (0..8u8)
        .map(|bits| CompareOptions {
            labels: bits & 1 != 0,
            borders: bits & 2 != 0,
            changes: bits & 4 != 0,
        })
        .collect()
}

#[test]
fn a_batch_side_by_side_is_the_page_before_and_the_page_after() {
    let document = open();
    let saved = document.save().unwrap();
    let areas = document
        .render_change_with(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &around(EDITED),
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    assert_eq!(areas.len(), 1);
    assert_eq!(document.save().unwrap(), saved);
    let joined = decode(&areas[0].png);
    let bounds = areas[0].bounds;
    let side = (joined.0 - GUTTER) / 2;
    assert_eq!(joined.0, 2 * side + GUTTER);

    assert_eq!(half(&joined, 0, side), page_cut(&document, &bounds));
    let mut applied = open();
    applied
        .replace_paragraph_text(&id(EDITED), REPLACEMENT)
        .unwrap();
    assert_eq!(
        half(&joined, side + GUTTER, joined.0),
        page_cut(&applied, &bounds)
    );
    assert_ne!(page_cut(&document, &bounds), page_cut(&applied, &bounds));
}

#[test]
fn a_highlight_outlines_only_what_the_batch_changed() {
    let document = open();
    let mut applied = open();
    applied
        .replace_paragraph_text(&id(EDITED), REPLACEMENT)
        .unwrap();
    let before = document.locate(&paragraph(EDITED)).unwrap()[0].bounds;
    let after = applied.locate(&paragraph(EDITED)).unwrap()[0].bounds;
    let area = RenderAround {
        margin: Margin::Px(4000.0),
        ..around(EDITED)
    };
    let areas = document
        .render_change_with(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &area,
            CompareView::Highlight,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    let highlighted = decode(&areas[0].png);
    let plain = page_cut(&applied, &areas[0].bounds);
    assert_eq!((highlighted.0, highlighted.1), (plain.0, plain.1));

    let (left, top) = (before.x.min(after.x), before.y.min(after.y));
    let right = (before.x + before.width).max(after.x + after.width);
    let bottom = (before.y + before.height).max(after.y + after.height);
    let grow = f64::from(OUTLINE_WIDTH) + 1.0;
    let mut outlined = 0;
    for (index, (marked, original)) in highlighted
        .2
        .as_chunks::<4>()
        .0
        .iter()
        .zip(plain.2.as_chunks::<4>().0.iter())
        .enumerate()
    {
        if marked == original {
            continue;
        }
        outlined += 1;
        assert_eq!(*marked, OUTLINE);
        let (x, y) = (
            (index % highlighted.0 as usize) as f64,
            (index / highlighted.0 as usize) as f64,
        );
        assert!(
            x >= left - grow && x <= right + grow && y >= top - grow && y <= bottom + grow,
            "an outline pixel at ({x}, {y}) lies away from the edited paragraph"
        );
    }
    assert!(outlined > 0);
}

#[test]
fn an_anchor_the_batch_removes_shows_blank_after() {
    let document = open();
    let batch = batch(json!([{
        "op": "deleteParagraphs",
        "story": "body",
        "firstParaId": id(EDITED),
        "lastParaId": id(EDITED),
    }]));
    let areas = document
        .render_change_with(
            ChangeRef::Batch(batch),
            &around(EDITED),
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    assert_eq!(areas.len(), 1);
    let joined = decode(&areas[0].png);
    let side = (joined.0 - GUTTER) / 2;
    let after = half(&joined, side + GUTTER, joined.0);
    assert!(
        after
            .2
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| *pixel == [224, 224, 224, 255])
    );
    assert_ne!(half(&joined, 0, side).2, after.2);
}

#[test]
fn what_cannot_be_rendered_is_a_typed_error() {
    let document = open();
    assert!(matches!(
        document.render_change_with(
            ChangeRef::Proposal("p1".into()),
            &around(EDITED),
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::UnsupportedChange(_))
    ));
    assert!(matches!(
        document.render_change_with(
            ChangeRef::Since("older".into()),
            &around(EDITED),
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::UnsupportedChange(_))
    ));
    let missing = batch(json!([{
        "op": "replaceText",
        "target": { "kind": "paragraph", "story": "body", "paraId": "DEADBEEF" },
        "text": "x",
    }]));
    assert!(matches!(
        document.render_change_with(
            ChangeRef::Batch(missing),
            &around(EDITED),
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::ChangeRefused(_))
    ));
}

#[test]
fn every_option_toggles_on_its_own_in_both_views() {
    let document = open();
    let request = around(EDITED);
    let mut composed = Vec::new();
    for view in [CompareView::SideBySide, CompareView::Stacked] {
        for options in every_option() {
            let areas = document
                .render_change_with(
                    ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
                    &request,
                    view,
                    &options,
                )
                .unwrap();
            assert_eq!(areas.len(), 1);
            composed.push((
                areas[0].png.clone(),
                areas[0].compared.unwrap(),
                areas[0].bounds,
                options,
            ));
        }
    }
    let mut applied = open();
    applied
        .replace_paragraph_text(&id(EDITED), REPLACEMENT)
        .unwrap();
    for (png, compared, bounds, options) in composed {
        check_options(
            &png,
            compared,
            &page_cut(&document, &bounds),
            &page_cut(&applied, &bounds),
            &options,
        );
    }
}

#[test]
fn the_default_views_caption_frame_and_outline_each_half() {
    let document = open();
    let request = around(EDITED);
    let areas = document
        .render_change(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &request,
            CompareView::SideBySide,
        )
        .unwrap();
    let explicit = document
        .render_change_with(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &request,
            CompareView::SideBySide,
            &CompareOptions::default(),
        )
        .unwrap();
    assert_eq!(areas[0].png, explicit[0].png);
    let compared = areas[0].compared.unwrap();
    assert!(compared.before.is_some());
    assert!(compared.after.y > 0);

    let highlight = document
        .render_change(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &request,
            CompareView::Highlight,
        )
        .unwrap();
    let marked = highlight[0].compared.unwrap();
    assert_eq!(marked.before, None);
    let mut applied = open();
    applied
        .replace_paragraph_text(&id(EDITED), REPLACEMENT)
        .unwrap();
    let after = page_cut(&applied, &highlight[0].bounds);
    let image = decode(&highlight[0].png);
    assert!(marked.after.y > marked.after.x && marked.after.x > 0);
    let outlined = region(&image, marked.after)
        .iter()
        .zip(pixels(&after))
        .filter(|(shown, plain)| *shown != plain)
        .inspect(|(shown, _)| assert_eq!(**shown, OUTLINE))
        .count();
    assert!(outlined > 0);
    let band = &image.2[..marked.after.y as usize * image.0 as usize * 4];
    assert!(band.as_chunks::<4>().0.contains(&CAPTION));
}

#[test]
fn a_side_the_batch_removes_is_blank_and_marked_changed() {
    let document = open();
    let batch = batch(json!([{
        "op": "deleteParagraphs",
        "story": "body",
        "firstParaId": id(EDITED),
        "lastParaId": id(EDITED),
    }]));
    let areas = document
        .render_change(
            ChangeRef::Batch(batch),
            &around(EDITED),
            CompareView::Stacked,
        )
        .unwrap();
    let compared = areas[0].compared.unwrap();
    let image = decode(&areas[0].png);
    let blank = region(&image, compared.after);
    assert!(
        blank
            .iter()
            .all(|pixel| *pixel == FILL || *pixel == OUTLINE)
    );
    assert!(blank.contains(&OUTLINE));
}

#[test]
fn a_batch_that_sets_the_margins_lays_the_after_side_out_with_them() {
    let document = open();
    let areas = document
        .render_change_with(
            ChangeRef::Batch(batch(json!([{
                "op": "setSectionProperties",
                "section": "final",
                "properties": { "margins": { "left": 4320 } },
            }]))),
            &around(EDITED),
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    let joined = decode(&areas[0].png);
    let bounds = areas[0].bounds;
    let side = (joined.0 - GUTTER) / 2;
    assert_eq!(half(&joined, 0, side), page_cut(&document, &bounds));
    let mut narrower = Document::open(&fixture_with_margin(4320)).unwrap();
    for bold in [false, true] {
        narrower
            .register_font("Calibri", bold, false, CARLITO)
            .unwrap();
    }
    assert_ne!(page_cut(&document, &bounds), page_cut(&narrower, &bounds));
    assert_eq!(
        half(&joined, side + GUTTER, joined.0),
        page_cut(&narrower, &bounds)
    );
}

#[test]
fn a_batch_that_breaks_the_section_moves_the_anchor_to_the_next_page() {
    let document = open();
    let areas = document
        .render_change_with(
            ChangeRef::Batch(batch(json!([{
                "op": "insertSectionBreakAfter",
                "target": { "story": "body", "paraId": id(EDITED - 1) },
                "kind": "nextPage",
            }]))),
            &around(EDITED),
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    assert_eq!(
        areas.iter().map(|area| area.page).collect::<Vec<_>>(),
        [Some(0), Some(1)]
    );
}
