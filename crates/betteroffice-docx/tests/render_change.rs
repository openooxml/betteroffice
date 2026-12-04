#![cfg(all(
    feature = "raster",
    feature = "fonts-latin",
    feature = "fonts-intl",
    feature = "fonts-cjk"
))]

use betteroffice_docx::structured::Anchor;
use betteroffice_docx::{
    ChangeRef, CompareView, Document, EditRequest, Error, Margin, PngTarget, Rect, RenderAround,
    RenderOptions,
};
use ooxml_raster::{GUTTER, OUTLINE, OUTLINE_WIDTH};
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
    let mut body = String::new();
    for index in 0..PARAGRAPHS {
        let words = if index == SPLIT { 500 } else { 12 };
        body.push_str(&format!(
            r#"<w:p w14:paraId="{}"><w:r><w:t>{}</w:t></w:r></w:p>"#,
            id(index),
            sentence(index, words)
        ));
    }
    body.push_str(r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>"#);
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

#[test]
fn a_batch_side_by_side_is_the_page_before_and_the_page_after() {
    let document = open();
    let saved = document.save().unwrap();
    let areas = document
        .render_change(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &around(EDITED),
            CompareView::SideBySide,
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
        .render_change(
            ChangeRef::Batch(replace(EDITED, REPLACEMENT)),
            &area,
            CompareView::Highlight,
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
        .render_change(
            ChangeRef::Batch(batch),
            &around(EDITED),
            CompareView::SideBySide,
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
        document.render_change(
            ChangeRef::Proposal("p1".into()),
            &around(EDITED),
            CompareView::Highlight
        ),
        Err(Error::UnsupportedChange(_))
    ));
    assert!(matches!(
        document.render_change(
            ChangeRef::Since("older".into()),
            &around(EDITED),
            CompareView::Highlight
        ),
        Err(Error::UnsupportedChange(_))
    ));
    let missing = batch(json!([{
        "op": "replaceText",
        "target": { "kind": "paragraph", "story": "body", "paraId": "DEADBEEF" },
        "text": "x",
    }]));
    assert!(matches!(
        document.render_change(
            ChangeRef::Batch(missing),
            &around(EDITED),
            CompareView::Highlight
        ),
        Err(Error::ChangeRefused(_))
    ));
}
