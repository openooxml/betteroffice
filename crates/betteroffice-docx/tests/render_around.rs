#![cfg(all(
    feature = "raster",
    feature = "fonts-latin",
    feature = "fonts-intl",
    feature = "fonts-cjk"
))]

use betteroffice_docx::structured::Anchor;
use betteroffice_docx::{Document, Margin, PageRect, PngTarget, Rect, RenderAround, RenderOptions};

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

fn inside(outer: &Rect, inner: &Rect) -> bool {
    let slack = 1e-6;
    inner.x >= outer.x - slack
        && inner.y >= outer.y - slack
        && inner.x + inner.width <= outer.x + outer.width + slack
        && inner.y + inner.height <= outer.y + outer.height + slack
}

fn has_ink(page: &[u8], bounds: &Rect) -> bool {
    let (width, height, pixels) = decode(page);
    let (x0, x1) = (bounds.x as u32, (bounds.x + bounds.width).ceil() as u32);
    let (y0, y1) = (bounds.y as u32, (bounds.y + bounds.height).ceil() as u32);
    (y0..y1.min(height)).any(|y| {
        (x0..x1.min(width)).any(|x| {
            let at = (y * width + x) as usize * 4;
            pixels[at..at + 3].iter().any(|channel| *channel < 128)
        })
    })
}

fn locate_all(document: &Document) -> Vec<Vec<PageRect>> {
    (0..PARAGRAPHS)
        .map(|index| document.locate(&paragraph(index)).unwrap())
        .collect()
}

#[test]
fn locate_agrees_with_the_pages_render_png_paints() {
    let document = open();
    let located = locate_all(&document);
    let mut last_page = 0;
    for (index, hits) in located.iter().enumerate() {
        assert!(!hits.is_empty(), "paragraph {index} has no page");
        for hit in hits {
            assert!(hit.page >= last_page, "paragraph {index} went backwards");
            last_page = hit.page;
            let page = document
                .render_png(
                    PngTarget {
                        page: hit.page as usize,
                    },
                    &RenderOptions {
                        scale: 1.0,
                        ..RenderOptions::default()
                    },
                )
                .unwrap();
            assert!(
                has_ink(&page.bytes, &hit.bounds),
                "paragraph {index} paints nothing on page {}",
                hit.page
            );
        }
    }
    assert!(last_page >= 1, "the fixture must paginate");
    assert!(
        document
            .render_png(
                PngTarget {
                    page: last_page as usize + 1
                },
                &RenderOptions::default()
            )
            .is_err()
    );
}

#[test]
fn a_mid_page_crop_is_the_cut_of_the_full_page() {
    let document = open();
    let located = locate_all(&document);
    let index = (1..SPLIT)
        .find(|index| located[*index].len() == 1 && located[*index][0].page == 0 && *index > 5)
        .expect("a single-page paragraph in the middle of page one");
    let scale = 1.5;
    let areas = document
        .render_around(&RenderAround {
            anchor: paragraph(index),
            margin: Margin::Lines(2.0),
            scale,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert_eq!(areas.len(), 1);
    let area = &areas[0];
    assert_eq!(area.page, Some(0));
    assert_eq!(area.scale, scale);
    assert!(!area.anchor_bounds.is_empty());
    for rect in &area.anchor_bounds {
        assert!(inside(&area.bounds, rect));
    }
    assert!(inside(&area.bounds, &located[index][0].bounds));
    assert!(area.bounds.height > located[index][0].bounds.height + 20.0);

    let full = document
        .render_png(
            PngTarget { page: 0 },
            &RenderOptions {
                scale,
                ..RenderOptions::default()
            },
        )
        .unwrap();
    let expected = cut(&full.bytes, &area.bounds, scale);
    assert_eq!(decode(&area.png), expected);
}

#[test]
fn a_size_limit_lowers_the_scale_and_still_cuts_the_page() {
    let document = open();
    let areas = document
        .render_around(&RenderAround {
            anchor: paragraph(10),
            margin: Margin::Px(10.0),
            scale: 4.0,
            max_width: Some(300),
            max_height: Some(200),
        })
        .unwrap();
    let area = &areas[0];
    let (width, height, _) = decode(&area.png);
    assert!(width <= 300 && height <= 200);
    assert!(area.scale < 4.0);
    let full = document
        .render_png(
            PngTarget { page: 0 },
            &RenderOptions {
                scale: area.scale,
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert_eq!(
        decode(&area.png),
        cut(&full.bytes, &area.bounds, area.scale)
    );
}

#[test]
fn a_paragraph_split_by_a_page_break_returns_two_areas() {
    let document = open();
    let located = document.locate(&paragraph(SPLIT)).unwrap();
    assert!(located.len() >= 2, "the long paragraph must span pages");
    let areas = document
        .render_around(&RenderAround {
            anchor: paragraph(SPLIT),
            margin: Margin::Px(8.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert_eq!(areas.len(), located.len());
    for (area, hit) in areas.iter().zip(&located) {
        assert_eq!(area.page, Some(hit.page));
        let full = document
            .render_png(
                PngTarget {
                    page: hit.page as usize,
                },
                &RenderOptions::default(),
            )
            .unwrap();
        assert_eq!(decode(&area.png), cut(&full.bytes, &area.bounds, 1.0));
    }
}

#[test]
fn an_edited_document_locates_through_the_saved_bytes() {
    let mut document = open();
    document
        .replace_paragraph_text(&id(2), "Edited paragraph")
        .unwrap();
    let hits = document.locate(&paragraph(2)).unwrap();
    assert_eq!(hits.len(), 1);
    let area = document
        .render_around(&RenderAround {
            anchor: paragraph(2),
            margin: Margin::Px(0.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert_eq!(area.len(), 1);
    assert!(
        document
            .locate(&Anchor::Paragraph {
                story: "body".to_owned(),
                para_id: "missing".to_owned()
            })
            .is_err()
    );
}

fn range(from: (usize, u32), to: (usize, u32)) -> Anchor {
    serde_json::from_value(serde_json::json!({
        "kind": "range",
        "story": "body",
        "start": {"paraId": id(from.0), "offset": from.1},
        "end": {"paraId": id(to.0), "offset": to.1},
        "view": "accepted",
    }))
    .unwrap()
}

#[test]
fn a_short_range_stays_on_the_pages_it_covers() {
    let document = open();
    let whole = document.locate(&paragraph(SPLIT)).unwrap();
    assert!(whole.len() >= 2);
    let head = document.locate(&range((SPLIT, 0), (SPLIT, 5))).unwrap();
    assert_eq!(head.len(), 1);
    assert_eq!(head[0].page, whole[0].page);
    let length = sentence(SPLIT, 500).len() as u32;
    let tail = document
        .locate(&range((SPLIT, length - 5), (SPLIT, length)))
        .unwrap();
    assert_eq!(tail.len(), 1);
    assert_eq!(tail[0].page, whole.last().unwrap().page);
    let neighbour = document
        .locate(&range((SPLIT - 1, 0), (SPLIT - 1, 4)))
        .unwrap();
    assert_eq!(neighbour.len(), 1);
    assert!(neighbour[0].page <= whole[0].page);
}

#[test]
fn a_range_inside_a_multiline_run_covers_only_its_lines() {
    let document = open();
    let whole = document.locate(&paragraph(SPLIT)).unwrap();
    assert!(whole[0].rects.len() > 3);
    let head = document.locate(&range((SPLIT, 0), (SPLIT, 5))).unwrap();
    assert_eq!(head[0].rects.len(), 1);
    assert!(head[0].bounds.height * 3.0 < whole[0].bounds.height);
    assert!((head[0].rects[0].y - whole[0].rects[0].y).abs() < 2.0);

    let neighbour = document.locate(&range((1, 0), (1, 4))).unwrap();
    assert_eq!(neighbour[0].rects.len(), 1);

    let length = sentence(SPLIT, 500).len() as u32;
    let everything = document
        .locate(&range((SPLIT, 0), (SPLIT, length)))
        .unwrap();
    assert_eq!(everything.len(), whole.len());
    assert!(everything[0].rects.len().abs_diff(whole[0].rects.len()) <= 1);
    assert!(everything[0].rects.len() > 10);

    let crop = document
        .render_around(&RenderAround {
            anchor: range((SPLIT, 0), (SPLIT, 5)),
            margin: Margin::Px(0.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert!(crop[0].bounds.height * 3.0 < whole[0].bounds.height);
}
