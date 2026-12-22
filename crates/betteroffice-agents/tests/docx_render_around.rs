#![cfg(feature = "raster")]

use betteroffice_agents::docx::Anchor;
use betteroffice_agents::{
    DocumentToolError, DocxAgentDocument, Margin, PageRect, Rect, RenderAround, attach_docx,
};
use betteroffice_docx::structured::{BlockKind, ExportOptions, RevisionView, StorySelection};
use betteroffice_docx::{Document, ParagraphTarget, ParseLimits, PngTarget, RenderOptions};
use serde_json::json;

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
const PARAGRAPHS: usize = 36;
const SPLIT: usize = 16;
const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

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
    package(&body, "", &[])
}

fn package(body: &str, section: &str, stories: &[(&str, &str, &str)]) -> Vec<u8> {
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{}</Types>"#,
                stories.iter().map(|(kind, name, _)| format!(r#"<Override PartName="/word/{name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#)).collect::<String>()
            ).into_bytes(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/document.xml".to_owned(),
            format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}" xmlns:r="{REL}"><w:body>{body}<w:sectPr>{section}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#).into_bytes(),
        ),
    ];
    if !stories.is_empty() {
        let mut relationships = String::new();
        for (kind, name, xml) in stories {
            relationships.push_str(&format!(
                r#"<Relationship Id="rId{name}" Type="{REL}/{kind}" Target="{name}.xml"/>"#
            ));
            parts.push((format!("word/{name}.xml"), xml.as_bytes().to_vec()));
        }
        parts.push((
            "word/_rels/document.xml.rels".to_owned(),
            format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#).into_bytes(),
        ));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open() -> DocxAgentDocument {
    with_fonts(Document::open(&fixture()).unwrap())
}

fn with_fonts(mut document: Document) -> DocxAgentDocument {
    for bold in [false, true] {
        document
            .register_font("Calibri", bold, false, CARLITO)
            .unwrap();
    }
    attach_docx(document)
}

fn paragraph(index: usize) -> Anchor {
    Anchor::Paragraph(ParagraphTarget {
        story: "body".to_owned(),
        para_id: id(index),
    })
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

fn locate_all(document: &DocxAgentDocument) -> Vec<Vec<PageRect>> {
    (0..PARAGRAPHS)
        .map(|index| document.locate(&paragraph(index)).unwrap())
        .collect()
}

#[test]
fn locate_agrees_with_the_pages_render_png_paints() {
    let document = open();
    let located = locate_all(&document);
    let mut last_page = 1;
    for (index, hits) in located.iter().enumerate() {
        assert!(!hits.is_empty(), "paragraph {index} has no page");
        for hit in hits {
            assert!(hit.page >= last_page, "paragraph {index} went backwards");
            last_page = hit.page;
            let page = document
                .document()
                .render_png(
                    PngTarget {
                        page: hit.page as usize - 1,
                    },
                    &RenderOptions::default(),
                )
                .unwrap();
            assert!(
                has_ink(&page.bytes, &hit.bounds),
                "paragraph {index} paints nothing on page {}",
                hit.page
            );
        }
    }
    assert!(last_page >= 2, "the fixture must paginate");
    assert!(
        document
            .document()
            .render_png(
                PngTarget {
                    page: last_page as usize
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
        .find(|index| located[*index].len() == 1 && located[*index][0].page == 1 && *index > 5)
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
    assert_eq!(area.page, 1);
    assert_eq!(area.scale, scale);
    assert!(!area.anchor_bounds.is_empty());
    for rect in &area.anchor_bounds {
        assert!(inside(&area.bounds, rect));
    }
    assert!(inside(&area.bounds, &located[index][0].bounds));
    assert!(area.bounds.height > located[index][0].bounds.height + 20.0);

    let full = document
        .document()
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
    assert_eq!((area.width, area.height), (width, height));
    assert!(width <= 300 && height <= 200);
    assert!(area.scale < 4.0);
    let full = document
        .document()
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
        assert_eq!(area.page, hit.page);
        assert!(area.page_count >= area.page);
        assert_eq!(area.page_count, areas[0].page_count);
        let full = document
            .document()
            .render_png(
                PngTarget {
                    page: hit.page as usize - 1,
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
    let request = RenderAround {
        anchor: paragraph(2),
        margin: Margin::Px(0.0),
        scale: 1.0,
        max_width: None,
        max_height: None,
    };
    let before = document.render_around(&request).unwrap();
    document
        .document_mut()
        .replace_paragraph_text(&id(2), "Edited paragraph")
        .unwrap();
    let hits = document.locate(&paragraph(2)).unwrap();
    assert_eq!(hits.len(), 1);
    let area = document.render_around(&request).unwrap();
    assert_eq!(area.len(), 1);
    let page = document
        .document()
        .render_png(
            PngTarget {
                page: hits[0].page as usize - 1,
            },
            &RenderOptions::default(),
        )
        .unwrap();
    assert_eq!(
        decode(&area[0].png),
        cut(&page.bytes, &area[0].bounds, 1.0)
    );
    assert_ne!(decode(&area[0].png), decode(&before[0].png));
    let missing = Anchor::Paragraph(ParagraphTarget {
        story: "body".to_owned(),
        para_id: "missing".to_owned(),
    });
    assert_eq!(document.locate(&missing).unwrap_err().code, "UNKNOWN_REF");
    let missing = Anchor::Paragraph(ParagraphTarget {
        story: "missing".to_owned(),
        para_id: id(2),
    });
    assert_eq!(document.locate(&missing).unwrap_err().code, "UNKNOWN_STORY");
}

fn range(from: (usize, u32), to: (usize, u32)) -> Anchor {
    story_range("body", from, to, "accepted")
}

fn story_range(story: &str, from: (usize, u32), to: (usize, u32), view: &str) -> Anchor {
    serde_json::from_value(json!({
        "kind": "range",
        "story": story,
        "start": {"paraId": id(from.0), "offset": from.1},
        "end": {"paraId": id(to.0), "offset": to.1},
        "view": view,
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
    assert_eq!(head[0].rects.len(), 1);
    assert!(head[0].bounds.width < whole[0].bounds.width);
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

fn open_body(body: &str) -> DocxAgentDocument {
    with_fonts(Document::open(&package(body, "", &[])).unwrap())
}

fn run_fixture(runs: &str) -> DocxAgentDocument {
    open_body(&format!(r#"<w:p w14:paraId="{}">{runs}</w:p>"#, id(0)))
}

#[test]
fn a_sub_run_range_has_only_the_selected_character_bounds() {
    let document = run_fixture(r#"<w:r><w:t>abcWdef</w:t></w:r>"#);
    let whole = document.locate(&paragraph(0)).unwrap()[0].bounds;
    assert_eq!(
        whole,
        document.locate(&range((0, 0), (0, 7))).unwrap()[0].bounds
    );
    let left = document.locate(&range((0, 0), (0, 3))).unwrap()[0].bounds;
    let located_middle = document.locate(&range((0, 3), (0, 4))).unwrap();
    let middle = located_middle[0].bounds;
    let right = document.locate(&range((0, 4), (0, 7))).unwrap()[0].bounds;
    assert!((middle.x - left.x - left.width).abs() < 0.01);
    assert!((right.x - middle.x - middle.width).abs() < 0.01);
    assert!(middle.width > 0.0 && middle.width < whole.width / 2.0);
    assert!(inside(&whole, &middle));
    let crops = document
        .render_around(&RenderAround {
            anchor: range((0, 3), (0, 4)),
            margin: Margin::Px(0.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert_eq!(crops.len(), 1);
    assert_eq!(crops[0].anchor_bounds, located_middle[0].rects);
    assert!(inside(&crops[0].bounds, &middle));
}

#[test]
fn reversed_ranges_are_rejected() {
    let document = run_fixture(r#"<w:r><w:t>abcdefghij</w:t></w:r>"#);
    let error = document.locate(&range((0, 8), (0, 2))).unwrap_err();
    assert_eq!(error.code, "INVALID_RANGE");
    let document = open();
    let error = document.locate(&range((1, 1), (0, 1))).unwrap_err();
    assert_eq!(error.code, "INVALID_RANGE");
}

#[test]
fn a_range_of_only_a_paragraph_mark_is_not_an_unknown_paragraph() {
    let document = open_body(&format!(
        r#"<w:p w14:paraId="{}"><w:r><w:t>abc</w:t></w:r></w:p><w:p w14:paraId="{}"/><w:p w14:paraId="{}"/>"#,
        id(0),
        id(1),
        id(2)
    ));
    for anchor in [range((0, 3), (1, 0)), range((1, 0), (2, 0))] {
        assert_eq!(document.locate(&anchor).unwrap_err().code, "INVALID_RANGE");
    }
    assert_eq!(document.locate(&range((1, 0), (1, 0))).unwrap().len(), 1);
}

#[test]
fn a_substituted_font_is_reported_with_the_crop() {
    let body = format!(
        r#"<w:p w14:paraId="{}"><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:t>abc</w:t></w:r></w:p>"#,
        id(0)
    );
    let bytes = package(&body, "", &[]);
    let request = RenderAround::new(paragraph(0));
    let warned = |document: &DocxAgentDocument| {
        let areas = document.render_around(&request).unwrap();
        areas[0]
            .warnings
            .iter()
            .any(|warning| warning.contains("substitute fonts"))
    };
    let bundled = attach_docx(Document::open(&bytes).unwrap());
    let page = bundled
        .document()
        .render_png(PngTarget { page: 0 }, &RenderOptions::default())
        .unwrap();
    assert_eq!(warned(&bundled), !page.substitutions.is_empty());
    assert!(warned(&bundled));
}

#[test]
fn ranges_select_only_their_revision_view() {
    let document = run_fixture(concat!(
        r#"<w:del w:id="1" w:author="Author"><w:r><w:delText>Deleted</w:delText></w:r></w:del>"#,
        r#"<w:ins w:id="2" w:author="Author"><w:r><w:t>Inserted</w:t></w:r></w:ins>"#,
        r#"<w:r><w:t>Shared</w:t></w:r>"#,
    ));
    let first = |view| {
        let hits = document
            .locate(&story_range("body", (0, 0), (0, 1), view))
            .unwrap();
        assert_eq!(hits[0].rects.len(), 1);
        hits[0].bounds
    };
    let accepted = first("accepted");
    let original = first("original");
    assert!(original.x + original.width < accepted.x);
    let shared = |offset, view| {
        document
            .locate(&story_range("body", (0, offset), (0, offset + 1), view))
            .unwrap()[0]
            .bounds
    };
    assert_eq!(shared(8, "accepted"), shared(7, "original"));
}

#[test]
fn ranges_touching_a_deleted_paragraph_mark_are_explicitly_rejected() {
    let document = open_body(&format!(
        concat!(
            r#"<w:p w14:paraId="{}"><w:pPr><w:rPr><w:del w:id="1" w:author="Author"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="{}"><w:r><w:t>BC</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="{}"><w:r><w:t>DEF</w:t></w:r></w:p>"#,
        ),
        id(0),
        id(1),
        id(2),
    ));
    for anchor in [
        story_range("body", (0, 0), (0, 1), "original"),
        range((1, 0), (1, 2)),
        range((1, 2), (1, 3)),
    ] {
        let error = document.locate(&anchor).unwrap_err();
        assert_eq!(error.code, "UNSUPPORTED");
        assert!(error.message.contains("tracked paragraph-mark revision"));
    }
    assert!(document.locate(&range((2, 0), (2, 3))).is_ok());
}

#[test]
fn adjacent_runs_of_different_sizes_share_a_line_rectangle() {
    let document = run_fixture(concat!(
        r#"<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>Small</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:t>Large</w:t></w:r>"#,
    ));
    let small = document.locate(&range((0, 0), (0, 5))).unwrap()[0].bounds;
    let large = document.locate(&range((0, 5), (0, 10))).unwrap()[0].bounds;
    assert!(small.height < large.height);
    for anchor in [paragraph(0), range((0, 0), (0, 10))] {
        let hits = document.locate(&anchor).unwrap();
        assert_eq!(hits[0].rects, [hits[0].bounds]);
        assert!(inside(&hits[0].bounds, &small));
        assert!(inside(&hits[0].bounds, &large));
    }
}

#[test]
fn an_inline_footnote_reference_shares_its_paragraphs_line_rectangle() {
    let body = format!(
        concat!(
            r#"<w:p w14:paraId="{}"><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>Text</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>"#,
        ),
        id(0),
    );
    let note = format!(
        r#"<w:footnotes xmlns:w="{W}" xmlns:w14="{W14}"><w:footnote w:id="1"><w:p w14:paraId="{}"><w:r><w:t>Note</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
        id(1),
    );
    let bytes = package(&body, "", &[("footnotes", "footnotes", &note)]);
    let document = with_fonts(Document::open(&bytes).unwrap());
    let block = document.locate(&paragraph(0)).unwrap();
    let reference = document.locate(&range((0, 4), (0, 5))).unwrap();
    assert_eq!(block[0].rects, [block[0].bounds]);
    assert!(inside(&block[0].bounds, &reference[0].bounds));
    let note = document
        .locate(&story_range("fn:1", (1, 0), (1, 1), "accepted"))
        .unwrap();
    assert!(note[0].bounds.y > block[0].bounds.y);
}

#[test]
fn a_collapsed_range_has_zero_width_at_the_logical_edge() {
    for (runs, rtl) in [
        (r#"<w:r><w:t>ABC</w:t></w:r>"#, false),
        (
            r#"<w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>אבג</w:t></w:r>"#,
            true,
        ),
    ] {
        let document = run_fixture(runs);
        let middle = document.locate(&range((0, 1), (0, 2))).unwrap()[0].bounds;
        let last = document.locate(&range((0, 2), (0, 3))).unwrap()[0].bounds;
        for (offset, x) in [
            (
                1,
                if rtl {
                    middle.x + middle.width
                } else {
                    middle.x
                },
            ),
            (3, if rtl { last.x } else { last.x + last.width }),
        ] {
            let hits = document.locate(&range((0, offset), (0, offset))).unwrap();
            assert_eq!(hits[0].rects.len(), 1);
            assert_eq!(hits[0].bounds.width, 0.0);
            assert!((hits[0].bounds.x - x).abs() < 0.01);
        }
    }
}

#[test]
fn differently_styled_runs_share_one_rectangle_per_line() {
    let document = run_fixture(concat!(
        r#"<w:r><w:t>One</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Two</w:t><w:br/><w:t>Three</w:t></w:r>"#,
        r#"<w:r><w:t>Four</w:t></w:r>"#,
    ));
    let block = document.locate(&paragraph(0)).unwrap();
    assert_eq!(block[0].rects.len(), 2);
    for (line, start, end) in [(0, 0, 6), (1, 7, 16)] {
        let line_range = document.locate(&range((0, start), (0, end))).unwrap();
        assert_eq!(line_range[0].rects, [block[0].rects[line]]);
    }
    let text = document.locate(&range((0, 1), (0, 9))).unwrap();
    assert_eq!(text[0].rects.len(), 2);
    assert!(text[0].rects[0].x > block[0].rects[0].x);
}

#[test]
fn a_truncated_export_returns_a_limit_error_for_a_late_anchor() {
    let mut body = (0..10_000)
        .map(|index| format!(r#"<w:p w14:paraId="{}"/>"#, id(index)))
        .collect::<String>();
    body.push_str(&format!(
        r#"<w:p w14:paraId="{}"><w:r><w:t>Last</w:t></w:r></w:p>"#,
        id(10_000)
    ));
    let document = open_body(&body);
    let error = document.locate(&paragraph(10_000)).unwrap_err();
    assert_eq!(error.code, "LIMIT_EXCEEDED");
    assert!(error.message.contains("export"));
}

#[test]
fn fallback_locating_uses_the_documents_parse_limits() {
    let limit = ParseLimits::default().max_attributes_per_element;
    let attributes = (0..limit)
        .map(|index| format!(r#" x:a{index}="""#))
        .collect::<String>();
    let bytes = package(
        &format!(
            r#"<w:p xmlns:x="urn:betteroffice:test" w14:paraId="{}"{attributes}><w:r><w:t>Text</w:t></w:r></w:p>"#,
            id(0)
        ),
        "",
        &[],
    );
    assert!(Document::open(&bytes).is_err());
    let document = with_fonts(
        Document::open_with_limits(
            &bytes,
            &ParseLimits {
                max_attributes_per_element: limit + 2,
                ..ParseLimits::default()
            },
        )
        .unwrap(),
    );
    assert_eq!(document.locate(&paragraph(0)).unwrap().len(), 1);
}

#[test]
fn invalid_scales_are_rejected() {
    let document = run_fixture(r#"<w:r><w:t>Text</w:t></w:r>"#);
    for scale in [0.0, -1.0, f32::NAN, f32::INFINITY, f32::NEG_INFINITY] {
        let error = document
            .render_around(&RenderAround {
                anchor: paragraph(0),
                margin: Margin::Px(0.0),
                scale,
                max_width: None,
                max_height: None,
            })
            .unwrap_err();
        assert_eq!(error.code, "INVALID_SCALE");
        assert!(error.message.contains("scale"));
    }
}

#[test]
fn ranges_locate_in_headers_footers_footnotes_and_table_cells() {
    let bytes = package(
        &format!(
            concat!(
                r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#,
                r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="{}"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
            ),
            id(0)
        ),
        concat!(
            r#"<w:headerReference w:type="default" r:id="rIdheader1"/>"#,
            r#"<w:footerReference w:type="default" r:id="rIdfooter1"/>"#,
        ),
        &[
            (
                "header",
                "header1",
                &format!(
                    r#"<w:hdr xmlns:w="{W}" xmlns:w14="{W14}"><w:p w14:paraId="{}"><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#,
                    id(1)
                ),
            ),
            (
                "footer",
                "footer1",
                &format!(
                    r#"<w:ftr xmlns:w="{W}" xmlns:w14="{W14}"><w:p w14:paraId="{}"><w:r><w:t>Footer text</w:t></w:r></w:p></w:ftr>"#,
                    id(2)
                ),
            ),
            (
                "footnotes",
                "footnotes",
                &format!(
                    r#"<w:footnotes xmlns:w="{W}" xmlns:w14="{W14}"><w:footnote w:id="1"><w:p w14:paraId="{}"><w:r><w:t>Footnote text</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
                    id(3)
                ),
            ),
        ],
    );
    let document = with_fonts(Document::open(&bytes).unwrap());
    let structured = document
        .document()
        .export_structured(&ExportOptions {
            stories: Some(vec![
                StorySelection::Body,
                StorySelection::Headers,
                StorySelection::Footers,
                StorySelection::Footnotes,
            ]),
            ..ExportOptions::new(RevisionView::Accepted)
        })
        .unwrap();
    let table = structured.stories[0]
        .blocks
        .iter()
        .find_map(|block| match &block.content {
            BlockKind::Table { table } => Some(table),
            _ => None,
        })
        .unwrap();
    let cell = table.rows[0].cells[0].story.as_deref().unwrap();
    let mut bounds = Vec::new();
    for (index, story) in [cell, "hf:rIdheader1", "hf:rIdfooter1", "fn:1"]
        .into_iter()
        .enumerate()
    {
        let hits = document
            .locate(&story_range(story, (index, 1), (index, 2), "accepted"))
            .unwrap();
        let whole = document
            .locate(&Anchor::Paragraph(ParagraphTarget {
                story: story.to_owned(),
                para_id: id(index),
            }))
            .unwrap();
        assert_eq!(hits.len(), 1);
        assert_eq!(hits[0].page, 1);
        assert_eq!(hits[0].rects.len(), 1);
        assert!(inside(&whole[0].bounds, &hits[0].bounds));
        assert!(hits[0].bounds.x > whole[0].bounds.x);
        assert!(hits[0].bounds.width < whole[0].bounds.width / 2.0);
        bounds.push(hits[0].bounds);
    }
    assert!(bounds[1].y < bounds[0].y);
    assert!(bounds[0].y < bounds[3].y);
    assert!(bounds[3].y < bounds[2].y);
}

#[test]
fn an_unreadable_input_fails_as_render_png_does() {
    let document = open_body(&format!(
        concat!(
            r#"<w:p w14:paraId="{}"><w:r><w:t>Before</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="{}"><w:ins w:id="100000000000000000000" w:author="Author" w:date="2024-01-01T00:00:00Z"><w:r><w:t>Inserted</w:t></w:r></w:ins></w:p>"#,
        ),
        id(0),
        id(1),
    ));
    let full = document
        .document()
        .render_png(PngTarget { page: 0 }, &RenderOptions::default())
        .unwrap_err();
    let crop = document
        .render_around(&RenderAround {
            anchor: paragraph(0),
            margin: Margin::Px(0.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap_err();
    assert_eq!(crop, DocumentToolError::from(full));
}

#[test]
fn range_locate_uses_the_same_unreadable_revision_fallback_as_rendering() {
    let document = run_fixture(concat!(
        r#"<w:r><w:t>Before</w:t></w:r>"#,
        r#"<w:ins w:id="100000000000000000000" w:author="Author" w:date="2024-01-01T00:00:00Z"><w:r><w:t>Inserted</w:t></w:r></w:ins>"#,
    ));
    let full = document
        .document()
        .render_png(PngTarget { page: 0 }, &RenderOptions::default())
        .unwrap_err();
    let anchor = range((0, 0), (0, 1));
    let crop = document
        .render_around(&RenderAround {
            anchor: anchor.clone(),
            margin: Margin::Px(0.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap_err();
    let located = document.locate(&anchor).unwrap_err();
    assert_eq!(located, crop);
    assert_eq!(crop, DocumentToolError::from(full));
}

#[test]
fn paragraph_request_and_area_wire_form() {
    let mut input = json!({
        "anchor": { "kind": "paragraph", "story": "body", "paraId": id(0) },
        "maxWidth": 300,
    });
    let request: RenderAround<Anchor> = serde_json::from_value(input.clone()).unwrap();
    let mut expected = RenderAround::new(paragraph(0));
    expected.max_width = Some(300);
    assert_eq!(request, expected);
    input["extra"] = json!(true);
    assert!(serde_json::from_value::<RenderAround<Anchor>>(input).is_err());

    let document = run_fixture(r#"<w:r><w:t>Text</w:t></w:r>"#);
    let areas = document.render_around(&request).unwrap();
    let area = serde_json::to_value(&areas[0]).unwrap();
    assert_eq!(area["page"], 1);
    assert_eq!(area["pageCount"], 1);
    assert!(area["anchorBounds"].is_array());
    assert!(area.get("png").is_none());
}
