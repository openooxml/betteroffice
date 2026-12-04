#![cfg(all(
    feature = "raster",
    feature = "fonts-latin",
    feature = "fonts-intl",
    feature = "fonts-cjk"
))]

use betteroffice_docx::structured::Anchor;
use betteroffice_docx::{
    Document, LabelLevel, LabelOptions, LabelStyle, PngTarget, Region, RenderOptions, RenderedPng,
};

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#;

fn id(index: usize) -> String {
    format!("{:08X}", 0x1000_0000 + index)
}

fn paragraph(index: usize, text: &str) -> String {
    format!(
        r#"<w:p w14:paraId="{}"><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#,
        id(index)
    )
}

fn sentence(index: usize, words: usize) -> String {
    (0..words)
        .map(|word| format!("word{index}x{word}"))
        .collect::<Vec<_>>()
        .join(" ")
}

fn red_png() -> Vec<u8> {
    let mut bytes = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut bytes, 8, 8);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer.write_image_data(&[200u8; 8 * 8 * 4]).unwrap();
    }
    bytes
}

const IMAGE_RUN: &str = r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;

fn table() -> String {
    let cell = |index: usize| {
        format!(
            r#"<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
            paragraph(index, &sentence(index, 3))
        )
    };
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>{}{}</w:tr><w:tr>{}{}</w:tr></w:tbl>"#,
        cell(100),
        cell(101),
        cell(102),
        cell(103)
    )
}

fn fixture() -> Vec<u8> {
    fixture_with(false)
}

fn fixture_with(header: bool) -> Vec<u8> {
    let mut body = String::new();
    for index in 0..4 {
        body.push_str(&paragraph(index, &sentence(index, 12)));
    }
    body.push_str(&table());
    body.push_str(&format!(
        r#"<w:p w14:paraId="{}"><w:r><w:t xml:space="preserve">before </w:t></w:r>{IMAGE_RUN}<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>"#,
        id(4)
    ));
    body.push_str(&paragraph(5, &sentence(5, 600)));
    body.push_str(&paragraph(6, &sentence(6, 12)));
    let reference = if header {
        r#"<w:headerReference w:type="default" r:id="rId9"/>"#
    } else {
        ""
    };
    body.push_str(&format!(r#"<w:sectPr>{reference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>"#));
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#.to_vec(),
        ),
        ("word/media/image1.png".to_owned(), red_png()),
        (
            "word/document.xml".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NAMESPACES}><w:body>{body}</w:body></w:document>"#).into_bytes(),
        ),
    ];
    if header {
        for (name, bytes) in &mut parts {
            if name.ends_with(".png") {
                continue;
            }
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            *bytes = match name.as_str() {
                "[Content_Types].xml" => text.replace("</Types>", r#"<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#),
                "word/_rels/document.xml.rels" => text.replace("</Relationships>", r#"<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#),
                _ => text,
            }
            .into_bytes();
        }
        parts.push((
            "word/header1.xml".to_owned(),
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NAMESPACES}><w:p w14:paraId="30000001"><w:r><w:t xml:space="preserve">Header words stay clickable</w:t></w:r></w:p></w:hdr>"#).into_bytes(),
        ));
    }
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

fn labelled(level: LabelLevel, style: LabelStyle, scale: f32) -> RenderOptions {
    RenderOptions {
        scale,
        labels: Some(LabelOptions { level, style }),
    }
}

fn render(document: &Document, page: usize, options: &RenderOptions) -> RenderedPng {
    document.render_png(PngTarget { page }, options).unwrap()
}

fn decode(bytes: &[u8]) -> (usize, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width as usize, pixels)
}

fn tag_boxes(width: usize, pixels: &[u8], plain: &[u8]) -> Vec<[usize; 4]> {
    let height = pixels.len() / (width * 4);
    let is_fill = |at: usize| pixels[at * 4..at * 4 + 4] != plain[at * 4..at * 4 + 4];
    let mut seen = vec![false; width * height];
    let mut boxes = Vec::new();
    for start in 0..width * height {
        if seen[start] || !is_fill(start) {
            continue;
        }
        seen[start] = true;
        let mut found = [width, height, 0, 0];
        let mut pending = vec![start];
        while let Some(at) = pending.pop() {
            let (x, y) = (at % width, at / width);
            found = [
                found[0].min(x),
                found[1].min(y),
                found[2].max(x + 1),
                found[3].max(y + 1),
            ];
            for (nx, ny) in [
                (x.wrapping_sub(1), y),
                (x + 1, y),
                (x, y.wrapping_sub(1)),
                (x, y + 1),
            ] {
                if nx < width && ny < height && !seen[ny * width + nx] && is_fill(ny * width + nx) {
                    seen[ny * width + nx] = true;
                    pending.push(ny * width + nx);
                }
            }
        }
        boxes.push(found);
    }
    let all = boxes.clone();
    boxes.retain(|tag| {
        !all.iter().any(|other| {
            other != tag
                && other[0] <= tag[0]
                && other[1] <= tag[1]
                && other[2] >= tag[2]
                && other[3] >= tag[3]
        })
    });
    boxes
}

fn gap_between(tag: &[usize; 4], region: &Region) -> f32 {
    let b = region.bounds;
    let dx = (b.x - tag[2] as f32)
        .max(tag[0] as f32 - (b.x + b.width))
        .max(0.0);
    let dy = (b.y - tag[3] as f32)
        .max(tag[1] as f32 - (b.y + b.height))
        .max(0.0);
    dx.hypot(dy)
}

fn covers(tag: &[usize; 4], region: &Region) -> bool {
    let b = region.bounds;
    (tag[0] as f32) < b.x + b.width - 1.0
        && (tag[2] as f32) > b.x + 1.0
        && (tag[1] as f32) < b.y + b.height - 1.0
        && (tag[3] as f32) > b.y + 1.0
}

fn tags(
    document: &Document,
    page: usize,
    level: LabelLevel,
    scale: f32,
) -> (RenderedPng, Vec<[usize; 4]>) {
    let drawn = render(document, page, &labelled(level, LabelStyle::Tag, scale));
    let plain = render(
        document,
        page,
        &RenderOptions {
            scale,
            labels: None,
        },
    );
    let (width, with) = decode(&drawn.bytes);
    let (_, without) = decode(&plain.bytes);
    let boxes = tag_boxes(width, &with, &without);
    (drawn, boxes)
}

fn paragraph_ids(regions: &[Region]) -> Vec<String> {
    regions
        .iter()
        .map(|region| match &region.anchor {
            Anchor::Paragraph { para_id, .. } => para_id.clone(),
            other => panic!("not a paragraph: {other:?}"),
        })
        .collect()
}

#[test]
fn a_labelled_page_has_one_region_per_paragraph_with_its_tag_beside_it() {
    let document = open();
    let (first, boxes) = tags(&document, 0, LabelLevel::Paragraph, 1.0);
    let plain = render(&document, 0, &RenderOptions::default());
    assert_eq!(first.regions, plain.regions);
    let expected: Vec<String> = [0, 1, 2, 3, 100, 101, 102, 103, 4, 5]
        .iter()
        .map(|index| id(*index))
        .collect();
    assert_eq!(paragraph_ids(&first.regions), expected);
    for (index, region) in first.regions.iter().enumerate() {
        assert_eq!(region.label, format!("p{}", index + 1));
    }
    assert_eq!(
        boxes.len(),
        first.regions.len(),
        "tags overlap or are missing"
    );
    let reach = 6.0 * 9.0 * 2.0;
    for region in &first.regions {
        assert!(
            boxes.iter().any(|tag| gap_between(tag, region) <= reach),
            "no tag near {}",
            region.label
        );
    }
    let both = render(
        &document,
        0,
        &labelled(LabelLevel::Paragraph, LabelStyle::Both, 1.0),
    );
    assert_eq!(both.regions, first.regions);
    let second = render(&document, 1, &RenderOptions::default());
    assert_eq!(paragraph_ids(&second.regions), vec![id(5), id(6)]);
    assert_eq!(second.regions[0].label, "p10");
    assert_eq!(second.regions[1].label, "p11");
}

#[test]
fn a_tag_leaves_the_paragraphs_at_the_page_margins_uncovered() {
    let document = open();
    for scale in [1.0, 2.0] {
        let (drawn, boxes) = tags(&document, 0, LabelLevel::Paragraph, scale);
        for region in [&drawn.regions[0], drawn.regions.last().unwrap()] {
            assert!(
                boxes.iter().all(|tag| !covers(tag, region)),
                "a tag covers {} at scale {scale}",
                region.label
            );
        }
    }
}

#[test]
fn tags_do_not_overlap_and_grow_with_the_scale() {
    let document = open();
    let mut heights = Vec::new();
    for scale in [1.0_f32, 1.5, 2.0] {
        let (drawn, boxes) = tags(&document, 0, LabelLevel::Paragraph, scale);
        assert_eq!(boxes.len(), drawn.regions.len(), "scale {scale}");
        let tallest = boxes.iter().map(|tag| tag[3] - tag[1]).max().unwrap();
        let dot = ((scale * 2.0).round() as usize).max(2);
        assert_eq!(tallest, 9 * dot, "scale {scale}");
        let shortest = boxes.iter().map(|tag| tag[3] - tag[1]).min().unwrap();
        let floor = if scale >= 1.5 { 18 } else { 9 };
        assert!(shortest >= floor, "{shortest}px tag at scale {scale}");
        heights.push(tallest);
    }
    assert!(
        heights[0] < heights[1] && heights[1] < heights[2],
        "{heights:?}"
    );
}

#[test]
fn a_table_cell_tag_sits_right_of_its_text_without_covering_any_text() {
    let document = open();
    let (drawn, boxes) = tags(&document, 0, LabelLevel::Paragraph, 2.0);
    let cells: Vec<&Region> = drawn
        .regions
        .iter()
        .filter(|region| matches!(&region.anchor, Anchor::Paragraph { story, .. } if story.contains(":t0:")))
        .collect();
    assert!(cells.len() >= 2);
    for region in cells {
        let b = region.bounds;
        let tag = boxes
            .iter()
            .find(|tag| {
                tag[0] as f32 >= b.x + b.width
                    && (tag[1] as f32) < b.y + b.height
                    && tag[3] as f32 > b.y
            })
            .unwrap_or_else(|| panic!("no tag right of {}", region.label));
        assert!(tag[0] as f32 - (b.x + b.width) < 12.0, "{}", region.label);
        assert!(
            drawn.regions.iter().all(|other| !covers(tag, other)),
            "the tag of {} covers text",
            region.label
        );
    }
}

#[test]
fn regions_agree_between_the_model_and_the_saved_render() {
    let document = open();
    for level in [LabelLevel::Paragraph, LabelLevel::Table, LabelLevel::Image] {
        let options = labelled(level, LabelStyle::Both, 1.5);
        let model = render(&document, 0, &options);
        let saved = document
            .render_png_saved(PngTarget { page: 0 }, &options)
            .unwrap();
        assert_eq!(model, saved, "{level:?}");
    }
}

#[test]
fn tables_and_images_have_regions_of_their_own() {
    let document = open();
    let tables = render(
        &document,
        0,
        &labelled(LabelLevel::Table, LabelStyle::Both, 1.0),
    );
    assert_eq!(tables.regions.len(), 1);
    assert_eq!(tables.regions[0].label, "t1");
    assert!(matches!(
        tables.regions[0].anchor,
        Anchor::Table { table_index: 0, .. }
    ));
    let (x, y) = tables.regions[0].bounds.center();
    assert_eq!(
        tables.hit_test(x, y),
        Some(tables.regions[0].anchor.clone())
    );

    let images = render(
        &document,
        0,
        &labelled(LabelLevel::Image, LabelStyle::Both, 2.0),
    );
    assert_eq!(images.regions.len(), 1);
    assert_eq!(images.regions[0].label, "i1");
    let (x, y) = images.regions[0].bounds.center();
    assert_eq!(
        images.hit_test(x, y),
        Some(images.regions[0].anchor.clone())
    );
    assert!(matches!(&images.regions[0].anchor, Anchor::Range(range)
        if range.start.para_id == id(4) && range.end.offset == range.start.offset + 1));
    assert_eq!(images.hit_test(1.0, 1.0), None);
}

fn word_of(text: &str, start: u32, end: u32) -> String {
    let units: Vec<u16> = text.encode_utf16().collect();
    String::from_utf16(&units[start as usize..end as usize]).unwrap()
}

fn sweep(rendered: &RenderedPng, region: &Region) -> Vec<(u32, u32, String)> {
    let (_, y) = region.bounds.center();
    sweep_at(rendered, region, y)
}

fn sweep_at(rendered: &RenderedPng, region: &Region, y: f32) -> Vec<(u32, u32, String)> {
    let mut found: Vec<(u32, u32, String)> = Vec::new();
    let mut x = region.bounds.x + 1.0;
    while x < region.bounds.x + region.bounds.width {
        if let Some(Anchor::Range(range)) = rendered.hit_test(x, y) {
            assert_eq!(range.start.para_id, range.end.para_id);
            let entry = (range.start.offset, range.end.offset, range.story.clone());
            if found
                .last()
                .is_none_or(|last| (last.0, last.1) != (entry.0, entry.1))
            {
                found.push((entry.0, entry.1, entry.2));
            }
        }
        x += 2.0;
    }
    found
}

#[test]
fn a_word_hit_returns_the_paragraph_anchor_with_the_words_offset() {
    let document = open();
    let rendered = render(
        &document,
        0,
        &labelled(LabelLevel::Paragraph, LabelStyle::Tag, 1.0),
    );
    for index in 0..4 {
        let text = sentence(index, 12);
        let region = rendered
            .regions
            .iter()
            .find(|region| matches!(&region.anchor, Anchor::Paragraph { para_id, .. } if *para_id == id(index)))
            .unwrap();
        let found = sweep(&rendered, region);
        let words: Vec<String> = found
            .iter()
            .map(|(start, end, story)| {
                assert_eq!(story, "body");
                word_of(&text, *start, *end)
            })
            .collect();
        let expected: Vec<String> = (0..12).map(|word| format!("word{index}x{word}")).collect();
        assert_eq!(words, expected, "paragraph {index}");
    }
}

#[test]
fn offsets_hold_in_table_cells_and_on_a_page_a_paragraph_continues_onto() {
    let document = open();
    let first = render(&document, 0, &RenderOptions::default());
    let cell = first
        .regions
        .iter()
        .find(|region| matches!(&region.anchor, Anchor::Paragraph { story, .. } if story == "body:t0:r1c1"))
        .unwrap();
    let found = sweep(&first, cell);
    let words: Vec<String> = found
        .iter()
        .map(|(start, end, story)| {
            assert_eq!(story, "body:t0:r1c1");
            word_of(&sentence(103, 3), *start, *end)
        })
        .collect();
    assert_eq!(words, ["word103x0", "word103x1", "word103x2"]);

    let second = render(&document, 1, &RenderOptions::default());
    let text = sentence(5, 600);
    let tail = &second.regions[0];
    let found = sweep(&second, tail);
    assert!(found.len() > 8);
    let mut last = 0;
    for (start, end, _) in &found {
        let word = word_of(&text, *start, *end);
        let number: usize = word.strip_prefix("word5x").unwrap().parse().unwrap();
        assert!(number >= last && number > 300, "{word}");
        last = number;
    }
}

#[test]
fn offsets_hold_across_an_image_in_the_paragraph() {
    let document = open();
    let rendered = render(&document, 0, &RenderOptions::default());
    let region = rendered
        .regions
        .iter()
        .find(|region| matches!(&region.anchor, Anchor::Paragraph { para_id, .. } if *para_id == id(4)))
        .unwrap();
    let line = region.bounds.y + region.bounds.height - 6.0;
    let text = "before \u{FFFC} after";
    let words: Vec<(u32, u32, String)> = sweep_at(&rendered, region, line)
        .into_iter()
        .filter(|(start, end, _)| end > start)
        .collect();
    let seen: Vec<String> = words
        .iter()
        .map(|(start, end, _)| word_of(text, *start, *end))
        .collect();
    assert_eq!(seen, ["before", "after"]);
    assert_eq!((words[0].0, words[1].0), (0, 9));
}

#[test]
fn replacing_text_at_a_hit_test_result_applies() {
    use docx_edit::{
        EditHistory, EditOperation, EditRequest, EditSource, EditStep, EditTextView, EditingDoc,
        ReadParagraphsRequest, TextTarget, UndoSession, seed_from_docx,
    };

    let document = open();
    let rendered = render(
        &document,
        0,
        &labelled(LabelLevel::Paragraph, LabelStyle::Outline, 1.0),
    );
    let region = rendered
        .regions
        .iter()
        .find(|region| matches!(&region.anchor, Anchor::Paragraph { para_id, .. } if *para_id == id(1)))
        .unwrap();
    let hit = sweep(&rendered, region);
    let (start, end, _) = hit[3].clone();
    let (x, y) = {
        let (_, y) = region.bounds.center();
        let mut x = region.bounds.x + 1.0;
        loop {
            if let Some(Anchor::Range(range)) = rendered.hit_test(x, y)
                && range.start.offset == start
            {
                break (x, y);
            }
            x += 1.0;
        }
    };
    let Some(Anchor::Range(range)) = rendered.hit_test(x, y) else {
        panic!("no text under the point");
    };

    let editing = EditingDoc::new(7001);
    seed_from_docx(&editing, &fixture()).unwrap();
    let undo = UndoSession::new();
    let request = EditRequest {
        expect_version: editing.version(),
        source: EditSource::Host,
        history: EditHistory::Separate,
        steps: vec![EditStep::new(EditOperation::ReplaceText {
            runs: None,
            target: TextTarget::Range(range.clone()),
            text: "REPLACED".to_owned(),
        })],
    };
    editing.apply_edits(&request, &undo).unwrap().unwrap();
    let texts: Vec<String> = editing
        .read_paragraphs(&ReadParagraphsRequest {
            story: Some("body".to_owned()),
            para_ids: Some(vec![id(1)]),
            view: EditTextView::Accepted,
        })
        .unwrap()
        .paragraphs
        .into_iter()
        .map(|paragraph| paragraph.text)
        .collect();
    let original = sentence(1, 12);
    let expected = format!(
        "{}REPLACED{}",
        word_of(&original, 0, start),
        word_of(&original, end, original.encode_utf16().count() as u32)
    );
    assert_eq!(texts, vec![expected]);
}

#[test]
fn a_header_word_hit_returns_the_range_of_that_word() {
    let mut document = Document::open(&fixture_with(true)).unwrap();
    for bold in [false, true] {
        document
            .register_font("Calibri", bold, false, CARLITO)
            .unwrap();
    }
    let rendered = render(
        &document,
        0,
        &labelled(LabelLevel::Paragraph, LabelStyle::Outline, 1.0),
    );
    let region = rendered
        .regions
        .iter()
        .find(|region| matches!(&region.anchor, Anchor::Paragraph { para_id, .. } if para_id == "30000001"))
        .expect("the header paragraph has a region");
    let bounds = region.bounds;
    let y = bounds.y + bounds.height / 2.0;
    match rendered.hit_test(bounds.x + 4.0, y) {
        Some(Anchor::Range(range)) => {
            assert_eq!(range.start.para_id, "30000001");
            assert_eq!((range.start.offset, range.end.offset), (0, 6));
        }
        other => panic!("expected the first header word, got {other:?}"),
    }
}
