#![cfg(feature = "raster")]

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;

use betteroffice_agents::pptx::Anchor;
use betteroffice_agents::{Margin, PptxAgentPresentation, Rect, RenderAround, attach_pptx};
use betteroffice_pptx::{
    PngTarget, PositionedTextLine, Presentation, Primitive, RenderOptions, ShapeSnapshot,
    ShapeTarget, TextRange,
};
use serde_json::json;

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

thread_local! {
    static ALLOCATIONS: Cell<usize> = const { Cell::new(0) };
}

struct CountAllocations;

unsafe impl GlobalAlloc for CountAllocations {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        let _ = ALLOCATIONS.try_with(|count| count.set(count.get() + 1));
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        unsafe { System.dealloc(ptr, layout) };
    }
}

#[global_allocator]
static ALLOCATOR: CountAllocations = CountAllocations;

fn deck() -> PptxAgentPresentation {
    let mut presentation = Presentation::open(FIXTURE).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    attach_pptx(presentation)
}

fn decode(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width, info.height, pixels)
}

fn cut(slide: &[u8], bounds: &Rect, scale: f32) -> (u32, u32, Vec<u8>) {
    let (width, _, pixels) = decode(slide);
    let scale = f64::from(scale);
    let (x, y) = (
        (bounds.x * scale).round() as usize,
        (bounds.y * scale).round() as usize,
    );
    let (w, h) = (
        (bounds.width * scale).round() as usize,
        (bounds.height * scale).round() as usize,
    );
    let mut out = Vec::new();
    for row in 0..h {
        let start = ((y + row) * width as usize + x) * 4;
        out.extend_from_slice(&pixels[start..start + w * 4]);
    }
    (w as u32, h as u32, out)
}

fn inside(outer: &Rect, inner: &Rect) -> bool {
    inner.x >= outer.x - 1e-6
        && inner.y >= outer.y - 1e-6
        && inner.x + inner.width <= outer.x + outer.width + 1e-6
        && inner.y + inner.height <= outer.y + outer.height + 1e-6
}

fn first_text_shape(presentation: &PptxAgentPresentation) -> (usize, String, ShapeSnapshot) {
    let snapshot = presentation.presentation().snapshot().unwrap();
    for (index, slide) in snapshot.slides.iter().enumerate() {
        if let Some(shape) = slide
            .shapes
            .iter()
            .find(|shape| shape.text_stories.iter().any(|story| story.length > 3))
        {
            return (index, slide.id.clone(), shape.clone());
        }
    }
    panic!("the demo deck has no text shape");
}

#[test]
fn a_shape_crop_is_the_cut_of_the_full_slide() {
    let presentation = deck();
    let (index, slide_id, shape) = first_text_shape(&presentation);
    let anchor = Anchor::Shape(ShapeTarget {
        slide_id,
        shape_id: shape.id.clone(),
    });
    let located = presentation.locate(&anchor).unwrap();
    assert_eq!(located.rects.len(), 1);
    assert_eq!(located.page as usize, index + 1);

    let scale = 2.0;
    let area = presentation
        .render_around(&RenderAround {
            anchor,
            margin: Margin::Px(12.0),
            scale,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert_eq!(area.page, index as u32 + 1);
    let slides = presentation.presentation().slide_ids().unwrap();
    assert_eq!(area.page_count as usize, slides.len());
    assert_eq!(area.anchor_bounds, located.rects);
    for rect in &area.anchor_bounds {
        assert!(inside(&area.bounds, rect));
    }
    assert!(area.bounds.width < 1280.0 && area.bounds.height < 720.0);

    let full = presentation
        .presentation()
        .render_png(
            PngTarget { slide: index },
            &RenderOptions {
                scale,
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert_eq!(decode(&area.png), cut(&full.bytes, &area.bounds, scale));
}

#[test]
fn a_text_range_is_located_inside_its_shape_and_cut_from_the_slide() {
    let presentation = deck();
    let (index, slide_id, shape) = first_text_shape(&presentation);
    let story = shape
        .text_stories
        .iter()
        .find(|story| story.length > 3)
        .unwrap();
    let frame = presentation
        .locate(&Anchor::Shape(ShapeTarget {
            slide_id: slide_id.clone(),
            shape_id: shape.id.clone(),
        }))
        .unwrap()
        .bounds;
    let anchor = Anchor::Text(TextRange {
        slide_id,
        shape_id: shape.id.clone(),
        story_id: story.id.clone(),
        start: 0,
        end: 3,
    });
    let hit = presentation.locate(&anchor).unwrap();
    assert_eq!(hit.page as usize, index + 1);
    assert!(hit.bounds.width < frame.width + 1.0);
    assert!(hit.bounds.height <= frame.height + 1.0);

    let scale = 1.5;
    let area = presentation
        .render_around(&RenderAround {
            anchor,
            margin: Margin::Lines(1.0),
            scale,
            max_width: Some(400),
            max_height: Some(300),
        })
        .unwrap();
    let (width, height, _) = decode(&area.png);
    assert_eq!((area.width, area.height), (width, height));
    assert!(width <= 400 && height <= 300);
    let full = presentation
        .presentation()
        .render_png(
            PngTarget { slide: index },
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
    assert!(area.scale <= scale);
}

#[test]
fn an_unknown_anchor_is_refused() {
    let presentation = deck();
    let snapshot = presentation.presentation().snapshot().unwrap();
    let slide_id = snapshot.slides[0].id.clone();
    let missing = Anchor::Shape(ShapeTarget {
        slide_id,
        shape_id: "missing".to_owned(),
    });
    let error = presentation.locate(&missing).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_SHAPE");
    let gone = Anchor::Shape(ShapeTarget {
        slide_id: "gone".to_owned(),
        shape_id: "x".to_owned(),
    });
    let error = presentation.locate(&gone).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_SLIDE");
}

fn deck_with(content: &str) -> PptxAgentPresentation {
    deck_of(5_143_500, content)
}

fn deck_of(height: u32, content: &str) -> PptxAgentPresentation {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#.to_owned()),
        ("ppt/presentation.xml", format!(r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst><p:sldSz cx="9144000" cy="{height}"/></p:presentation>"#)),
        ("ppt/_rels/presentation.xml.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="slide" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#.to_owned()),
        ("ppt/slides/slide1.xml", format!(r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{content}</p:spTree></p:cSld></p:sld>"#)),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut presentation = Presentation::open(&bytes).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    attach_pptx(presentation)
}

fn textbox(id: u32, xfrm_attrs: &str, height: u32, paragraphs: &[&str]) -> String {
    let body: String = paragraphs
        .iter()
        .map(|text| {
            format!(r#"<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>{text}</a:t></a:r></a:p>"#)
        })
        .collect();
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Text{id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm{xfrm_attrs}><a:off x="1000000" y="2000000"/><a:ext cx="3000000" cy="{height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{body}</p:txBody></p:sp>"#
    )
}

fn group(id: u32, children: &str) -> String {
    format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="4000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="4000000"/></a:xfrm></p:grpSpPr>{children}</p:grpSp>"#,
    )
}

#[test]
fn a_group_is_located_and_cropped_through_its_children() {
    let group = group(2, &textbox(3, "", 600_000, &["Grouped"]));
    let presentation = deck_with(&group);
    let snapshot = presentation.presentation().snapshot().unwrap();
    let anchor = Anchor::Shape(ShapeTarget {
        slide_id: snapshot.slides[0].id.clone(),
        shape_id: snapshot.slides[0].shapes[0].id.clone(),
    });
    let hit = presentation.locate(&anchor).unwrap();
    let emu = |value: f64| value / 9_525.0;
    assert!((hit.bounds.x - emu(1_000_000.0)).abs() < 1.0);
    assert!((hit.bounds.width - emu(3_000_000.0)).abs() < 1.0);
    let area = presentation
        .render_around(&RenderAround {
            anchor,
            margin: Margin::Px(4.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    let slide = presentation
        .presentation()
        .render_png(PngTarget { slide: 0 }, &RenderOptions::default())
        .unwrap();
    assert_eq!(decode(&area.png), cut(&slide.bytes, &area.bounds, 1.0));
}

fn lines_of(presentation: &PptxAgentPresentation) -> Vec<(u32, u32, f32)> {
    let rendered = presentation.presentation().render_slide(0).unwrap();
    let json = serde_json::to_value(&rendered.display_list).unwrap();
    let mut lines = Vec::new();
    for primitive in json["primitives"].as_array().unwrap() {
        for line in primitive["lines"].as_array().into_iter().flatten() {
            lines.push((
                line["start"].as_u64().unwrap() as u32,
                line["end"].as_u64().unwrap() as u32,
                line["height"].as_f64().unwrap() as f32,
            ));
        }
    }
    lines
}

#[test]
fn a_range_ending_at_a_line_start_stays_on_its_own_lines() {
    let presentation = deck_with(&textbox(2, "", 2_000_000, &["Alpha", "Beta"]));
    let snapshot = presentation.presentation().snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0].id;
    let lines = lines_of(&presentation);
    assert!(lines.len() >= 2, "{lines:?}");
    let (second_start, height) = (lines[1].0, lines[0].2);
    let rendered = presentation.presentation().render_slide(0).unwrap();
    let rects = rendered.story_bounds(story, 0, second_start);
    assert_eq!(rects.len(), 1, "{rects:?}");
    assert!(rects[0][3] <= height + 0.5);
}

#[test]
fn overflowing_text_of_a_flipped_shape_stays_inside_its_bounds() {
    let presentation = deck_with(&textbox(
        2,
        r#" flipV="1""#,
        300_000,
        &["One", "Two", "Three", "Four"],
    ));
    let snapshot = presentation.presentation().snapshot().unwrap();
    let shape = &snapshot.slides[0].shapes[0];
    let rendered = presentation.presentation().render_slide(0).unwrap();
    let bounds = rendered.shape_bounds(&shape.id).unwrap();
    let story = &shape.text_stories[0];
    let rects = rendered.story_bounds(&story.id, 0, story.length);
    assert!(!rects.is_empty());
    for rect in rects {
        assert!(
            rect[0] >= bounds[0] - 0.5 && rect[1] >= bounds[1] - 0.5,
            "{rect:?} {bounds:?}"
        );
        assert!(
            rect[0] + rect[2] <= bounds[0] + bounds[2] + 0.5,
            "{rect:?} {bounds:?}"
        );
        assert!(
            rect[1] + rect[3] <= bounds[1] + bounds[3] + 0.5,
            "{rect:?} {bounds:?}"
        );
    }
}

fn text_range(presentation: &PptxAgentPresentation, start: u32, end: u32) -> TextRange {
    let snapshot = presentation.presentation().snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    TextRange {
        slide_id: slide.id.clone(),
        shape_id: shape.id.clone(),
        story_id: shape.text_stories[0].id.clone(),
        start,
        end,
    }
}

fn text_line(presentation: &PptxAgentPresentation) -> PositionedTextLine {
    presentation
        .presentation()
        .render_slide(0)
        .unwrap()
        .display_list
        .primitives
        .into_iter()
        .find_map(|primitive| match primitive {
            Primitive::TextBox { lines, .. } => lines.into_iter().next(),
            _ => None,
        })
        .unwrap()
}

#[test]
fn the_first_rtl_character_is_located_at_its_visual_edge() {
    let text = textbox(2, "", 600_000, &["אבג ABC"]).replace("<a:p>", r#"<a:p><a:pPr rtl="1"/>"#);
    let presentation = deck_with(&text);
    let line = text_line(&presentation);
    let start = line.caret_stops[0].x;
    let next = line.caret_stops[1].x;
    assert!(start > next);
    let range = Anchor::Text(text_range(&presentation, 0, 1));
    let hit = presentation.locate(&range).unwrap().bounds;
    assert!((hit.x - f64::from(next)).abs() < 0.01, "{hit:?}");
    assert!(
        (hit.x + hit.width - f64::from(start)).abs() < 0.01,
        "{hit:?}"
    );
}

#[test]
fn a_range_ending_at_a_bidi_run_boundary_uses_its_own_run_edge() {
    let text = textbox(2, "", 600_000, &["אבגABC"]).replace("<a:p>", r#"<a:p><a:pPr rtl="1"/>"#);
    let presentation = deck_with(&text);
    let line = text_line(&presentation);
    let hebrew = line.runs.iter().find(|run| run.start == 0).unwrap();
    let range = Anchor::Text(text_range(&presentation, 0, 3));
    let hit = presentation.locate(&range).unwrap().bounds;
    assert!((hit.x - f64::from(hebrew.x)).abs() < 0.01, "{hit:?}");
    assert!(
        (hit.width - f64::from(hebrew.width)).abs() < 0.01,
        "{hit:?}"
    );
}

#[test]
fn a_rotated_text_range_and_its_carets_follow_the_visual_line() {
    let rtl = |transform| {
        textbox(2, transform, 600_000, &["אבג"]).replace("<a:p>", r#"<a:p><a:pPr rtl="1"/>"#)
    };
    let flat = deck_with(&rtl(""));
    let rotated = deck_with(&rtl(r#" rot="5400000""#));
    let line = text_line(&flat);
    let mut turned_y = Vec::new();
    for (offset, x) in [(0, line.caret_stops[0].x), (3, line.caret_stops[3].x)] {
        let flat_range = Anchor::Text(text_range(&flat, offset, offset));
        let flat_hit = flat.locate(&flat_range).unwrap().bounds;
        assert!((flat_hit.x - f64::from(x)).abs() < 0.01);
        assert_eq!(flat_hit.width, 0.0);

        let rotated_range = Anchor::Text(text_range(&rotated, offset, offset));
        let turned = rotated.locate(&rotated_range).unwrap().bounds;
        assert!((turned.width - flat_hit.height).abs() < 0.01, "{turned:?}");
        assert!(turned.height < 0.01, "{turned:?}");
        turned_y.push(turned.y);
    }
    let advance = f64::from(line.caret_stops[0].x - line.caret_stops[3].x);
    assert!((turned_y[0] - turned_y[1] - advance).abs() < 0.01);

    let range = Anchor::Text(text_range(&rotated, 0, 3));
    let hit = rotated.locate(&range).unwrap().bounds;
    assert!((hit.y - turned_y[1]).abs() < 0.01);
    assert!((hit.height - advance).abs() < 0.01);
}

#[test]
fn a_table_cell_range_is_located_inside_its_table() {
    let table = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="3000000" cy="1000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="3000000"/></a:tblGrid><a:tr h="1000000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>ABC</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#;
    let presentation = deck_with(table);
    let range = text_range(&presentation, 0, 1);
    let frame = presentation
        .locate(&Anchor::Shape(ShapeTarget {
            slide_id: range.slide_id.clone(),
            shape_id: range.shape_id.clone(),
        }))
        .unwrap()
        .bounds;
    let first = presentation.locate(&Anchor::Text(range)).unwrap().bounds;
    let full = presentation
        .locate(&Anchor::Text(text_range(&presentation, 0, 3)))
        .unwrap()
        .bounds;
    assert!(inside(&frame, &first), "{frame:?} {first:?}");
    assert!(
        first.width > 0.0 && first.width < full.width,
        "{first:?} {full:?}"
    );
}

#[test]
fn a_clipped_table_cell_range_stops_at_its_own_cell_edge() {
    let table = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="952500" y="952500"/><a:ext cx="3048000" cy="952500"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="190500"/><a:gridCol w="2857500"/></a:tblGrid><a:tr h="952500"><a:tc><a:txBody><a:bodyPr wrap="none" horzOverflow="clip" lIns="0" rIns="0"/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>WWWWWW</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#;
    let presentation = deck_with(table);
    let visible = presentation
        .locate(&Anchor::Text(text_range(&presentation, 0, 6)))
        .unwrap()
        .bounds;
    assert_eq!((visible.x, visible.width), (100.0, 20.0));

    let suffix = text_range(&presentation, 2, 6);
    let rendered = presentation.presentation().render_slide(0).unwrap();
    assert!(rendered.story_bounds(&suffix.story_id, 2, 6).is_empty());
    let error = presentation.locate(&Anchor::Text(suffix)).unwrap_err();
    assert_eq!(error.code, "INVALID_RANGE");
}

#[test]
fn a_text_anchor_rejects_a_story_from_another_shape() {
    let first = textbox(2, "", 600_000, &["ABC"]);
    let second = textbox(3, "", 600_000, &["DEF"]);
    let presentation = deck_with(&(first + &second));
    let mut range = text_range(&presentation, 0, 1);
    let snapshot = presentation.presentation().snapshot().unwrap();
    range.shape_id = snapshot.slides[0].shapes[1].id.clone();
    let error = presentation.locate(&Anchor::Text(range)).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_STORY");
}

#[test]
fn a_text_range_past_the_end_of_its_story_is_refused() {
    let presentation = deck_with(&textbox(2, "", 600_000, &["ABC"]));
    let error = |end| {
        let range = text_range(&presentation, 0, end);
        presentation.locate(&Anchor::Text(range)).err()
    };
    assert_eq!(error(3), None);
    for end in [4, u32::MAX] {
        assert_eq!(error(end).unwrap().code, "INVALID_RANGE");
    }
}

#[test]
fn a_shape_that_covers_the_slide_is_cropped_to_it() {
    let shape = |x: i32, width: u32, height: u32| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Cover"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="{width}" cy="{height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="336699"/></a:solidFill></p:spPr></p:sp>"#
        )
    };
    for (slide_height, content) in [
        (5_145_088, shape(0, 9_144_000, 5_145_088)),
        (5_143_500, shape(-95_250, 9_334_500, 5_143_500)),
    ] {
        let presentation = deck_of(slide_height, &content);
        let snapshot = presentation.presentation().snapshot().unwrap();
        let anchor = Anchor::Shape(ShapeTarget {
            slide_id: snapshot.slides[0].id.clone(),
            shape_id: snapshot.slides[0].shapes[0].id.clone(),
        });
        let area = presentation
            .render_around(&RenderAround::new(anchor))
            .unwrap();
        let slide = presentation
            .presentation()
            .render_png(PngTarget { slide: 0 }, &RenderOptions::default())
            .unwrap();
        assert_eq!(decode(&area.png), decode(&slide.bytes));
    }
}

#[test]
fn a_reversed_text_range_is_refused() {
    let presentation = deck_with(&textbox(2, "", 600_000, &["ABCD"]));
    let range = text_range(&presentation, 3, 1);
    let rendered = presentation.presentation().render_slide(0).unwrap();
    assert!(rendered.story_bounds(&range.story_id, 3, 1).is_empty());
    let error = presentation.locate(&Anchor::Text(range)).unwrap_err();
    assert_eq!(error.code, "INVALID_RANGE");
}

#[test]
fn a_nested_group_includes_its_painted_descendant() {
    let content = group(2, &group(3, &textbox(4, "", 600_000, &["Grouped"])));
    let presentation = deck_with(&content);
    let snapshot = presentation.presentation().snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let root = &slide.shapes[0];
    let leaf = &root.children[0].children[0];
    let rendered = presentation.presentation().render_slide(0).unwrap();
    let expected = rendered.shape_bounds(&leaf.id).unwrap();
    assert_eq!(rendered.shape_bounds(&root.id), Some(expected));
}

#[test]
fn a_wide_group_includes_the_bounds_of_all_its_children() {
    use std::fmt::Write as _;

    let mut children = String::new();
    for id in 3..19_003 {
        let x = id * 200;
        write!(
            children,
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="10000" cy="10000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="000000"/></a:solidFill></p:spPr></p:sp>"#,
        )
        .unwrap();
    }
    let presentation = deck_with(&group(2, &children));
    let snapshot = presentation.presentation().snapshot().unwrap();
    let root = &snapshot.slides[0].shapes[0];
    let rendered = presentation.presentation().render_slide(0).unwrap();
    let first = rendered.shape_bounds(&root.children[0].id).unwrap();
    let last = rendered
        .shape_bounds(&root.children.last().unwrap().id)
        .unwrap();
    ALLOCATIONS.set(0);
    let bounds = rendered.shape_bounds(&root.id).unwrap();
    let allocations = ALLOCATIONS.get();
    assert!(allocations < 100, "{allocations} allocations");
    assert_eq!(
        bounds,
        [first[0], first[1], last[0] + last[2] - first[0], first[3]]
    );
}

#[test]
fn text_request_and_area_wire_form() {
    let presentation = deck_with(&textbox(2, "", 600_000, &["Hello"]));
    let range = text_range(&presentation, 0, 3);
    let mut input = json!({
        "anchor": {
            "kind": "text",
            "slideId": range.slide_id,
            "shapeId": range.shape_id,
            "storyId": range.story_id,
            "start": 0,
            "end": 3,
        },
        "maxHeight": 100,
    });
    let request: RenderAround<Anchor> = serde_json::from_value(input.clone()).unwrap();
    let mut expected = RenderAround::new(Anchor::Text(range));
    expected.max_height = Some(100);
    assert_eq!(request, expected);
    input["extra"] = json!(true);
    assert!(serde_json::from_value::<RenderAround<Anchor>>(input).is_err());

    let area = presentation.render_around(&request).unwrap();
    let output = serde_json::to_value(&area).unwrap();
    assert_eq!(output["page"], 1);
    assert_eq!(output["pageCount"], 1);
    assert!(output["anchorBounds"].is_array());
    assert!(output.get("png").is_none());
}
