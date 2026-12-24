#![cfg(feature = "raster")]

use betteroffice_agents::docx::{Anchor, LabelLevel};
use betteroffice_agents::{
    DocxAgentDocument, LabelStyle, LabeledArea, Rect, RenderAround, RenderLabeled, RenderedArea,
    open_docx,
};
use betteroffice_docx::{ParagraphTarget, TextPosition, TextRange};
use docx_edit::EditTextView;
use serde_json::json;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const PNG: &[u8] = include_bytes!("assets/dot.png");

fn paragraph(id: u32, runs: &str) -> String {
    format!(r#"<w:p w14:paraId="1A0000{id:02}">{runs}</w:p>"#)
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn picture() -> &'static str {
    r#"<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Dot"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Dot"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdDot"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
}

/// A picture at the start of its paragraph that takes no room there.
fn floating(behind: bool) -> String {
    let place = |axis: &str, from: &str| {
        format!(
            r#"<wp:position{axis} relativeFrom="{from}"><wp:posOffset>0</wp:posOffset></wp:position{axis}>"#
        )
    };
    let attributes = format!(
        r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="{}" locked="0" layoutInCell="1" allowOverlap="1""#,
        u8::from(behind)
    );
    let start = format!(
        r#"<wp:anchor {attributes}><wp:simplePos x="0" y="0"/>{}{}"#,
        place("H", "column"),
        place("V", "paragraph")
    );
    picture()
        .replace(
            r#"<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">"#,
            &start,
        )
        .replace("<wp:docPr", "<wp:wrapNone/><wp:docPr")
        .replace("</wp:inline>", "</wp:anchor>")
}

fn document() -> DocxAgentDocument {
    let note = r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#;
    let tracked = [
        r#"<w:ins w:id="1" w:author="A"><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins>"#,
        r#"<w:del w:id="2" w:author="A"><w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del>"#,
        &run("words"),
    ];
    let body = [
        paragraph(1, &(run("Alpha beta") + note)),
        paragraph(2, &tracked.concat()),
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr></w:tbl>"#,
            paragraph(3, &run("Cell text"))
        ),
        paragraph(4, &(run("See ") + picture())),
        paragraph(5, r#"<w:r><w:br w:type="page"/></w:r>"#),
        paragraph(6, &run("Last page")),
    ]
    .concat();
    document_of(&body)
}

fn document_of(body: &str) -> DocxAgentDocument {
    let types = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let part = |tag: &str, content: String| {
        format!(r#"<w:{tag} xmlns:w="{W}" xmlns:w14="{W14}">{content}</w:{tag}>"#)
    };
    let parts: Vec<(&str, Vec<u8>)> = vec![
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="{types}.document.main+xml"/><Override PartName="/word/header.xml" ContentType="{types}.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="{types}.footnotes+xml"/></Types>"#).into()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#).into()),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rIdHeader" Type="{REL}/header" Target="header.xml"/><Relationship Id="rIdNotes" Type="{REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdDot" Type="{REL}/image" Target="media/dot.png"/></Relationships>"#).into()),
        ("word/document.xml", format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}" xmlns:r="{REL}"><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="6000" w:h="8000"/><w:pgMar w:top="1440" w:right="720" w:bottom="1440" w:left="720" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>"#).into()),
        ("word/header.xml", part("hdr", paragraph(8, &run("Header text"))).into()),
        ("word/footnotes.xml", part("footnotes", format!(r#"<w:footnote w:id="1">{}</w:footnote>"#, paragraph(9, &run("Note text")))).into()),
        ("word/media/dot.png", PNG.to_vec()),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, bytes)| (path.to_owned(), bytes))
        .collect();
    open_docx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn labeled(document: &DocxAgentDocument, page: u32, level: LabelLevel) -> Labeled {
    let request = RenderLabeled {
        level,
        ..RenderLabeled::new(page)
    };
    document.render_labeled(&request).unwrap()
}

type Labeled = LabeledArea<RenderedArea, Anchor>;

fn names(labeled: &Labeled) -> Vec<(String, String)> {
    let name = |anchor: &Anchor| match anchor {
        Anchor::Paragraph(target) => target.para_id.clone(),
        Anchor::Range(range) => range.start.para_id.clone(),
    };
    let regions = labeled.regions.iter();
    regions
        .map(|region| (region.label.clone(), name(&region.anchor)))
        .collect()
}

fn is_on(rect: &Rect, x: f64, y: f64) -> bool {
    (rect.x..rect.x + rect.width).contains(&x) && (rect.y..rect.y + rect.height).contains(&y)
}

fn middle(rect: &Rect) -> (f64, f64) {
    (rect.x + rect.width / 2.0, rect.y + rect.height / 2.0)
}

fn range(story: &str, id: u32, offsets: [u32; 2], view: EditTextView) -> Anchor {
    let [start, end] = offsets.map(|offset| TextPosition {
        para_id: format!("1A0000{id:02}"),
        offset,
    });
    Anchor::Range(TextRange {
        story: story.into(),
        start,
        end,
        view,
    })
}

#[test]
fn paragraphs_keep_their_number_on_every_page() {
    let document = document();
    let first = names(&labeled(&document, 1, LabelLevel::Paragraph));
    let expected = [
        ("p1", "1A000001"),
        ("p2", "1A000002"),
        ("p3", "1A000003"),
        ("p4", "1A000004"),
        ("h1", "1A000008"),
        ("n1", "1A000009"),
    ];
    assert_eq!(first, expected.map(|(a, b)| (a.to_owned(), b.to_owned())));
    let last = names(&labeled(&document, 2, LabelLevel::Paragraph));
    assert!(last.contains(&("p6".into(), "1A000006".into())));
    assert!(last.contains(&("h1".into(), "1A000008".into())));
}

#[test]
fn a_region_is_where_its_anchor_is_found_and_hit() {
    let document = document();
    let page = labeled(&document, 1, LabelLevel::Paragraph);
    for region in &page.regions {
        let found = document.locate(&region.anchor).unwrap();
        assert_eq!(found[0].bounds, region.bounds, "{}", region.label);
        let Anchor::Paragraph(target) = &region.anchor else {
            panic!("a paragraph")
        };
        // The text stands at the bottom, also beside a picture.
        let (x, y) = (region.bounds.x, region.bounds.y + region.bounds.height);
        let hit = document.hit_test(1, x + 2.0, y - 3.0).unwrap();
        let Some(Anchor::Range(range)) = hit else {
            panic!("a word at {}, not {hit:?}", region.label)
        };
        assert_eq!(range.story, target.story);
        assert_eq!(range.start.para_id, target.para_id);
    }
}

#[test]
fn a_point_finds_the_word_it_is_on_with_tracked_changes() {
    let document = document();
    use EditTextView::{Accepted, Original};
    for word in [
        range("body", 1, [0, 5], Accepted),
        range("body", 1, [6, 10], Accepted),
        range("body", 2, [0, 3], Accepted),
        range("body", 2, [0, 3], Original),
        range("body", 2, [4, 9], Accepted),
        range("fn:1", 9, [5, 9], Accepted),
    ] {
        let found = document.locate(&word).unwrap();
        let (x, y) = middle(&found[0].rects[0]);
        assert_eq!(document.hit_test(1, x, y).unwrap(), Some(word));
    }
}

#[test]
fn a_space_finds_the_paragraph_and_an_empty_place_nothing() {
    let document = document();
    let space = range("body", 1, [5, 6], EditTextView::Accepted);
    let (x, y) = middle(&document.locate(&space).unwrap()[0].bounds);
    let paragraph = Anchor::Paragraph(ParagraphTarget {
        story: "body".into(),
        para_id: "1A000001".into(),
    });
    assert_eq!(document.hit_test(1, x, y).unwrap(), Some(paragraph));
    for (x, y) in [(390.0, y), (-5.0, y), (f64::NAN, y), (200.0, 1e9)] {
        assert_eq!(document.hit_test(1, x, y).unwrap(), None, "{x} {y}");
    }
}

#[test]
fn pictures_have_labels_and_are_hit_as_one_unit() {
    let document = document();
    let page = labeled(&document, 1, LabelLevel::Image);
    let [picture] = &page.regions[..] else {
        panic!("one picture, not {:?}", page.regions)
    };
    assert_eq!(picture.label, "i1");
    let expected = range("body", 4, [4, 5], EditTextView::Accepted);
    assert_eq!(picture.anchor, expected);
    let (x, y) = middle(&picture.bounds);
    assert_eq!(document.hit_test(1, x, y).unwrap(), Some(expected));
}

#[test]
fn a_picture_is_hit_where_it_covers_text_and_text_where_it_covers_a_picture() {
    let unseen = floating(false).replace(
        r#"<a:blip r:embed="rIdDot"/>"#,
        r#"<a:blip r:embed="rIdDot"><a:alphaModFix amt="0"/></a:blip>"#,
    );
    assert!(unseen.contains("alphaModFix"));
    for (drawing, on_top) in [
        (floating(false), true),
        (floating(true), false),
        (unseen, false),
    ] {
        let document = document_of(&paragraph(1, &(run("Alpha beta") + &drawing)));
        let page = labeled(&document, 1, LabelLevel::Image);
        let [picture] = &page.regions[..] else {
            panic!("one picture, not {:?}", page.regions)
        };
        let word = range("body", 1, [0, 5], EditTextView::Accepted);
        let text = document.locate(&word).unwrap()[0].bounds;
        let (x, y) = (picture.bounds.x + 5.0, text.y + text.height / 2.0);
        assert!(is_on(&text, x, y) && is_on(&picture.bounds, x, y));
        let top = if on_top { &picture.anchor } else { &word };
        assert_eq!(document.hit_test(1, x, y).unwrap().as_ref(), Some(top));
        let below = picture.bounds.y + picture.bounds.height - 2.0;
        assert!(!is_on(&text, x, below));
        let hit = document.hit_test(1, x, below).unwrap();
        assert_eq!(hit.as_ref(), Some(&picture.anchor));
    }
}

#[test]
fn only_a_style_changes_the_image() {
    let document = document();
    let plain = document.render(1, None).unwrap();
    let mut request = RenderLabeled {
        style: LabelStyle::None,
        ..RenderLabeled::<LabelLevel>::new(1)
    };
    let page = document.render_labeled(&request).unwrap();
    assert_eq!(page.area.png, plain.png);
    assert_eq!(page.regions.len(), 6);
    request.style = LabelStyle::Both;
    assert_ne!(
        document.render_labeled(&request).unwrap().area.png,
        plain.png
    );
    request.scale = 2.0;
    let large = document.render_labeled(&request).unwrap();
    assert_eq!(large.area.width, plain.width * 2);
    assert_eq!(large.regions, page.regions);
    let wire = json!({ "page": 1, "level": "image", "style": "tag", "scale": 0.5 });
    let request: RenderLabeled<LabelLevel> = serde_json::from_value(wire.clone()).unwrap();
    assert_eq!(serde_json::to_value(&request).unwrap(), wire);
}

#[test]
fn a_page_that_does_not_exist_is_refused() {
    let document = document();
    for page in [0, 3] {
        let error = document
            .render_labeled(&RenderLabeled::<LabelLevel>::new(page))
            .unwrap_err();
        assert_eq!(error.code, "PAGE_OUT_OF_RANGE");
        let error = document.hit_test(page, 1.0, 1.0).unwrap_err();
        assert_eq!(error.code, "PAGE_OUT_OF_RANGE");
    }
}

#[test]
fn an_area_leads_back_to_its_anchor() {
    let document = document();
    let word = range("body", 2, [4, 9], EditTextView::Accepted);
    let mut around = RenderAround::new(word.clone());
    around.scale = 2.0;
    let area = document.render_around(&around).unwrap().remove(0);
    let scale = f64::from(area.scale);
    let x = area.bounds.x + f64::from(area.width) / 2.0 / scale;
    let y = area.bounds.y + f64::from(area.height) / 2.0 / scale;
    assert_eq!(document.hit_test(area.page, x, y).unwrap(), Some(word));
}

#[test]
fn a_scale_that_gives_no_image_is_refused() {
    let document = document();
    let refused = |scale: f32| {
        let request = RenderLabeled {
            scale,
            ..RenderLabeled::<LabelLevel>::new(1)
        };
        document.render_labeled(&request).unwrap_err().code
    };
    for scale in [0.0, -1.0, f32::NAN, f32::INFINITY] {
        assert_eq!(refused(scale), "INVALID_SCALE");
    }
    assert_eq!(refused(1000.0), "PAGE_TOO_LARGE");
}
