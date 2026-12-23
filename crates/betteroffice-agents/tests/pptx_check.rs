#![cfg(feature = "raster")]

use betteroffice_agents::pptx::Anchor;
use betteroffice_agents::{
    CheckRequest, CheckResult, PptxAgentPresentation, Problem, ProblemKind, attach_pptx,
};
use betteroffice_pptx::{
    EditCtx, Presentation, ShapeDraft, ShapeRect, ShapeTarget, TextRange, TextStyle,
};
use serde_json::json;

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const SLIDE: &str = "ppt/slides/slide1.xml";
const TABLE_SLIDE: &str = "ppt/slides/slide2.xml";
const LAYOUT: &str = "ppt/slideLayouts/slideLayout1.xml";
const LAYOUT_RELS: &str = "ppt/slideLayouts/_rels/slideLayout1.xml.rels";
const PICTURE: &str = "ppt/media/betteroffice-mark.png";

/// A picture on the slide layout, half off the slide.
const LOGO: &str = "<p:grpSpPr/><p:pic><p:nvPicPr><p:cNvPr id=\"7\" name=\"Logo\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"rIdLogo\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"-457200\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
const LOGO_RELATIONSHIP: &str = "<Relationship Id=\"rIdLogo\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/logo.png\"/></Relationships>";

type Parts = Vec<(String, Vec<u8>)>;

fn open(parts: &Parts) -> PptxAgentPresentation {
    let bytes = ooxml_opc::rezip_parts(parts).unwrap();
    let mut presentation = Presentation::open(&bytes).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    attach_pptx(presentation)
}

fn parts() -> Parts {
    ooxml_opc::unzip_parts(FIXTURE).unwrap()
}

/// The demo deck with the first `from` after `after` replaced in each named part.
fn patched(edits: &[(&str, &str, &str, &str)]) -> PptxAgentPresentation {
    patched_parts(parts(), edits)
}

fn patched_parts(mut parts: Parts, edits: &[(&str, &str, &str, &str)]) -> PptxAgentPresentation {
    for (part, after, from, to) in edits {
        let mut named = parts.iter_mut();
        let (_, bytes) = named.find(|(name, _)| name == part).unwrap();
        let xml = String::from_utf8(bytes.clone()).unwrap();
        let (head, tail) = xml.split_at(xml.find(after).unwrap());
        assert!(tail.contains(from), "{part} has no {from}");
        *bytes = format!("{head}{}", tail.replacen(from, to, 1)).into_bytes();
    }
    open(&parts)
}

fn context() -> EditCtx {
    EditCtx::local("check")
}

fn shape(deck: &PptxAgentPresentation, slide: usize, name: &str) -> ShapeTarget {
    let snapshot = deck.presentation().snapshot().unwrap();
    let slide = &snapshot.slides[slide];
    let mut shapes = slide.shapes.iter();
    ShapeTarget {
        slide_id: slide.id.clone(),
        shape_id: shapes.find(|it| it.name == name).unwrap().id.clone(),
    }
}

fn add_text(deck: &PptxAgentPresentation, name: &str, rect: [i64; 4], text: &str) -> ShapeTarget {
    let slide = deck.presentation().slide_ids().unwrap()[0].clone();
    let [x, y, width, height] = rect;
    let draft = ShapeDraft {
        name: name.to_owned(),
        rect: ShapeRect {
            x,
            y,
            width,
            height,
        },
        text: text.to_owned(),
        style: TextStyle {
            font_size_pt: Some(24.0),
            ..TextStyle::default()
        },
        autofit: None,
        text_insets: None,
        text_anchor: None,
    };
    let receipt = deck.presentation().add_text_box(&context(), &slide, &draft);
    ShapeTarget {
        slide_id: slide,
        shape_id: receipt.unwrap().shape_id,
    }
}

/// A picture that stands after the table of the second slide.
fn picture(id: u32, name: &str, x: i64) -> String {
    format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId{name}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
    )
}

/// The second slide with the pictures One and Two, which hold `one` and `two`.
fn with_pictures(one: &[u8], two: &[u8]) -> PptxAgentPresentation {
    let shapes = format!(
        "</p:graphicFrame>{}{}",
        picture(92, "One", 0),
        picture(93, "Two", 1_828_800)
    );
    let relationships = ["One", "Two"].map(|name| {
        format!(
            r#"<Relationship Id="rId{name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{name}.png"/>"#
        )
    });
    let relationships = format!("{}</Relationships>", relationships.concat());
    let mut parts = parts();
    parts.push(("ppt/media/One.png".into(), one.to_vec()));
    parts.push(("ppt/media/Two.png".into(), two.to_vec()));
    let rels = "ppt/slides/_rels/slide2.xml.rels";
    patched_parts(
        parts,
        &[
            (TABLE_SLIDE, "<p:graphicFrame", "</p:graphicFrame>", &shapes),
            (rels, "<Relationships", "</Relationships>", &relationships),
        ],
    )
}

/// An EMF file with one black triangle.
fn metafile() -> Vec<u8> {
    let mut words = vec![0_i32; 22];
    for (at, word) in [
        (0, 1),
        (1, 88),
        (4, 99),
        (5, 99),
        (8, 10_000),
        (9, 10_000),
        (10, 0x464D_4520),
        (14, 4),
        (18, 100),
        (19, 100),
        (20, 100),
        (21, 100),
    ] {
        words[at] = word;
    }
    words.extend([39, 24, 1, 0, 0, 0]);
    words.extend([37, 12, 1]);
    words.extend([86, 40, 0, 0, 0, 0, 3, 0, 50, 100 << 16]);
    words.extend([14, 20, 0, 0, 0]);
    words.iter().flat_map(|word| word.to_le_bytes()).collect()
}

fn check(deck: &PptxAgentPresentation) -> CheckResult<Anchor> {
    deck.check(&CheckRequest::default()).unwrap()
}

fn on(result: &CheckResult<Anchor>, target: &ShapeTarget) -> Vec<ProblemKind> {
    let anchor = Some(Anchor::Shape(target.clone()));
    let problems = result.problems.iter().filter(|it| it.anchor == anchor);
    problems.map(|it| it.kind.clone()).collect()
}

fn kinds(result: &CheckResult<Anchor>, kind: &ProblemKind) -> usize {
    result.problems.iter().filter(|it| it.kind == *kind).count()
}

const CRAMPED: [i64; 4] = [914_400, 914_400, 1_371_600, 228_600];
const WORDS: &str = "This sentence is far too long for a box of this small size, so it wraps";

#[test]
fn the_demo_deck_has_one_problem_its_table_off_the_slide() {
    let deck = open(&parts());
    let result = check(&deck);
    assert_eq!(result.total, 1, "{:?}", result.problems);
    let table = shape(&deck, 1, "Architecture table fixture");
    assert_eq!(on(&result, &table), [ProblemKind::ShapeOffSlide]);
    assert_eq!(result.page_count, Some(3));
}

#[test]
fn a_box_too_small_for_its_text_is_reported_until_it_was_seen() {
    let deck = open(&parts());
    let before = check(&deck);
    let small = add_text(&deck, "Cramped", CRAMPED, WORDS);
    let after = CheckRequest {
        since: Some(before.baseline),
        ..CheckRequest::default()
    };
    let result = deck.check(&after).unwrap();
    assert_eq!(result.problems.len(), 1, "{:?}", result.problems);
    let shown = serde_json::to_value(&result.problems[0]).unwrap();
    assert_eq!(shown["kind"], json!({ "type": "textOverflow" }));
    assert_eq!(shown["ref"], small.shape_id);
    assert_eq!(shown["anchor"]["kind"], "shape");
    assert_eq!(shown["page"], 1);
    let detail = shown["detail"].as_str().unwrap();
    assert!(detail.contains("of height, its box leaves"), "{detail}");
    let problem: Problem<Anchor> = serde_json::from_value(shown).unwrap();
    assert_eq!(problem, result.problems[0]);

    let mut later = CheckRequest {
        since: Some(result.baseline),
        ..CheckRequest::default()
    };
    assert_eq!(deck.check(&later).unwrap().problems, []);
    let slide = shape(&deck, 0, "Title");
    deck.presentation()
        .move_shape(
            &context(),
            &slide.slide_id,
            &slide.shape_id,
            762_000,
            1_219_300,
        )
        .unwrap();
    let again = deck.check(&later).unwrap().problems;
    assert_eq!(again.len(), 1, "{again:?}");
    assert!(again[0].preexisting);
    later.since = None;
    assert!(!deck.check(&later).unwrap().problems[0].preexisting);
}

#[test]
fn text_cut_off_at_its_box_is_reported() {
    for overflow in ["clip", "ellipsis"] {
        let bounds = "<a:bodyPr vertOverflow=\"OVERFLOW\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"><a:noAutofit/></a:bodyPr>";
        let small = "</p:sp><p:sp><p:nvSpPr><p:cNvPr id=\"93\" name=\"Small box\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"914400\" y=\"914400\"/><a:ext cx=\"1828800\" cy=\"228600\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr><p:txBody>BOUNDS<a:p><a:r><a:rPr lang=\"en-US\" sz=\"1800\"><a:latin typeface=\"Arial\"/></a:rPr><a:t>Several words that need more than one line</a:t></a:r></a:p></p:txBody></p:sp>";
        let small = small.replace("BOUNDS", &bounds.replace("OVERFLOW", overflow));
        let deck = patched(&[(SLIDE, "<p:sp>", "</p:sp>", &small)]);
        let small = shape(&deck, 0, "Small box");
        assert_eq!(on(&check(&deck), &small), [ProblemKind::TextOverflow]);
    }
}

#[test]
fn a_line_that_leaves_its_box_at_the_side_is_reported() {
    let title = "name=\"Title\"";
    let deck = patched(&[
        (SLIDE, title, "cx=\"6096000\"", "cx=\"2000000\""),
        (SLIDE, title, "wrap=\"square\"", "wrap=\"none\""),
    ]);
    let title = shape(&deck, 0, "Title");
    let result = check(&deck);
    assert_eq!(on(&result, &title), [ProblemKind::TextOverflow]);
    let anchor = Some(Anchor::Shape(title));
    let problem = result.problems.iter().find(|it| it.anchor == anchor);
    let detail = &problem.unwrap().detail;
    assert!(detail.contains("past the side of its box"), "{detail}");
}

#[test]
fn shrunk_text_is_reported_below_the_asked_size() {
    let fit = "anchor=\"t\"><a:normAutofit fontScale=\"20000\"/></a:bodyPr>";
    let deck = patched(&[(SLIDE, "name=\"Title\"", "anchor=\"t\"/>", fit)]);
    let title = shape(&deck, 0, "Title");
    assert_eq!(on(&check(&deck), &title), [ProblemKind::TextShrunkBelow]);
    let mut request = CheckRequest::default();
    request.options.min_font_pt = 5.0;
    assert_eq!(on(&deck.check(&request).unwrap(), &title), []);
}

#[test]
fn a_line_that_leaves_its_table_cell_is_reported() {
    let table = "<a:tbl>";
    let deck = patched(&[
        (
            TABLE_SLIDE,
            "<p:graphicFrame",
            "<a:off x=\"12192000\" y=\"6858000\"/><a:ext cx=\"1\" cy=\"1\"/>",
            "<a:off x=\"0\" y=\"2743200\"/><a:ext cx=\"6096000\" cy=\"1828800\"/>",
        ),
        (
            TABLE_SLIDE,
            table,
            "<a:bodyPr/>",
            "<a:bodyPr wrap=\"none\"/>",
        ),
        (
            TABLE_SLIDE,
            table,
            "<a:t>Layer</a:t>",
            "<a:t>A label that is far wider than its column</a:t>",
        ),
    ]);
    let table = shape(&deck, 1, "Architecture table fixture");
    let result = check(&deck);
    assert_eq!(on(&result, &table), [ProblemKind::TextOverflow]);
    let mut details = result.problems.iter().map(|it| &it.detail);
    assert!(
        details.any(|it| it.starts_with("the text in row 1, column 1 of the table reaches")),
        "{:?}",
        result.problems
    );
}

#[test]
fn shapes_off_the_slide_are_found_by_what_they_paint() {
    let deck = patched(&[
        (
            SLIDE,
            "name=\"Cobalt rail\"",
            "<a:xfrm>",
            "<a:xfrm rot=\"5400000\">",
        ),
        (
            TABLE_SLIDE,
            "<p:graphicFrame",
            "<a:off x=\"",
            "<a:off x=\"9",
        ),
    ]);
    let rail = shape(&deck, 0, "Cobalt rail");
    let result = check(&deck);
    assert_eq!(on(&result, &rail), [ProblemKind::ShapeOffSlide]);
    let table = result.problems.iter().filter(|it| it.page == Some(2));
    let table: Vec<_> = table.map(|it| &it.kind).collect();
    assert!(table.contains(&&ProblemKind::ShapeOffSlide), "{table:?}");
}

#[test]
fn what_lies_over_the_words_of_the_title_is_reported() {
    let title = "<p:nvPr><p:ph type=\"title\"/></p:nvPr>";
    let deck = patched(&[(SLIDE, "name=\"Title\"", "<p:nvPr/>", title)]);
    assert_eq!(kinds(&check(&deck), &ProblemKind::OverlapsTitle), 0);
    let label = add_text(
        &deck,
        "Label",
        [914_400, 1_371_600, 2_000_000, 500_000],
        "Label",
    );
    assert_eq!(on(&check(&deck), &label), [ProblemKind::OverlapsTitle]);

    let picture = shape(&deck, 0, "Media fixture");
    let presentation = deck.presentation();
    let ids = (&picture.slide_id, &picture.shape_id);
    presentation
        .move_shape(&context(), ids.0, ids.1, 914_400, 1_371_600)
        .unwrap();
    presentation
        .resize_shape(&context(), ids.0, ids.1, 500_000, 500_000)
        .unwrap();
    assert_eq!(on(&check(&deck), &picture), [ProblemKind::OverlapsTitle]);
    presentation
        .send_shape_to_back(&context(), ids.0, ids.1)
        .unwrap();
    assert_eq!(on(&check(&deck), &picture), []);
}

#[test]
fn an_empty_frame_around_the_title_does_not_hide_it() {
    let title = "<p:nvPr><p:ph type=\"title\"/></p:nvPr>";
    let frame = "</p:sp><p:sp><p:nvSpPr><p:cNvPr id=\"94\" name=\"Frame\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"LEFT\" y=\"1066800\"/><a:ext cx=\"6400800\" cy=\"2286000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln></p:spPr></p:sp>";
    let unsure =
        "Not checked: whether outlines without a fill cross the title (places: 1, first: slide 1).";
    for (left, crossed) in [("609600", false), ("1828800", true)] {
        let deck = patched(&[
            (SLIDE, "name=\"Title\"", "<p:nvPr/>", title),
            (
                SLIDE,
                "name=\"Title\"",
                "</p:sp>",
                &frame.replace("LEFT", left),
            ),
        ]);
        let result = check(&deck);
        assert_eq!(on(&result, &shape(&deck, 0, "Frame")), []);
        let warned = result.warnings.iter().any(|it| it == unsure);
        assert_eq!(warned, crossed, "{left} {:?}", result.warnings);
    }
}

#[test]
fn a_picture_without_usable_data_is_reported() {
    let mut missing = parts();
    missing.retain(|(name, _)| name != PICTURE);
    let mut broken = parts();
    let mut named = broken.iter_mut();
    named.find(|(name, _)| name == PICTURE).unwrap().1 = b"no picture".to_vec();
    for parts in [missing, broken] {
        let deck = open(&parts);
        let picture = shape(&deck, 0, "Media fixture");
        assert_eq!(on(&check(&deck), &picture), [ProblemKind::PictureNotDrawn]);
    }
}

#[test]
fn a_broken_picture_among_others_is_new_when_it_is_another_one() {
    let good = parts().into_iter().find(|(name, _)| name == PICTURE);
    let (good, bad) = (good.unwrap().1, b"no picture");
    let undrawn = ProblemKind::PictureNotDrawn;
    let deck = with_pictures(&good, bad);
    let result = check(&deck);
    assert_eq!(kinds(&result, &undrawn), 1, "{:?}", result.problems);

    let since = |deck: PptxAgentPresentation| {
        let request = CheckRequest {
            since: Some(result.baseline.clone()),
            ..CheckRequest::default()
        };
        let problems = deck.check(&request).unwrap().problems;
        problems.into_iter().map(|it| it.kind).collect::<Vec<_>>()
    };
    assert_eq!(since(with_pictures(&good, bad)), []);
    let empty = CheckRequest {
        since: Some(check(&with_pictures(&good, b"")).baseline),
        ..CheckRequest::default()
    };
    let swapped = with_pictures(b"", &good).check(&empty).unwrap();
    assert_eq!(kinds(&swapped, &undrawn), 1);
    assert_eq!(
        since(with_pictures(bad, &good)),
        [ProblemKind::PictureNotDrawn]
    );

    let request = CheckRequest {
        anchors: Some(vec![Anchor::Shape(shape(&deck, 1, "One"))]),
        ..CheckRequest::default()
    };
    let result = deck.check(&request).unwrap();
    assert_eq!(kinds(&result, &undrawn), 0);
    let unsure =
        "Not checked: which pictures of a slide cannot be drawn (places: 1, first: slide 2).";
    assert_eq!(result.warnings, [unsure]);
}

#[test]
fn a_picture_that_is_drawn_as_shapes_has_its_place() {
    let mut parts = parts();
    let mut named = parts.iter_mut();
    named.find(|(name, _)| name == PICTURE).unwrap().1 = metafile();
    let title = "<p:nvPr><p:ph type=\"title\"/></p:nvPr>";
    let deck = patched_parts(parts, &[(SLIDE, "name=\"Title\"", "<p:nvPr/>", title)]);
    let picture = shape(&deck, 0, "Media fixture");
    assert_eq!(on(&check(&deck), &picture), []);
    for (x, y, problem) in [
        (-457_200, 0, ProblemKind::ShapeOffSlide),
        (914_400, 1_371_600, ProblemKind::OverlapsTitle),
    ] {
        let presentation = deck.presentation();
        let ids = (&picture.slide_id, &picture.shape_id);
        presentation
            .move_shape(&context(), ids.0, ids.1, x, y)
            .unwrap();
        presentation
            .resize_shape(&context(), ids.0, ids.1, 914_400, 914_400)
            .unwrap();
        assert_eq!(on(&check(&deck), &picture), [problem]);
    }
}

#[test]
fn a_layout_picture_that_is_drawn_as_shapes_is_named() {
    let mut parts = parts();
    parts.push(("ppt/media/logo.png".into(), metafile()));
    let logo = (LAYOUT, "<p:spTree", "<p:grpSpPr/>", LOGO);
    let end = "</Relationships>";
    let relationship = (LAYOUT_RELS, "<Relationships", end, LOGO_RELATIONSHIP);
    let warnings = check(&patched_parts(parts, &[logo, relationship])).warnings;
    let shared = "Not checked: what looks wrong in SmartArt and in shapes of the slide layouts";
    let named = warnings.iter().any(|it| it.starts_with(shared));
    assert!(named, "{warnings:?}");
}

#[test]
fn a_picture_of_the_layout_is_reported_on_every_slide_that_shows_it() {
    let mut parts = parts();
    parts.push(("ppt/media/logo.png".into(), b"no picture".to_vec()));
    let deck = patched_parts(
        parts,
        &[
            (LAYOUT, "<p:spTree", "<p:grpSpPr/>", LOGO),
            (
                LAYOUT_RELS,
                "<Relationships",
                "</Relationships>",
                LOGO_RELATIONSHIP,
            ),
        ],
    );
    let result = check(&deck);
    let undrawn = result.problems.iter();
    let undrawn = undrawn.filter(|it| it.kind == ProblemKind::PictureNotDrawn);
    // The first slide has a picture of its own that can be drawn.
    let pages: Vec<_> = undrawn.map(|it| (it.page, it.anchor.is_none())).collect();
    let all = [(Some(1), true), (Some(2), true), (Some(3), true)];
    assert_eq!(pages, all, "{:?}", result.problems);
    let shared = "Not checked: what looks wrong in SmartArt and in shapes of the slide layouts (places: 3, first: slide 1).";
    let warnings = &result.warnings;
    assert!(warnings.iter().any(|it| it == shared), "{warnings:?}");
}

#[test]
fn a_picture_in_a_table_cell_is_reported_at_its_table() {
    let rels = "ppt/slides/_rels/slide2.xml.rels";
    let fill = "<a:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rIdCell\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></a:tcPr>";
    let relationships = "<Relationship Id=\"rIdCell\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/cell.png\"/><Relationship Id=\"rIdMark\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/betteroffice-mark.png\"/></Relationships>";
    let good = "</p:graphicFrame><p:pic><p:nvPicPr><p:cNvPr id=\"92\" name=\"Good picture\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rIdMark\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
    let solid = "<a:solidFill><a:srgbClr val=\"172036\"/></a:solidFill></a:tcPr>";
    let cell = [
        (TABLE_SLIDE, "<a:tcPr>", solid, fill),
        (rels, "<Relationships", "</Relationships>", relationships),
    ];
    let beside = (TABLE_SLIDE, "<p:graphicFrame", "</p:graphicFrame>", good);
    // The table of the demo deck lies off the slide.
    let placed = (
        TABLE_SLIDE,
        "<p:graphicFrame",
        "<a:off x=\"12192000\" y=\"6858000\"/><a:ext cx=\"1\" cy=\"1\"/>",
        "<a:off x=\"0\" y=\"2743200\"/><a:ext cx=\"6096000\" cy=\"1828800\"/>",
    );
    let mut with_data = parts();
    with_data.push(("ppt/media/cell.png".into(), b"no picture".to_vec()));
    let undrawn = &ProblemKind::PictureNotDrawn;
    for parts in [parts(), with_data.clone()] {
        let deck = patched_parts(parts, &[cell[0], cell[1], placed]);
        let table = shape(&deck, 1, "Architecture table fixture");
        assert!(on(&check(&deck), &table).contains(undrawn));
    }
    let deck = patched_parts(with_data, &[cell[0], cell[1], placed, beside]);
    let result = check(&deck);
    assert_eq!(kinds(&result, undrawn), 1, "{:?}", result.problems);
    assert_eq!(on(&result, &shape(&deck, 1, "Good picture")), []);

    // What a table off the slide holds hides no other picture.
    let mut broken = parts();
    let mut named = broken.iter_mut();
    named.find(|(name, _)| name == PICTURE).unwrap().1 = b"no picture".to_vec();
    let deck = patched_parts(broken, &[cell[0], cell[1], beside]);
    let picture = shape(&deck, 1, "Good picture");
    assert_eq!(on(&check(&deck), &picture), [ProblemKind::PictureNotDrawn]);
}

#[test]
fn an_object_that_cannot_be_drawn_is_reported() {
    let object = "</p:graphicFrame><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"91\" name=\"Lost object\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"914400\" y=\"914400\"/><a:ext cx=\"914400\" cy=\"914400\"/></p:xfrm><a:graphic><a:graphicData uri=\"urn:unknown\"/></a:graphic></p:graphicFrame>";
    let deck = patched(&[(TABLE_SLIDE, "<p:graphicFrame", "</p:graphicFrame>", object)]);
    let object = shape(&deck, 1, "Lost object");
    assert_eq!(on(&check(&deck), &object), [ProblemKind::PictureNotDrawn]);
}

#[test]
fn a_link_to_a_slide_that_is_gone_is_reported() {
    let relationship = "<Relationship Id=\"rIdJump\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slide3.xml\"/></Relationships>";
    let shared = &relationship.replace("slide3.xml", "../slides/slide3.xml");
    let link = "<a:hlinkClick xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdJump\" action=\"ppaction://hlinksldjump\"/></a:rPr>";
    let rels = [
        "ppt/slides/_rels/slide1.xml.rels",
        "ppt/slides/_rels/slide2.xml.rels",
    ];
    let deck = patched(&[
        (SLIDE, "name=\"Title\"", "</a:rPr>", link),
        (rels[0], "<Relationships", "</Relationships>", relationship),
        (TABLE_SLIDE, "<a:tbl", "</a:rPr>", link),
        (rels[1], "<Relationships", "</Relationships>", relationship),
        (LAYOUT_RELS, "<Relationships", "</Relationships>", shared),
    ]);
    let broken = &ProblemKind::BrokenLink;
    assert_eq!(kinds(&check(&deck), broken), 0);
    let slides = deck.presentation().slide_ids().unwrap();
    deck.presentation()
        .delete_slide(&context(), &slides[2])
        .unwrap();
    let result = check(&deck);
    assert_eq!(kinds(&result, broken), 2, "{:?}", result.problems);
    let title = shape(&deck, 0, "Title");
    assert_eq!(on(&result, &title), [ProblemKind::BrokenLink]);
    let unsure = |result: &CheckResult<Anchor>| {
        let mut warnings = result.warnings.iter();
        warnings.any(|it| it.starts_with("Not checked: slide 1 still points to a deleted slide"))
    };
    assert!(!unsure(&result), "{:?}", result.warnings);
    let layout = "Not checked: links on slide layouts to deleted slides";
    let mut warnings = result.warnings.iter();
    assert!(
        warnings.any(|it| it.starts_with(layout)),
        "{:?}",
        result.warnings
    );
    let mut request = CheckRequest {
        anchors: Some(vec![Anchor::Shape(shape(&deck, 0, "Media fixture"))]),
        ..CheckRequest::default()
    };
    assert!(unsure(&deck.check(&request).unwrap()));
    request.anchors = Some(vec![Anchor::Shape(shape(&deck, 0, "Title"))]);
    assert!(!unsure(&deck.check(&request).unwrap()));
    deck.presentation()
        .remove_shape(&context(), &title.slide_id, &title.shape_id)
        .unwrap();
    let result = check(&deck);
    assert_eq!(kinds(&result, broken), 1);
    assert!(unsure(&result), "{:?}", result.warnings);
}

#[test]
fn a_link_without_its_target_in_the_file_is_named() {
    let link = |id: &str, action: &str| {
        format!(
            r#"<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{id}" action="ppaction://{action}"/></a:rPr>"#
        )
    };
    let lost =
        "Not checked: links whose target is missing from the file (places: 1, first: slide 1).";
    for (link, named) in [
        (link("rIdLost", "hlinksldjump"), true),
        (link("", "hlinksldjump"), true),
        (link("", "&#104;linksldjump"), true),
        (link("", "hlinkshowjump?jump=nextslide"), false),
    ] {
        let deck = patched(&[(SLIDE, "name=\"Title\"", "</a:rPr>", &link)]);
        let warned = check(&deck).warnings.iter().any(|it| it == lost);
        assert_eq!(warned, named, "{link}");
    }
}

#[test]
fn a_font_that_is_not_there_is_named_once_with_a_warning() {
    let face = "typeface=\"No Such Face\"";
    let deck = patched(&[
        (SLIDE, "name=\"Title\"", "typeface=\"Arial\"", face),
        (SLIDE, "name=\"Subtitle\"", "typeface=\"Arial\"", face),
        (TABLE_SLIDE, "<a:tbl", "typeface=\"Arial\"", face),
    ]);
    let result = check(&deck);
    let fonts = result.problems.iter().filter(|it| {
        matches!(&it.kind, ProblemKind::FontSubstituted { requested, .. } if requested == "No Such Face")
    });
    let fonts: Vec<_> = fonts.collect();
    assert_eq!(fonts.len(), 1, "{fonts:?}");
    assert_eq!((fonts[0].page, &fonts[0].anchor), (Some(1), &None));
    assert_eq!(result.warnings.len(), 1);

    let deck = patched(&[(SLIDE, "name=\"Subtitle\"", "typeface=\"Arial\"", face)]);
    let scoped = |name: &str| {
        let request = CheckRequest {
            anchors: Some(vec![Anchor::Shape(shape(&deck, 0, name))]),
            ..CheckRequest::default()
        };
        let problems = deck.check(&request).unwrap().problems;
        let mut kinds = problems.into_iter().map(|it| it.kind);
        kinds.any(|it| matches!(it, ProblemKind::FontSubstituted { .. }))
    };
    assert!(scoped("Subtitle"));
    assert!(!scoped("Title"));
    let request = CheckRequest {
        anchors: Some(vec![Anchor::Shape(shape(&deck, 0, "Title"))]),
        ..CheckRequest::default()
    };
    let unsure = "Not checked: which text of a slide is drawn with a stand-in font (places: 1, first: slide 1).";
    assert_eq!(deck.check(&request).unwrap().warnings, [unsure]);
}

#[test]
fn anchors_bound_the_check() {
    let deck = open(&parts());
    let small = add_text(&deck, "Cramped", CRAMPED, WORDS);
    let other = add_text(&deck, "Cramped too", CRAMPED, WORDS);
    let story = deck.presentation().snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|it| it.id == small.shape_id)
        .unwrap()
        .text_stories[0]
        .id
        .clone();
    let scoped = |slide_id: &str, shape_id: &str| CheckRequest {
        anchors: Some(vec![Anchor::Text(TextRange {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            story_id: story.clone(),
            start: 0,
            end: 3,
        })]),
        ..CheckRequest::default()
    };
    let result = deck
        .check(&scoped(&small.slide_id, &small.shape_id))
        .unwrap();
    assert_eq!(on(&result, &small), [ProblemKind::TextOverflow]);
    assert_eq!(on(&result, &other), []);
    assert_eq!(on(&check(&deck), &other), [ProblemKind::TextOverflow]);
    let code = |slide: &str, shape: &str| deck.check(&scoped(slide, shape)).unwrap_err().code;
    assert_eq!(code("gone", &small.shape_id), "UNKNOWN_SLIDE");
    assert_eq!(code(&small.slide_id, "gone"), "UNKNOWN_SHAPE");
}

#[test]
fn a_changed_number_of_slides_is_reported() {
    let deck = open(&parts());
    let before = check(&deck).baseline;
    let slides = deck.presentation().slide_ids().unwrap();
    deck.presentation()
        .delete_slide(&context(), &slides[2])
        .unwrap();
    let request = CheckRequest {
        since: Some(before),
        ..CheckRequest::default()
    };
    let changed = ProblemKind::PageCountChanged {
        before: 3,
        after: 2,
    };
    let problems = deck.check(&request).unwrap().problems;
    assert_eq!(problems.len(), 1, "{problems:?}");
    assert_eq!(problems[0].kind, changed);
}
