use betteroffice_agents::pptx::{Anchor, Comparison, Edit, ProposalEdit, ProposeRequest};
use betteroffice_agents::{CompareOptions, PptxAgentPresentation, open_pptx};
use betteroffice_pptx::EditCtx;

const DOT: &[u8] = include_bytes!("assets/dot.png");
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SLIDES: &str =
    r#"<p:sldId id="256" r:id="s1"/><p:sldId id="257" r:id="s2"/><p:sldId id="258" r:id="s3"/>"#;
const TWO_SLIDES: &str = r#"<p:sldId id="258" r:id="s3"/><p:sldId id="256" r:id="s1"/>"#;
const EQUATION: &str = r#"<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath></a14:m>"#;
const SECOND: &str = "<a:p><a:r><a:t>Second</a:t></a:r></a:p>";
const EXTRA: &str = r#"<p:sp><p:nvSpPr><p:cNvPr id="9" name="Extra"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>"#;
const TITLE: &str = r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="0"><a:off x="100000" y="0"/><a:ext cx="3000000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Plan for </a:t></a:r><a:r><a:rPr b="1"/><a:t>the</a:t></a:r><a:r><a:t> year</a:t></a:r></a:p><a:p><a:r><a:t>Second</a:t></a:r></a:p><a:p><a:r><a:t>Third</a:t></a:r></a:p></p:txBody></p:sp>"#;
const REST: &str = r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="5" name="Child"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="500000" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Inside</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="6" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="400000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2000000"/></a:tblGrid><a:tr h="400000"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame><p:pic><p:nvPicPr><p:cNvPr id="7" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="image"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr></p:pic><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="8" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="chart"/></a:graphicData></a:graphic></p:graphicFrame>"#;

/// Three slides, the first with one shape of each kind, after `changes` to their XML.
fn deck(changes: &[(&str, &str)]) -> PptxAgentPresentation {
    let ns = format!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{RELS}""#
    );
    let slide = |shapes: &str| {
        format!(
            r#"<p:sld {ns} show="1"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>"#
        )
    };
    let rels = |links: &[(&str, &str, &str)]| {
        let links = links.iter().map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{RELS}/{kind}" Target="{target}"/>"#)
        });
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>"#,
            links.collect::<String>()
        )
    };
    let kind = |part: &str, kind: &str| {
        format!(
            r#"<Override PartName="/ppt/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>"#
        )
    };
    let small = |text: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#
        )
    };
    let layout = |name: &str| {
        format!(
            r#"<p:sldLayout {ns}><p:cSld name="{name}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>"#
        )
    };
    let mut parts = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>{}{}{}{}{}{}{}</Types>"#,
                kind("presentation", "presentationml.presentation.main"),
                kind("slides/slide1", "presentationml.slide"),
                kind("slides/slide2", "presentationml.slide"),
                kind("slides/slide3", "presentationml.slide"),
                kind("slideLayouts/slideLayout1", "presentationml.slideLayout"),
                kind("slideLayouts/slideLayout2", "presentationml.slideLayout"),
                kind("charts/chart1", "drawingml.chart"),
            ),
        ),
        (
            "_rels/.rels",
            rels(&[("doc", "officeDocument", "ppt/presentation.xml")]),
        ),
        (
            "ppt/presentation.xml",
            format!(
                r#"<p:presentation {ns}><p:sldIdLst>{SLIDES}</p:sldIdLst><p:sldSz cx="6096000" cy="3429000"/></p:presentation>"#
            ),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            rels(&[
                ("s1", "slide", "slides/slide1.xml"),
                ("s2", "slide", "slides/slide2.xml"),
                ("s3", "slide", "slides/slide3.xml"),
            ]),
        ),
        (
            "ppt/slides/slide1.xml",
            slide(&format!("{TITLE}{REST}{EXTRA}")),
        ),
        ("ppt/slides/slide2.xml", slide(&small("Two"))),
        ("ppt/slides/slide3.xml", slide(&small("Three"))),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            rels(&[
                ("layout", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                ("image", "image", "../media/image1.png"),
                ("chart", "chart", "../charts/chart1.xml"),
            ]),
        ),
        ("ppt/slideLayouts/slideLayout1.xml", layout("Agenda")),
        ("ppt/slideLayouts/slideLayout2.xml", layout("Summary")),
        (
            "ppt/charts/chart1.xml",
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_owned(),
        ),
    ];
    for (from, to) in changes {
        let part = parts.iter_mut().find(|(_, xml)| xml.contains(from));
        let (_, xml) = part.unwrap_or_else(|| panic!("no {from}"));
        *xml = xml.replacen(from, to, 1);
    }
    let parts = parts.into_iter();
    let mut parts: Vec<_> = parts
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    parts.push(("ppt/media/image1.png".into(), DOT.to_vec()));
    parts.push(("ppt/media/image2.png".into(), [DOT, b"more"].concat()));
    open_pptx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn compare(deck: &PptxAgentPresentation, revised: &PptxAgentPresentation) -> Comparison {
    let options = CompareOptions {
        author: "Agent".into(),
        note: None,
    };
    deck.compare(revised, &options).unwrap()
}

fn accept(deck: &mut PptxAgentPresentation, requests: Vec<ProposeRequest>) {
    for request in requests {
        let id = deck.propose(request).unwrap().id;
        deck.accept(&id).unwrap();
    }
}

fn reopen(deck: &PptxAgentPresentation) -> PptxAgentPresentation {
    open_pptx(&deck.export(None).unwrap()).unwrap()
}

fn codes(found: &Comparison) -> Vec<&str> {
    found.differences.iter().map(|d| d.code.as_str()).collect()
}

fn paragraphs(count: usize, text: &str) -> String {
    (0..count)
        .map(|i| format!("<a:p><a:r><a:t>{text} {i}</a:t></a:r></a:p>"))
        .collect()
}

#[test]
fn all_requests_accepted_give_the_revised_deck() {
    let mut old = deck(&[]);
    let new = deck(&[
        ("Plan for ", "Plans 😀 for "),
        ("Third", "The third"),
        ("Inside", "Inside now"),
        ("Cell", "A cell"),
        ("Three", "3"),
        (r#"<a:off x="100000" y="0"/>"#, r#"<a:off x="7" y="8"/>"#),
        (EXTRA, ""),
        (SLIDES, TWO_SLIDES),
    ]);
    let slide = new.presentation().snapshot().unwrap().slides[1].id.clone();
    new.presentation()
        .set_slide_notes(&EditCtx::local("Editor"), &slide, "Say it slowly")
        .unwrap();
    let before = old.export(None).unwrap();
    let found = compare(&old, &new);
    assert_eq!(codes(&found), Vec::<&str>::new());
    assert!(!found.truncated);
    assert_eq!(found.requests.len(), 1);
    assert_eq!(old.export(None).unwrap(), before);
    assert!(!old.presentation().can_undo());

    accept(&mut old, found.requests);
    for old in [&old, &reopen(&old)] {
        let left = compare(old, &new);
        assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
    }
}

#[test]
fn what_no_request_can_carry_is_a_difference() {
    let swapped = format!("{EXTRA}{TITLE}{REST}");
    let all = format!("{TITLE}{REST}{EXTRA}");
    let child = REST.find("<p:sp>").unwrap()..REST.find("</p:grpSp>").unwrap();
    let row = &REST[REST.find("<a:tr ").unwrap()..REST.find("</a:tbl>").unwrap()];
    let added = row.replace("Cell", "Added");
    let before = format!("{added}{row}");
    let after = format!("{row}{added}");
    let equation = format!("<a:t>Second</a:t></a:r>{EQUATION}");
    let cases = [
        (&REST[child], "", "SHAPE_REMOVED"),
        (r#"rot="0""#, r#"rot="5400000""#, "SHAPE_PLACE"),
        (
            r#"<a:off x="500000" y="0"/>"#,
            r#"<a:off x="5" y="0"/>"#,
            "SHAPE_PLACE",
        ),
        (r#"cx="1000""#, r#"cx="2000""#, "SHAPE_PLACE"),
        (r#"b="1""#, r#"b="0""#, "TEXT_FORMAT"),
        (
            r#"<a:t>the</a:t></a:r><a:r><a:t> year"#,
            r#"<a:t>the y</a:t></a:r><a:r><a:t>ear"#,
            "TEXT_FORMAT",
        ),
        ("image1.png", "image2.png", "PICTURE"),
        ("Sales", "Costs", "GRAPHIC"),
        (row, &*before, "GRAPHIC"),
        (row, &*after, "GRAPHIC"),
        (r#"<a:tr h="400000">"#, r#"<a:tr h="500000">"#, "GRAPHIC"),
        (r#"w="12700""#, r#"w="25400""#, "SHAPE"),
        (r#"name="Child""#, r#"name="Kid""#, "SHAPE"),
        ("Agenda", "Plan", "TEMPLATE"),
        (
            "../slideLayouts/slideLayout1.xml",
            "../slideLayouts/slideLayout2.xml",
            "SLIDE",
        ),
        (
            "<p:cSld>",
            r#"<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></p:bgPr></p:bg>"#,
            "SLIDE",
        ),
        (r#"cy="3429000""#, r#"cy="3429001""#, "SLIDE_SIZE"),
        (
            "><p:sldIdLst>",
            r#" firstSlideNum="0"><p:sldIdLst>"#,
            "SLIDE_SIZE",
        ),
        (r#"show="1""#, r#"show="0""#, "SLIDE"),
        (&*all, &*swapped, "SHAPE_ORDER"),
        (
            "<a:p><a:r><a:t>Second",
            r#"<a:p><a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr><a:r><a:t>Second"#,
            "TEXT_FORMAT",
        ),
        (
            r#"<a:rPr b="1"/>"#,
            r#"<a:rPr b="1"><a:ea typeface="MS Gothic"/></a:rPr>"#,
            "TEXT_FORMAT",
        ),
        (
            r#"<a:blip r:embed="image"/>"#,
            r#"<a:blip r:embed="image"/><a:srcRect l="10000"/>"#,
            "PICTURE",
        ),
        (
            "</a:xfrm></p:spPr></p:pic>",
            r#"</a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
            "SHAPE",
        ),
        (
            "<a:bodyPr/><a:lstStyle/>",
            r#"<a:bodyPr numCol="2"/><a:lstStyle/>"#,
            "SHAPE",
        ),
        (
            "</a:ln></p:spPr>",
            r#"</a:ln><a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></p:spPr>"#,
            "SHAPE",
        ),
        ("<a:t>Second</a:t></a:r>", &*equation, "TEXT"),
    ];
    let old = deck(&[]);
    for (from, to, code) in cases {
        let found = compare(&old, &deck(&[(from, to)]));
        assert_eq!(
            (found.requests.len(), codes(&found)),
            (0, vec![code]),
            "{to}"
        );
    }
    let found = compare(&old, &deck(&[(row, &after), ("Cell", "Price")]));
    assert_eq!(codes(&found), ["TEXT", "GRAPHIC"]);
    let renumbered = deck(&[
        (
            "slideLayouts/slideLayout1.xml\"/>",
            "slideLayouts/slideLayout2.xml\"/>",
        ),
        ("Agenda", "First"),
        ("Summary", "Agenda"),
        ("First", "Summary"),
    ]);
    assert_eq!(codes(&compare(&old, &renumbered)), ["TEMPLATE"]);
    let found = compare(&deck(&[(EXTRA, "")]), &old);
    assert_eq!(
        (found.requests.len(), codes(&found)),
        (0, vec!["SHAPE_ADDED"])
    );
    let two = r#"<p:sldId id="256" r:id="s1"/><p:sldId id="258" r:id="s3"/>"#;
    let found = compare(&deck(&[(SLIDES, two)]), &old);
    assert_eq!(
        (found.requests.len(), codes(&found)),
        (0, vec!["SLIDE_ADDED"])
    );

    let new = deck(&[]);
    let slide = &new.presentation().snapshot().unwrap().slides[0].id;
    let context = EditCtx::local("Editor");
    let date = "2024-01-31T09:30:00Z";
    new.presentation()
        .add_comment(&context, slide, "Ann", "A", "Why?", date, 0, 0)
        .unwrap();
    assert_eq!(codes(&compare(&old, &new)), ["COMMENTS"]);
    assert_eq!(codes(&compare(&new, &new)), Vec::<&str>::new());
}

#[test]
fn a_gradient_stop_changes_the_shape_and_background_details_change_the_slide() {
    let gradient = r#"</a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="112233"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>"#;
    let theme = r#"<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>"#;
    let picture = r#"<p:cSld><p:bg><p:bgPr><a:blipFill><a:blip r:embed="image"/><a:srcRect l="1000"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:bgPr></p:bg>"#;
    let pattern = r#"<p:cSld><p:bg><p:bgPr><a:pattFill prst="pct5"><a:fgClr><a:srgbClr val="000000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill></p:bgPr></p:bg>"#;
    for (at, xml, from, to, code) in [
        ("</a:prstGeom>", gradient, "112233", "112244", "SHAPE"),
        ("<p:cSld>", theme, "1001", "1002", "SLIDE"),
        ("<p:cSld>", picture, "1000", "2000", "SLIDE"),
        ("<p:cSld>", pattern, "pct5", "pct10", "SLIDE"),
    ] {
        let old = deck(&[(at, xml)]);
        let new = deck(&[(at, &xml.replace(from, to))]);
        let found = compare(&old, &new);
        assert!(found.requests.is_empty());
        assert_eq!(codes(&found), [code], "{xml}");
    }
}

#[test]
fn a_cell_text_change_is_proposed_for_that_cell() {
    let found = compare(&deck(&[]), &deck(&[("Cell", "Price")]));
    assert!(found.differences.is_empty());
    assert_eq!(found.requests.len(), 1);
    assert!(matches!(
        &found.requests[0].edits[..],
        [Edit::Typed(ProposalEdit::ReplaceText { story_id, .. })]
            if story_id == "story:slide:0:256:shape:2:table:0:0"
    ));
}

#[test]
fn all_257_paragraph_changes_in_one_story_survive_acceptance_and_reopening() {
    let filled = |text| deck(&[(SECOND, &paragraphs(257, text))]);
    let (mut old, new) = (filled("old"), filled("revised"));
    let found = compare(&old, &new);
    assert_eq!((found.requests.len(), found.truncated), (9, false));
    let edits = found.requests.iter().map(|request| request.edits.len());
    assert_eq!(edits.sum::<usize>(), 257);
    assert!(found.differences.is_empty());
    accept(&mut old, found.requests);
    for old in [&old, &reopen(&old)] {
        let left = compare(old, &new);
        assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
    }
}

#[test]
fn after_256_text_edits_only_the_longer_bold_span_in_another_story_differs() {
    let filled = |text, bold: &str, plain: &str| {
        let runs =
            format!(r#"<a:r><a:rPr b="1"/><a:t>{bold}</a:t></a:r><a:r><a:t>{plain}</a:t></a:r>"#);
        deck(&[
            (SECOND, &paragraphs(256, text)),
            ("<a:r><a:t>Two</a:t></a:r>", &runs),
        ])
    };
    let old = filled("old", "a", "bc");
    let new = filled("new", "ab", "c");
    let found = compare(&old, &new);
    assert_eq!((found.requests.len(), found.truncated), (8, false));
    assert!(
        found
            .requests
            .iter()
            .all(|request| request.edits.len() == 32)
    );
    assert_eq!(codes(&found), ["TEXT_FORMAT"]);
    assert!(matches!(
        &found.differences[0].anchor,
        Some(Anchor::Shape(target)) if target.shape_id == "slide:1:257:shape:0"
    ));
}

#[test]
fn more_changes_than_can_wait_at_a_time_come_in_the_next_comparison() {
    let filled = |text: &str| {
        let shapes = (0..2_100).map(|i| {
            let id = i + 100;
            format!(
                r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>{}</p:txBody></p:sp>"#,
                paragraphs(1, text)
            )
        });
        shapes.collect::<String>()
    };
    let old = deck(&[(EXTRA, &*filled("old"))]);
    let new = deck(&[(EXTRA, &*filled("new")), (SLIDES, TWO_SLIDES)]);
    let slide = new.presentation().snapshot().unwrap().slides[0].id.clone();
    new.presentation()
        .set_slide_notes(&EditCtx::local("Editor"), &slide, "Late")
        .unwrap();
    let found = compare(&old, &new);
    assert_eq!((found.requests.len(), found.truncated), (64, true));
    let codes = codes(&found);
    assert_eq!(codes[..52], ["TEXT"; 52]);
    assert_eq!(codes[52..], ["SLIDE_REMOVED", "NOTES", "SLIDE_ORDER"]);
}

#[test]
fn a_story_with_other_paragraphs_is_replaced_as_a_whole() {
    let mut old = deck(&[]);
    let new = deck(&[(SECOND, "")]);
    let found = compare(&old, &new);
    let [request] = &found.requests[..] else {
        panic!("{:?}", found.requests)
    };
    assert!(matches!(
        request.edits[..],
        [Edit::Typed(ProposalEdit::SetStoryParagraphs { .. })]
    ));
    accept(&mut old, found.requests);
    let left = compare(&old, &new);
    assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
}

#[test]
fn grouping_or_ungrouping_a_shape_is_named_and_removes_nothing() {
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Pair"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{EXTRA}</p:grpSp>"#
    );
    let (single, grouped) = (deck(&[]), deck(&[(EXTRA, &group)]));
    for (old, new) in [(&single, &grouped), (&grouped, &single)] {
        let found = compare(old, new);
        assert_eq!(
            (found.requests.len(), codes(&found)),
            (0, vec!["SHAPE_GROUP"])
        );
    }
    let mut old = deck(&[(EXTRA, &group)]);
    let found = compare(&old, &deck(&[(EXTRA, "")]));
    assert!(matches!(
        &found.requests[0].edits[..],
        [Edit::Typed(ProposalEdit::RemoveShape { .. })]
    ));
    accept(&mut old, found.requests);
    assert!(!String::from_utf8_lossy(&part(&old, "ppt/slides/slide1.xml")).contains("Pair"));
}

fn part(deck: &PptxAgentPresentation, name: &str) -> Vec<u8> {
    let parts = ooxml_opc::unzip_parts(&deck.export(None).unwrap()).unwrap();
    let (_, bytes) = parts.into_iter().find(|(path, _)| path == name).unwrap();
    bytes
}

/// "Page 1 of 10" with the number as a field.
fn numbered(before: &str, number: u8, after: &str) -> PptxAgentPresentation {
    let xml = format!(
        r#"<a:p><a:r><a:t>{before}</a:t></a:r><a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum"><a:t>{number}</a:t></a:fld><a:r><a:t>{after}</a:t></a:r></a:p>"#
    );
    deck(&[(SECOND, &xml)])
}

#[test]
fn the_number_in_a_field_is_no_change_and_the_field_stays_one() {
    let mut old = numbered("Page ", 1, " of 10");
    let found = compare(&old, &numbered("Page ", 2, " of 10"));
    assert_eq!((found.requests.len(), codes(&found)), (0, Vec::new()));

    // Saving would lose a field with changes on both sides.
    let found = compare(&old, &numbered("Slide ", 2, " of 12"));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));

    let new = numbered("Page ", 2, " of 12");
    let found = compare(&old, &new);
    assert_eq!(codes(&found), Vec::<&str>::new());
    assert!(matches!(
        &found.requests[0].edits[..],
        [Edit::Typed(ProposalEdit::ReplaceText { text, .. })] if text == "2"
    ));
    accept(&mut old, found.requests);
    let slide = part(&old, "ppt/slides/slide1.xml");
    let slide = String::from_utf8_lossy(&slide);
    assert!(
        slide.contains(r#"type="slidenum"><a:t>1</a:t></a:fld>"#),
        "{slide}"
    );
    let left = compare(&old, &new);
    assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
}

#[test]
fn a_link_that_leads_elsewhere_is_named_and_a_text_with_links_is_not_replaced() {
    let linked = |target: &str, more: &str| {
        let chart = r#"<Relationship Id="chart""#;
        let link = format!(
            r#"<Relationship Id="link" Type="{RELS}/hyperlink" Target="https://{target}/" TargetMode="External"/>{chart}"#
        );
        let text = format!(
            r#"{more}<a:p><a:r><a:rPr><a:hlinkClick r:id="link"/></a:rPr><a:t>Read</a:t></a:r></a:p>"#
        );
        deck(&[(chart, &link), (SECOND, &text)])
    };
    let mut old = linked("a.example", "");
    let found = compare(&old, &linked("b.example", ""));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["LINK"]));
    let found = compare(&old, &linked("a.example", SECOND));
    // Only the paragraph before the linked one is new.
    assert_eq!(codes(&found), Vec::<&str>::new());
    accept(&mut old, found.requests);
    assert_eq!(
        codes(&compare(&old, &linked("a.example", SECOND))),
        Vec::<&str>::new()
    );
    let found = compare(&linked("a.example", ""), &deck(&[(SECOND, "")]));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));
}

#[test]
fn only_the_slide_that_moved_is_moved() {
    let last = r#"<p:sldId id="257" r:id="s2"/><p:sldId id="258" r:id="s3"/><p:sldId id="256" r:id="s1"/>"#;
    let (mut old, new) = (deck(&[]), deck(&[(SLIDES, last)]));
    let found = compare(&old, &new);
    assert!(matches!(
        &found.requests[0].edits[..],
        [Edit::Typed(ProposalEdit::MoveSlide { slide_id, after_slide_id: Some(after) })]
            if slide_id == "slide:0:256" && after == "slide:2:258"
    ));
    assert_eq!(codes(&found), Vec::<&str>::new());
    accept(&mut old, found.requests);
    assert_eq!(codes(&compare(&old, &new)), Vec::<&str>::new());
}

#[test]
fn what_was_added_to_the_open_deck_is_found_again_in_its_file() {
    let mut old = deck(&[]);
    let context = EditCtx::local("Editor");
    let slide = old.presentation().snapshot().unwrap().slides[1].id.clone();
    let draft = serde_json::from_value(serde_json::json!({
        "name": "New", "text": "Fresh", "style": {},
        "rect": { "x": 0, "y": 0, "width": 900000, "height": 400000 },
    }));
    old.presentation()
        .add_text_box(&context, &slide, &draft.unwrap())
        .unwrap();
    old.presentation()
        .duplicate_slide(&context, &slide, 2)
        .unwrap();
    let new = reopen(&old);
    let found = compare(&old, &new);
    assert_eq!((found.requests.len(), codes(&found)), (0, Vec::new()));

    let slides = new.presentation().snapshot().unwrap().slides;
    for slide in &slides[1..3] {
        let story = &slide.shapes[1].text_stories[0];
        new.presentation()
            .insert_text(&context, &story.id, 0, "Very ", &Default::default())
            .unwrap();
    }
    let found = compare(&old, &new);
    assert_eq!(found.requests[0].edits.len(), 2);
    accept(&mut old, found.requests);
    let left = compare(&old, &new);
    assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
}

#[test]
fn a_place_from_the_layout_moves_with_it() {
    let tree = r#"<p:cSld name="Agenda"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;
    let shape = |place: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="9" name="Head"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>{place}</p:spPr></p:sp>"#
        )
    };
    let place = |x: u32| {
        format!(r#"<a:xfrm><a:off x="{x}" y="0"/><a:ext cx="900000" cy="400000"/></a:xfrm>"#)
    };
    let filled = |x: u32, own: &str| {
        let layout = format!("{tree}{}", shape(&place(x)));
        deck(&[(tree, &layout), (EXTRA, &shape(own))])
    };
    let found = compare(&filled(5, ""), &filled(6, ""));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEMPLATE"]));
    let found = compare(&filled(5, &place(5)), &filled(5, ""));
    assert_eq!(
        (found.requests.len(), codes(&found)),
        (0, vec!["SHAPE_PLACE"])
    );
}

#[test]
fn a_cell_without_a_text_element_is_an_empty_cell() {
    let cell = "<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody></a:tc>";
    let bare = deck(&[(cell, "<a:tc><a:tcPr/></a:tc>")]);
    let empty = "<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc>";
    let empty = deck(&[(cell, empty)]);
    for (old, new) in [(&bare, &empty), (&empty, &bare)] {
        let found = compare(old, new);
        assert_eq!((found.requests.len(), codes(&found)), (0, Vec::new()));
    }
    // The engine could not save a text written into it.
    let found = compare(&bare, &deck(&[]));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));
    let mut old = empty;
    let found = compare(&old, &deck(&[]));
    accept(&mut old, found.requests);
    let left = compare(&old, &deck(&[]));
    assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
}

fn link(text: &str, to: &str) -> String {
    format!(
        r#"<a:r><a:rPr><a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump={to}"/></a:rPr><a:t>{text}</a:t></a:r>"#
    )
}

/// Runs of a paragraph: plain, bold with `*`, linked with `_` or, to another place, `^`.
fn styled(runs: &[&str]) -> String {
    let runs = runs.iter().map(|run| match run.split_at(1) {
        ("*", text) => format!(r#"<a:r><a:rPr b="1"/><a:t>{text}</a:t></a:r>"#),
        ("_", text) => link(text, "nextslide"),
        ("^", text) => link(text, "firstslide"),
        _ => format!("<a:r><a:t>{run}</a:t></a:r>"),
    });
    format!("<a:p>{}</a:p>", runs.collect::<String>())
}

#[test]
fn changed_words_keep_their_format_and_their_link() {
    let cases: [(&[&str], &[&str], usize); 6] = [
        (&["*Owner:", " Anna"], &["*Lead:", " Ben"], 2),
        (&["See ", "_the guide"], &["See ", "_the guidebook"], 1),
        (
            &["See ", "_the guide"],
            &["Look at ", "_our guide", " now"],
            0,
        ),
        (
            &["See ", "_the guide", " now"],
            &["Read ", "_our guide", " today"],
            3,
        ),
        (&["Plan"], &["Plan ", "*now", " and then"], 3),
        (&["*Due", " soon"], &["*Due:", " very soon"], 2),
    ];
    for (from, to, count) in cases {
        let mut old = deck(&[(SECOND, &styled(from))]);
        let new = deck(&[(SECOND, &styled(to))]);
        let found = compare(&old, &new);
        let edits = found.requests.iter().map(|request| request.edits.len());
        assert_eq!(edits.sum::<usize>(), count, "{to:?}");
        let expected = if count == 0 { vec!["TEXT"] } else { Vec::new() };
        assert_eq!(codes(&found), expected, "{to:?}");
        accept(&mut old, found.requests);
        for old in [&old, &reopen(&old)] {
            let left = compare(old, &new);
            assert_eq!((left.requests.len(), codes(&left)), (0, expected.clone()));
        }
    }
}

#[test]
fn a_link_that_moved_to_another_paragraph_leaves_the_text_alone() {
    let list = |items: [&[&str]; 3]| {
        let items = items.map(styled).concat();
        deck(&[(SECOND, &items)])
    };
    let link: &[&str] = &["See ", "_the guide"];
    let old = list([&["Overview"], link, &["Contact"]]);
    let found = compare(&old, &list([link, &["Contact"], &["Appendix"]]));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));

    let line = |runs: &[&str]| deck(&[(SECOND, &styled(runs))]);
    let found = compare(
        &line(&["_The guide", " and ", "^the price list"]),
        &line(&["^The price list", " and ", "_the guide"]),
    );
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));
}

#[test]
fn words_beside_an_equation_are_only_named() {
    let line = |end: &str| {
        let line =
            format!("<a:p><a:r><a:t>Speed </a:t></a:r>{EQUATION}<a:r><a:t>{end}</a:t></a:r></a:p>");
        deck(&[(SECOND, &line)])
    };
    let found = compare(&line(" rises"), &line(" falls"));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));
    let found = compare(&line(" rises"), &line(" rises"));
    assert_eq!((found.requests.len(), codes(&found)), (0, Vec::new()));
}

#[test]
fn a_group_is_resized_only_where_its_shapes_scale_with_it() {
    let group = |width: u32, inner: u32| {
        let place = format!(
            r#"<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width}" cy="1000"/><a:chOff x="0" y="0"/><a:chExt cx="{inner}" cy="1000"/></a:xfrm></p:grpSpPr>"#
        );
        let empty = r#"name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"#;
        deck(&[(&format!("{empty}<p:grpSpPr/>"), &format!("{empty}{place}"))])
    };
    let mut old = group(200_000, 200_000);
    let found = compare(&old, &group(300_000, 300_000));
    assert_eq!(
        (found.requests.len(), codes(&found)),
        (0, vec!["SHAPE_PLACE"])
    );
    let found = compare(&old, &group(300_000, 200_000));
    assert_eq!(codes(&found), Vec::<&str>::new());
    accept(&mut old, found.requests);
    let left = compare(&old, &group(300_000, 200_000));
    assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
}

#[test]
fn how_far_a_text_shrinks_to_fit_is_no_change() {
    let body = "<a:bodyPr/><a:lstStyle/>";
    let shrunk = |scale: u32| {
        let fit =
            format!(r#"<a:bodyPr><a:normAutofit fontScale="{scale}"/></a:bodyPr><a:lstStyle/>"#);
        deck(&[(body, &fit)])
    };
    let found = compare(&shrunk(90_000), &shrunk(70_000));
    assert_eq!((found.requests.len(), codes(&found)), (0, Vec::new()));
}

#[test]
fn words_beside_an_empty_field_are_only_named() {
    let line = |end: &str| {
        let line = format!(
            r#"<a:p><a:r><a:t>A</a:t></a:r><a:fld id="{{B5A0C0E0-0000-4000-8000-000000000001}}" type="datetime1"><a:t></a:t></a:fld><a:r><a:t>{end}</a:t></a:r></a:p>"#
        );
        deck(&[(SECOND, &line)])
    };
    let found = compare(&line("B"), &line("C"));
    assert_eq!((found.requests.len(), codes(&found)), (0, vec!["TEXT"]));
}

#[test]
fn a_table_with_other_rows_and_columns_is_only_named() {
    let old = &REST[REST.find("<a:tblGrid>").unwrap()..REST.find("</a:tbl>").unwrap()];
    let table = |columns: usize, texts: &str| {
        let texts: Vec<_> = texts.chars().collect();
        let rows = texts.chunks(columns).map(|row| {
            let cells = row.iter().map(|text| {
                format!("<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></a:txBody></a:tc>")
            });
            format!(r#"<a:tr h="1000">{}</a:tr>"#, cells.collect::<String>())
        });
        let grid = r#"<a:gridCol w="1000"/>"#.repeat(columns);
        let rows: String = rows.collect();
        deck(&[(old, &format!("<a:tblGrid>{grid}</a:tblGrid>{rows}"))])
    };
    let found = compare(&table(3, "abcdef"), &table(2, "abcdeg"));
    assert_eq!(
        (found.requests.len(), codes(&found)),
        (0, vec!["SHAPE_PLACE", "TEXT", "GRAPHIC"])
    );
}
