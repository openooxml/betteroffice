#![cfg(feature = "raster")]

use betteroffice_agents::docx::Anchor;
use betteroffice_agents::{
    CheckRequest, CheckResult, DocxAgentDocument, Problem, ProblemKind, Severity, attach_docx,
};
use betteroffice_docx::{Document, ParagraphTarget};
use serde_json::json;

const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#;

const TEXT_BOX: &str = r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="Text Box 31"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn paragraph(id: u32, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id:08X}">{content}</w:p>"#)
}

fn heading(id: u32) -> String {
    let properties = r#"<w:pPr><w:outlineLvl w:val="0"/></w:pPr>"#;
    paragraph(id, &format!("{properties}{}", run("Heading")))
}

fn table(width: u32, cell: &str) -> String {
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="{width}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>"#
    )
}

fn picture(relationship: &str, inches: u32) -> String {
    let width = inches * 914_400;
    format!(
        r#"<w:r><w:drawing><wp:inline><wp:extent cx="{width}" cy="914400"/><wp:docPr id="7" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{relationship}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    )
}

fn png() -> Vec<u8> {
    let mut out = Vec::new();
    let mut encoder = png::Encoder::new(&mut out, 2, 2);
    encoder.set_color(png::ColorType::Rgb);
    let mut writer = encoder.write_header().unwrap();
    writer.write_image_data(&[200; 12]).unwrap();
    writer.finish().unwrap();
    out
}

/// A document with a header; `rIdGood` is a picture and `rIdBad` one that is no picture.
fn open_with_header(body: &str, header: &str) -> DocxAgentDocument {
    let pictures = |content: &str| {
        let gone = r##"Target="#Gone" TargetMode="External"/>"##;
        let gone = match content.contains("rIdGone") {
            true => format!(r#"<Relationship Id="rIdGone" Type="{REL}/hyperlink" {gone}"#),
            false => String::new(),
        };
        format!(
            r#"<Relationship Id="rIdGood" Type="{REL}/image" Target="media/good.png"/><Relationship Id="rIdBad" Type="{REL}/image" Target="media/bad.png"/>{gone}"#
        )
    };
    let relationships = |inner: &str| {
        let xmlns = "http://schemas.openxmlformats.org/package/2006/relationships";
        format!(r#"<Relationships xmlns="{xmlns}">{inner}</Relationships>"#).into_bytes()
    };
    let types = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let parts: Vec<(String, Vec<u8>)> = vec![
        (
            "[Content_Types].xml".into(),
            format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="{types}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="{types}.header+xml"/></Types>"#).into_bytes(),
        ),
        (
            "_rels/.rels".into(),
            relationships(&format!(
                r#"<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>"#
            )),
        ),
        (
            "word/document.xml".into(),
            format!(r#"<w:document {NAMESPACES}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#).into_bytes(),
        ),
        (
            "word/_rels/document.xml.rels".into(),
            relationships(&format!(
                r#"{}<Relationship Id="rIdHeader" Type="{REL}/header" Target="header1.xml"/>"#,
                pictures(body)
            )),
        ),
        (
            "word/header1.xml".into(),
            format!("<w:hdr {NAMESPACES}>{header}</w:hdr>").into_bytes(),
        ),
        (
            "word/_rels/header1.xml.rels".into(),
            relationships(&pictures(header)),
        ),
        ("word/media/good.png".into(), png()),
        ("word/media/bad.png".into(), b"no picture".to_vec()),
    ];
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut document = Document::open(&bytes).unwrap();
    for bold in [false, true] {
        for family in ["Calibri", "Times New Roman"] {
            document
                .register_font(family, bold, false, CARLITO)
                .unwrap();
        }
    }
    attach_docx(document)
}

fn open(body: &str) -> DocxAgentDocument {
    open_with_header(body, &paragraph(0x900, &run("Header")))
}

fn check(document: &DocxAgentDocument) -> CheckResult<Anchor> {
    document.check(&CheckRequest::default()).unwrap()
}

fn found(document: &DocxAgentDocument) -> Vec<(ProblemKind, u32)> {
    let problems = check(document).problems.into_iter();
    problems
        .filter_map(|it| {
            let id = u32::from_str_radix(&it.reference?, 16).unwrap();
            Some((it.kind, id))
        })
        .collect()
}

fn anchor(story: &str, id: u32) -> Anchor {
    Anchor::Paragraph(ParagraphTarget {
        story: story.to_owned(),
        para_id: format!("{id:08X}"),
    })
}

#[test]
fn a_table_past_the_text_area_is_named_by_its_first_paragraph() {
    let cell = |id| paragraph(id, &run("Cell"));
    let body = |wide| {
        format!(
            "{}{}{}{}{}",
            paragraph(1, &run("Text")),
            table(9_360 + 216, &cell(2)),
            paragraph(3, &run("Text")),
            table(wide, &cell(4)),
            paragraph(5, "")
        )
    };
    assert_eq!(found(&open(&body(9_000))), []);
    let document = open(&body(12_000));
    let result = check(&document);
    assert_eq!(result.problems.len(), 1, "{:?}", result.problems);
    let shown = serde_json::to_value(&result.problems[0]).unwrap();
    assert_eq!(shown["kind"], json!({ "type": "tableWiderThanPage" }));
    assert_eq!(shown["ref"], "00000004");
    assert_eq!(shown["severity"], "error");
    assert_eq!(shown["page"], 1);
    let detail = shown["detail"].as_str().unwrap();
    assert!(detail.contains("the text area is 468 pt"), "{detail}");
    let problem: Problem<Anchor> = serde_json::from_value(shown).unwrap();
    assert_eq!(problem, result.problems[0]);
    let place = document.locate(problem.anchor.as_ref().unwrap()).unwrap();
    assert_eq!(place[0].page, 1);
}

#[test]
fn inline_pictures_are_measured_in_every_story() {
    let header = paragraph(0x900, &picture("rIdGood", 7));
    let body = format!(
        "{}{}{}",
        paragraph(1, &picture("rIdGood", 7)),
        paragraph(2, &picture("rIdGood", 3)),
        table(9_000, &paragraph(3, &picture("rIdGood", 7)))
    );
    let document = open_with_header(&format!("{body}{}", paragraph(4, "")), &header);
    let mut wide = found(&document);
    wide.sort_by_key(|(_, id)| *id);
    let expected = [1, 3, 0x900].map(|id| (ProblemKind::ImageWiderThanPage, id));
    assert_eq!(wide, expected);
}

#[test]
fn a_picture_that_cannot_be_drawn_names_its_paragraph() {
    let header = paragraph(0x900, &picture("rIdBad", 1));
    let body = format!(
        "{}{}",
        paragraph(1, &picture("rIdBad", 1)),
        paragraph(2, &picture("rIdGood", 1))
    );
    let mut undrawn = found(&open_with_header(&body, &header));
    undrawn.sort_by_key(|(_, id)| *id);
    let expected = [1, 0x900].map(|id| (ProblemKind::PictureNotDrawn, id));
    assert_eq!(undrawn, expected);
}

#[test]
fn an_effect_that_is_not_drawn_is_reported_once() {
    let glow = r#"<w:r><w:rPr><w14:glow w14:rad="63500"><w14:srgbClr w14:val="FF0000"/></w14:glow><w14:reflection w14:blurRad="6350" w14:stA="55000" w14:stPos="0" w14:endA="300" w14:endPos="45500" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/></w:rPr><w:t>Shiny</w:t></w:r>"#;
    let document = open(&[paragraph(1, glow), paragraph(2, glow)].concat());
    let request = CheckRequest {
        anchors: Some(vec![anchor("body", 1)]),
        ..CheckRequest::default()
    };
    let unsure =
        "Not checked: which blocks have the effects that are not drawn (places: 1, first: page 1).";
    assert_eq!(document.check(&request).unwrap().warnings, [unsure]);
    let result = check(&document);
    let effects = result.problems.iter();
    let effects: Vec<_> = effects
        .filter(|it| matches!(it.kind, ProblemKind::EffectNotDrawn { .. }))
        .collect();
    assert_eq!(effects.len(), 1, "{:?}", result.problems);
    assert_eq!((&effects[0].anchor, effects[0].page), (&None, Some(1)));
}

#[test]
fn a_page_that_cannot_be_painted_does_not_end_the_check() {
    let pattern = r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:pattFill prst="pct20"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>"#;
    let plain = r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#;
    let shape = TEXT_BOX.replace(plain, pattern);
    let link = format!(
        r#"<w:hyperlink w:anchor="Gone">{}</w:hyperlink>"#,
        run("Link")
    );
    let document = open(&[paragraph(1, &shape), paragraph(2, &link)].concat());
    assert_eq!(found(&document), [(ProblemKind::BrokenLink, 2)]);
    let warnings = check(&document).warnings;
    let mut starts = [
        "Page 1 cannot be painted: ",
        "Not checked: the pictures and fonts of pages",
    ]
    .iter();
    assert!(
        starts.all(|start| warnings.iter().any(|it| it.starts_with(start))),
        "{warnings:?}"
    );
}

#[test]
fn a_heading_alone_at_the_foot_of_a_page_is_reported() {
    let filler = |count| {
        (0..count)
            .map(|id| paragraph(0x100 + id, &run("Line")))
            .collect::<String>()
    };
    let long = run(&"word ".repeat(600));
    let gap = paragraph(3, "");
    let mut alone = 0;
    for (lines, between) in (30..60).flat_map(|lines| [(lines, ""), (lines, &*gap)]) {
        let body = format!(
            "{}{}{between}{}",
            filler(lines),
            heading(1),
            paragraph(2, &long)
        );
        let document = open(&body);
        let page = |id| document.locate(&anchor("body", id)).unwrap()[0].page;
        let split = page(1) < page(2);
        alone += u32::from(split);
        let expected = [(ProblemKind::HeadingAtPageBottom, 1)];
        assert_eq!(found(&document), &expected[..usize::from(split)], "{lines}");
    }
    assert!(alone > 0);
}

#[test]
fn a_run_of_empty_paragraphs_is_reported_at_its_start() {
    let empty = |ids: std::ops::Range<u32>| ids.map(|id| paragraph(id, "")).collect::<String>();
    let text = paragraph(0x50, &run("Text"));
    let document = open(&format!("{}{text}{}", empty(1..3), empty(0x10..0x13)));
    assert_eq!(found(&document), [(ProblemKind::EmptyParagraphRun, 0x10)]);
    assert_eq!(check(&document).problems[0].severity, Severity::Info);
}

#[test]
fn links_and_references_need_their_bookmark() {
    let link = |name| {
        format!(
            r#"<w:hyperlink w:anchor="{name}">{}</w:hyperlink>"#,
            run("Link")
        )
    };
    let field = |code: &str| {
        format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {code} \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            run("Text")
        )
    };
    let marked = format!(
        r#"<w:bookmarkStart w:id="1" w:name="Here"/>{}<w:bookmarkEnd w:id="1"/>"#,
        run("Marked")
    );
    let body = [
        paragraph(1, &marked),
        paragraph(2, &link("here")),
        paragraph(3, &field("REF Here")),
        paragraph(4, &link("_top")),
        paragraph(5, &link("Gone")),
        paragraph(6, &field("REF Gone")),
        table(9_000, &paragraph(7, &link("Gone"))),
        paragraph(8, &field(r#"HYPERLINK \l "Here""#)),
        paragraph(9, &field(r#"HYPERLINK \l "Gone""#)),
        paragraph(10, &field(r#"HYPERLINK "https://example.com" \l "Gone""#)),
        paragraph(11, &field(r#"HYPERLINK \l"Gone""#)),
        // Text about a bookmark is none; one in markup that is kept as it is counts.
        paragraph(12, &run(r#"&lt;w:bookmarkStart w:name="Gone"/&gt;"#)),
        paragraph(13, &run("bookmarkStart name=“Gone”>")),
        paragraph(
            14,
            &TEXT_BOX.replace(
                "<w:p>",
                r#"<w:p><w:bookmarkStart w:id="2" w:name="Boxed"/>"#,
            ),
        ),
        paragraph(15, &link("Boxed")),
        paragraph(16, &field(r#"HYPERLINK \n \l "Gone""#)),
        paragraph(17, &field(r#"HYPERLINK "\\server" \l "Gone""#)),
        paragraph(18, &field(r"\REF Here")),
    ];
    let expected = [
        (ProblemKind::BrokenLink, 5),
        (ProblemKind::BrokenReference, 6),
        (ProblemKind::BrokenLink, 7),
        (ProblemKind::BrokenLink, 9),
        (ProblemKind::BrokenLink, 11),
        (ProblemKind::BrokenLink, 16),
    ];
    assert_eq!(found(&open(&body.concat())), expected);
}

#[test]
fn paragraphs_the_export_cannot_read_are_named_in_a_warning() {
    let link = r#"<w:hyperlink w:anchor="Gone"><w:r><w:t>Link</w:t></w:r></w:hyperlink>"#;
    let tracked = r#"<w:pPr><w:rPr><w:ins w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>"#;
    let body = [
        paragraph(1, &run("Text")),
        paragraph(2, &format!("{tracked}{link}")),
        paragraph(3, &run("Text")),
        paragraph(4, &run("Text")),
    ];
    let document = open(&body.concat());
    let unread = |anchors: Option<Vec<Anchor>>| {
        let request = CheckRequest {
            anchors,
            ..CheckRequest::default()
        };
        let warnings = document.check(&request).unwrap().warnings;
        warnings
            .into_iter()
            .find(|it| it.starts_with("Not checked: blocks"))
    };
    let warning = unread(None).unwrap();
    assert!(
        warning.contains("the first is paragraph 00000002 in body"),
        "{warning}"
    );
    assert!(unread(Some(vec![anchor("body", 2)])).is_some());
    assert_eq!(unread(Some(vec![anchor("body", 1)])), None);
}

#[test]
fn what_the_check_does_not_look_at_is_said() {
    let vml = |inner: &str| {
        format!(r#"<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">{inner}</w:pict></w:r>"#)
    };
    let shape = |inner: &str| {
        format!(r#"<v:shape id="Old" style="width:72pt;height:36pt">{inner}</v:shape>"#)
    };
    let old = shape(&format!(
        "<v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox>",
        paragraph(90, &run("Boxed"))
    ));
    let image = shape(r#"<v:imagedata r:id="rIdGood"/>"#);
    let group = format!(r#"<v:group style="width:144pt;height:72pt">{image}{old}</v:group>"#);
    let control = format!(
        "<w:sdt><w:sdtPr/><w:sdtContent>{}</w:sdtContent></w:sdt>",
        picture("rIdGood", 9)
    );
    let nested = table(
        4000,
        &format!(
            "{}{}",
            table(20_000, &paragraph(91, &run("Text"))),
            paragraph(92, "")
        ),
    );
    let (head, tail) = TEXT_BOX.split_once("<wps:txbx>").unwrap();
    let shape_only = format!("{head}{}", tail.split_once("</wps:txbx>").unwrap().1);
    let link = r#"<wp:docPr id="7" name="Picture"><a:hlinkClick r:id="rIdGone"/></wp:docPr>"#;
    let linked = picture("rIdGood", 1).replace(r#"<wp:docPr id="7" name="Picture"/>"#, link);
    let links = "links on pictures to bookmarks";
    let inside = "text boxes, shapes, and embedded objects";
    let tables = "the width of tables in headers, footers, notes, and other tables";
    let width = "the width of floating pictures and of those in fields and controls";
    for (content, what, first) in [
        (TEXT_BOX.to_owned(), inside, "paragraph 00000002 in body"),
        (shape_only, inside, "paragraph 00000002 in body"),
        (vml(&old), inside, "paragraph 00000002 in body"),
        (
            vml(&group),
            "what embedded objects hold besides their picture",
            "paragraph 00000002 in body",
        ),
        (control, width, "page 1"),
        (nested, tables, "page 1"),
        (linked, links, "#Gone"),
    ] {
        let content = if what == tables {
            content
        } else {
            paragraph(2, &content)
        };
        let document = open(&[paragraph(1, &run("Text")), content].concat());
        let warnings = check(&document).warnings;
        let expected = format!("Not checked: {what} (places: 1, first: {first}).");
        assert!(warnings.contains(&expected), "{expected} {warnings:?}");
        let request = CheckRequest {
            anchors: Some(vec![anchor("body", 1)]),
            ..CheckRequest::default()
        };
        // These two are only known for the whole document.
        if ![links, "what embedded objects hold besides their picture"].contains(&what) {
            assert_eq!(document.check(&request).unwrap().warnings, [""; 0]);
        }
    }
}

#[test]
fn a_link_on_a_picture_in_a_header_is_named_too() {
    let link = r#"<wp:docPr id="7" name="Picture"><a:hlinkClick r:id="rIdGone"/></wp:docPr>"#;
    let linked = picture("rIdGood", 1).replace(r#"<wp:docPr id="7" name="Picture"/>"#, link);
    let document = open_with_header(&paragraph(1, &run("Text")), &paragraph(2, &linked));
    let expected = "Not checked: links on pictures to bookmarks (places: 1, first: a header, footer, or note).";
    assert_eq!(check(&document).warnings, [expected]);
}

#[test]
fn a_header_table_is_measured_only_by_its_text() {
    let wide = table(20_000, &paragraph(91, &run("Text")));
    let document = open_with_header(&paragraph(1, &run("Text")), &(wide + &paragraph(92, "")));
    let warnings = check(&document).warnings;
    let expected = "Not checked: the width of tables in headers, footers, notes, and other tables (places: 1, first: page 1).";
    assert!(warnings.iter().any(|it| it == expected), "{warnings:?}");
}

#[test]
fn a_later_check_reports_what_an_edit_changed() {
    let wide = |id| table(12_000, &paragraph(id, &run("Cell")));
    let body = format!(
        "{}{}{}{}",
        wide(1),
        paragraph(2, &run("Text")),
        wide(3),
        paragraph(4, "")
    );
    let mut document = open(&body);
    let before = check(&document);
    assert_eq!(before.problems.len(), 2);
    let mut request = CheckRequest {
        since: Some(before.baseline),
        ..CheckRequest::default()
    };
    assert_eq!(document.check(&request).unwrap().problems, []);

    let edit = |document: &mut DocxAgentDocument, id: &str, text: &str| {
        let document = document.document_mut();
        document.replace_paragraph_text(id, text).unwrap();
    };
    edit(&mut document, "00000003", "Changed");
    let after = document.check(&request).unwrap();
    assert_eq!(after.problems.len(), 1, "{:?}", after.problems);
    assert_eq!(after.problems[0].reference.as_deref(), Some("00000003"));
    assert!(after.problems[0].preexisting);

    let stored = serde_json::to_string(&after.baseline).unwrap();
    request.since = Some(serde_json::from_str(&stored).unwrap());
    edit(&mut document, "00000002", &"word ".repeat(2_000));
    let grown = document.check(&request).unwrap();
    assert_eq!(grown.problems.len(), 1, "{:?}", grown.problems);
    let ProblemKind::PageCountChanged { before, after } = grown.problems[0].kind else {
        panic!("{:?}", grown.problems);
    };
    assert_eq!((before, Some(after)), (1, grown.page_count));
}

#[test]
fn anchors_bound_the_check_to_their_blocks() {
    let wide = |id| table(12_000, &paragraph(id, &run("Cell")));
    let body = format!(
        "{}{}{}{}",
        wide(1),
        paragraph(2, ""),
        wide(3),
        paragraph(4, "")
    );
    let document = open(&body);
    let scoped = |story: &str, id| CheckRequest {
        anchors: Some(vec![anchor(story, id)]),
        ..CheckRequest::default()
    };
    let problems = check(&document).problems;
    let Some(Anchor::Paragraph(first)) = &problems[0].anchor else {
        panic!("{problems:?}");
    };
    let result = document.check(&scoped(&first.story, 1)).unwrap();
    assert_eq!(result.problems, problems[..1]);
    assert_eq!(document.check(&scoped("body", 2)).unwrap().total, 0);
    let error = document.check(&scoped("body", 99)).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_REF");
}

#[test]
fn a_font_that_is_not_there_brings_a_warning() {
    let face = r#"<w:r><w:rPr><w:rFonts w:ascii="No Such Face" w:hAnsi="No Such Face"/></w:rPr><w:t>Text</w:t></w:r>"#;
    let result = check(&open(&paragraph(1, face)));
    let fonts = result.problems.iter().filter(|it| {
        matches!(&it.kind, ProblemKind::FontSubstituted { requested, .. } if requested == "No Such Face")
    });
    assert_eq!(fonts.count(), 1, "{:?}", result.problems);
    assert_eq!(result.warnings.len(), 1);
}
