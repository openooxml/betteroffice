use super::*;

const MARKER: &str = "<!-- pptx-unsupported: a14:m -->";
const WORDS: &str = r#"<a:p><a:pPr algn="ctr"><a:buChar char="*"/></a:pPr>
    <a:r><a:t>First </a:t></a:r><eq:m/><a:r><a:t> last</a:t></a:r></a:p>
    <a:p><a:r><a:rPr b="1"/><a:t>Next</a:t></a:r><a:br/>
    <a:fld id="f" type="slidenum"><a:t>7</a:t></a:fld></a:p>"#;

fn deck(shapes: &str) -> Vec<u8> {
    let slide = format!(
        r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:eq="http://schemas.microsoft.com/office/drawing/2010/main">
        <p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>"#
    );
    let parts = [
        ("[Content_Types].xml", "<Types/>"),
        (
            "ppt/presentation.xml",
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>"#,
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
        ),
        ("ppt/slides/slide1.xml", slide.as_str()),
    ];
    ooxml_opc::rezip_parts(&parts.map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec())))
        .unwrap()
}

fn shape(id: u32, paragraphs: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/></p:nvSpPr><p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp>"#
    )
}

fn alternate(choice: &str, fallback: &str) -> String {
    format!(
        r#"<compat:AlternateContent><compat:Choice Requires="eq">{choice}</compat:Choice>
        <compat:Fallback>{fallback}</compat:Fallback></compat:AlternateContent>"#
    )
}

fn equation() -> String {
    alternate(
        &shape(2, WORDS),
        &shape(2, "<a:p><a:r><a:t>   </a:t></a:r></a:p>"),
    )
}

fn export(shapes: &str) -> PptxStructuredContent {
    export_pptx_structured(&deck(shapes), &PptxExportOptions::default()).unwrap()
}

fn markdown(content: &PptxStructuredContent) -> String {
    render_pptx_markdown(content, &PptxMarkdownOptions::default())
        .unwrap()
        .markdown
}

#[test]
fn choice_words_and_equations_keep_their_order_and_source_paths() {
    let content = export(&equation());
    let slide = &content.slides[0];
    let source = slide.provenance.as_ref().unwrap();
    let at = |path: &[u32]| PptxAnchor::SourcePart {
        part: source.part.clone(),
        part_sha256: source.part_sha256.clone(),
        path: path.to_vec(),
    };
    assert_eq!(slide.shapes.len(), 2);
    let choice = &slide.shapes[1];
    assert_eq!(choice.id, "s0.h0.c");
    assert_eq!(choice.kind, ExportShapeKind::Unknown);
    assert_eq!(choice.anchor, at(&[0, 0, 2, 0, 0]));
    let story = &choice.stories[0];
    assert_eq!(story.anchor, at(&[0, 0, 2, 0, 0, 2]));
    let first = &story.paragraphs[0];
    assert_eq!(first.anchor, at(&[0, 0, 2, 0, 0, 2, 2]));
    assert_eq!(first.alignment.as_deref(), Some("ctr"));
    assert!(first.list.is_none());
    let equation = &first.runs[1];
    assert_eq!(equation.anchor, at(&[0, 0, 2, 0, 0, 2, 2, 2]));
    assert!(
        matches!(&equation.content, ExportRunKind::Unsupported { element } if element == "a14:m")
    );
    assert!(content.diagnostics.iter().any(|d| {
        d.code == ExportDiagnosticCode::UnsupportedContent
            && d.anchor.as_ref() == Some(&equation.anchor)
    }));
    let second = &story.paragraphs[1].runs;
    assert_eq!(second[1].content, ExportRunKind::LineBreak);
    assert!(matches!(&second[2].content, ExportRunKind::Field { text, .. } if text == "7"));
    let md = markdown(&content);
    assert_eq!(md.matches("pptx-unsupported:").count(), 1);
    assert!(md.contains(&format!("First {MARKER} last")));
    assert!(md.contains("**Next**\\\n7"));
}

#[test]
fn group_visibility_and_other_shape_addresses_follow_the_fallback() {
    let group = |middle: &str, hidden: bool| {
        let before = shape(3, "<a:p><a:r><a:t>Before</a:t></a:r></a:p>");
        let after = shape(4, "<a:p><a:r><a:t>After</a:t></a:r></a:p>");
        format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group" hidden="{hidden}"/></p:nvGrpSpPr>
            <p:grpSpPr/>{before}{middle}{after}</p:grpSp>"#
        )
    };
    let wrapped = export(&group(&equation(), false));
    let plain = export(&group(&shape(2, "<a:p/>"), false));
    let children = &wrapped.slides[0].shapes[0].children;
    assert_eq!(children[2].id, "s0.h0.h1.c");
    for (index, original) in plain.slides[0].shapes[0].children.iter().enumerate() {
        let current = &children[if index == 2 { 3 } else { index }];
        assert_eq!(current.id, original.id);
        assert_eq!(current.anchor, original.anchor);
        if index != 1 {
            assert_eq!(current.stories, original.stories);
        }
    }
    let md = markdown(&wrapped);
    let at = md.find(&format!("First {MARKER} last")).unwrap();
    assert!(md.find("Before").unwrap() < at && at < md.find("After").unwrap());
    let hidden = group(&equation(), true);
    assert!(export(&hidden).slides[0].shapes.is_empty());
    let options = PptxExportOptions {
        include_hidden_shapes: Some(true),
        ..Default::default()
    };
    let shown = export_pptx_structured(&deck(&hidden), &options).unwrap();
    assert!(shown.slides[0].shapes[0].children[2].hidden);
}

#[test]
fn a_table_fallback_supplies_the_only_copy_of_its_text() {
    let table = |math: &str| {
        format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/></p:nvGraphicFramePr>
            <p:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl><a:tblGrid><a:gridCol w="2000000"/></a:tblGrid><a:tr h="300000">
            <a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Cell text</a:t></a:r>{math}</a:p></a:txBody>
            </a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
        )
    };
    let content = export(&alternate(&table("<eq:m/>"), &table("")));
    assert!(content.slides[0].shapes[0].table.is_some());
    let md = markdown(&content);
    assert_eq!(md.matches("Cell text").count(), 1);
    assert_eq!(md.matches(MARKER).count(), 1);
    assert!(
        content
            .diagnostics
            .iter()
            .any(|d| d.code == ExportDiagnosticCode::UnsupportedContent)
    );
}

#[test]
fn a_source_story_rejects_foreign_or_editable_anchors() {
    let content = export(&equation());
    let fallback = &content.slides[0].shapes[0].stories[0];
    let mut broken = content.clone();
    let run = &mut broken.slides[0].shapes[1].stories[0].paragraphs[0].runs[0];
    if let PptxAnchor::SourcePart { part_sha256, .. } = &mut run.anchor {
        part_sha256.clear();
    }
    let rejected = |content: &PptxStructuredContent| {
        assert_eq!(
            render_pptx_markdown(content, &PptxMarkdownOptions::default())
                .unwrap_err()
                .code,
            ExportFailureCode::InvalidContent
        );
    };
    rejected(&broken);
    let mut broken = content.clone();
    broken.slides[0].shapes[1].stories[0].paragraphs[0].anchor = fallback.anchor.clone();
    rejected(&broken);
    let mut broken = content.clone();
    let story = broken.slides[0].shapes[1].stories.remove(0);
    broken.slides[0].shapes[0].stories[0] = story;
    rejected(&broken);
}

#[test]
fn a_choice_requires_matching_namespaces_a_live_shape_and_source_bytes() {
    for other in [
        equation().replace("<eq:m/>", r#"<eq:m xmlns:eq="urn:other"/>"#),
        equation().replace(r#"Requires="eq""#, r#"Requires="a""#),
    ] {
        assert_eq!(export(&other).slides[0].shapes.len(), 1);
    }
    let session = DeckSession::open(&deck(&equation()), 1).unwrap();
    let joined = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 2).unwrap();
    let options = PptxExportOptions::default();
    let joined = joined.export_structured(&options).unwrap().unwrap().content;
    assert_eq!(joined.slides[0].shapes.len(), 1);
    assert!(!markdown(&joined).contains(MARKER));
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    session
        .remove_shape(&crate::EditCtx::local("test"), &slide.id, &slide.shapes[0].id)
        .unwrap();
    let deleted = session.export_structured(&options).unwrap().unwrap().content;
    assert!(deleted.slides[0].shapes.is_empty());
}

#[test]
fn choice_paragraphs_fit_the_export_limits() {
    let bytes = deck(&equation());
    let blocks = PptxExportOptions {
        max_blocks: Some(5),
        ..Default::default()
    };
    let limit = PptxExportOptions {
        max_bytes: Some(3072),
        ..Default::default()
    };
    for options in [blocks, limit] {
        let content = export_pptx_structured(&bytes, &options).unwrap();
        assert!(content.truncated);
        if let Some(limit) = options.max_bytes {
            assert!(serde_json::to_vec(&content).unwrap().len() <= limit as usize);
        }
        markdown(&content);
    }
}
