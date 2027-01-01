use betteroffice_docx::{
    BlockContent, Document, InlineNode, LayoutInput, ParagraphContent, ParseLimits, RunContent,
    get_paragraph_text,
};

fn sample_docx() -> Vec<u8> {
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/document.xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p w14:paraId="11111111"><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:pPr><w:r><w:t>Hello DOCX</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p w14:paraId="22222222"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p w14:paraId="33333333"><w:r><w:t>Second section</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#.to_vec(),
        ),
        (
            "word/header1.xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p w14:paraId="44444444"><w:r><w:t>Native header</w:t></w:r></w:p></w:hdr>"#.to_vec(),
        ),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn opens_edits_saves_and_reopens_typed_structure() {
    let mut document = Document::open(&sample_docx()).unwrap();
    let structure = document.structure();
    assert_eq!(structure.body_paragraphs, 3);
    assert_eq!(structure.body_tables, 1);
    assert_eq!(structure.sections, 2);
    assert_eq!(structure.headers, 1);
    assert_eq!(document.headers()[0].1.content.len(), 1);
    assert_eq!(
        get_paragraph_text(document.paragraph("11111111").unwrap()),
        "Hello DOCX"
    );

    let receipt = document
        .replace_paragraph_text("11111111", "Edited natively")
        .unwrap();
    assert_eq!(receipt.range.unwrap().start.para, "11111111");

    let saved = document.save().unwrap();
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(reopened.structure(), structure);
    assert_eq!(
        get_paragraph_text(reopened.paragraph("11111111").unwrap()),
        "Edited natively"
    );
    assert_eq!(reopened.tables().len(), 1);
    assert_eq!(reopened.sections().len(), 2);
    assert_eq!(reopened.headers().len(), 1);
}

#[test]
fn negative_revision_ids_survive_an_unrelated_edit() {
    let document = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="11111111"><w:ins w:id="-3" w:author="Editor" w:date="2025-01-01T00:00:00Z"><w:r><w:t>Inserted</w:t></w:r></w:ins></w:p><w:p w14:paraId="22222222"><w:del w:id="-7" w:author="Editor" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>Deleted</w:delText></w:r></w:del></w:p><w:p w14:paraId="33333333"><w:r><w:t>Third</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#;
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        ("word/document.xml".to_owned(), document.to_vec()),
    ];
    let source = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("33333333", "Third edited")
        .unwrap();
    let saved = document.save().unwrap();
    let xml = String::from_utf8(
        ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .into_iter()
            .find(|(name, _)| name == "word/document.xml")
            .unwrap()
            .1,
    )
    .unwrap();
    assert!(xml.contains(r#"<w:ins w:id="-3""#), "{xml}");
    assert!(xml.contains(r#"<w:del w:id="-7""#), "{xml}");
    assert!(xml.contains("Third edited"), "{xml}");
    let reopened = Document::open(&saved).unwrap();
    for (para_id, expected) in [("11111111", -3.0), ("22222222", -7.0)] {
        let paragraph = reopened.paragraph(para_id).unwrap();
        let [ParagraphContent::Tracked(change)] = paragraph.content.as_slice() else {
            panic!("expected a tracked change in {para_id}");
        };
        assert_eq!(change.info.id, expected, "{para_id}");
    }
}

fn assert_send_sync<T: Send + Sync>() {}

/// `Document` backs language bindings (`#[pyclass]` requires `Send`), so this
/// gate is permanent under every feature combination.
#[test]
fn document_is_send_and_sync() {
    assert_send_sync::<Document>();
}

#[test]
fn foreign_package_returns_not_a_word_document() {
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "xl/workbook.xml".to_owned(),
            br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#.to_vec(),
        ),
    ];
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let Err(error) = Document::open(&bytes) else {
        panic!("a foreign package opened as a Word document");
    };
    assert!(matches!(
        &error,
        betteroffice_docx::Error::NotAWordDocument(message) if message.starts_with("not a Word document")
    ));
    assert!(error.to_string().starts_with("not a Word document"));
}

#[test]
fn open_with_limits_rejects_a_document_over_budget() {
    let bytes = sample_docx();
    let limits = ParseLimits {
        max_paragraphs: 2,
        ..ParseLimits::default()
    };
    let Err(error) = Document::open_with_limits(&bytes, &limits) else {
        panic!("a 3-paragraph document parsed under a 2-paragraph budget");
    };
    assert!(
        error.to_string().contains("paragraph"),
        "unexpected error: {error}"
    );
    assert_eq!(
        Document::open_with_limits(&bytes, &ParseLimits::default())
            .unwrap()
            .structure()
            .body_paragraphs,
        3
    );
}

#[test]
fn lays_out_typed_input_and_builds_a_display_list() {
    let document = Document::open(&sample_docx()).unwrap();
    let input: LayoutInput = serde_json::from_str(include_str!(
        "../../docx-layout/tests/fixtures/single-page-multi-paragraph.input.json"
    ))
    .unwrap();
    let result = document.layout(input).unwrap();
    assert_eq!(result.layout.pages.len(), 1);
    assert_eq!(result.display_list.pages.len(), 1);
    assert!(!result.display_list.pages[0].primitives.is_empty());
}

const DAMAGED_CHART: &[u8] = b"<c:chartSpace><c:chart></c:chartSpace>";

/// A document whose only chart part cannot be read.
fn damaged_chart_docx() -> Vec<u8> {
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/document.xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><w:body><w:p w14:paraId="11111111"><w:r><w:t>Hello DOCX</w:t></w:r></w:p><w:p w14:paraId="22222222"><w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#.to_vec(),
        ),
        ("word/charts/chart1.xml".to_owned(), DAMAGED_CHART.to_vec()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Declining to read a chart part must not stop the package from carrying it:
/// an untouched save still writes the source bytes back.
#[test]
fn an_unreadable_chart_part_survives_a_save_byte_for_byte() {
    let bytes = damaged_chart_docx();
    let document = Document::open(&bytes).unwrap();
    assert_eq!(document.structure().body_paragraphs, 2);
    assert_eq!(
        get_paragraph_text(document.paragraph("11111111").unwrap()),
        "Hello DOCX"
    );
    assert!(document.model().charts.is_empty());

    let before = ooxml_opc::unzip_parts(&bytes).unwrap();
    let after = ooxml_opc::unzip_parts(&document.save().unwrap()).unwrap();
    let part_bytes = |parts: &[(String, Vec<u8>)]| {
        parts
            .iter()
            .find(|(path, _)| path == "word/charts/chart1.xml")
            .map(|(_, bytes)| bytes.clone())
            .unwrap()
    };
    assert_eq!(part_bytes(&after), DAMAGED_CHART);
    assert_eq!(part_bytes(&after), part_bytes(&before));
    assert_eq!(
        after.iter().map(|(path, _)| path).collect::<Vec<_>>(),
        before.iter().map(|(path, _)| path).collect::<Vec<_>>()
    );
}

const CHART_DRAWING: &str = r#"<w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId5"/></a:graphicData></a:graphic></wp:inline></w:drawing>"#;

const STORY_NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart""#;

/// A Word-shaped package whose body, header and footnote each hold the same
/// chart drawing, and whose `rId1` is the styles part Word always puts there.
fn charted_story_docx(chart_part: Option<&[u8]>) -> Vec<u8> {
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "word/styles.xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#.to_vec(),
        ),
        (
            "word/document.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {STORY_NAMESPACES}><w:body><w:p w14:paraId="11111111"><w:r><w:t>Hello DOCX</w:t></w:r></w:p><w:p w14:paraId="33333333"><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:p w14:paraId="22222222"><w:r>{CHART_DRAWING}</w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"#
            )
            .into_bytes(),
        ),
        (
            "word/header1.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {STORY_NAMESPACES}><w:p w14:paraId="44444444"><w:r><w:t>Native header</w:t></w:r></w:p><w:p w14:paraId="55555555"><w:r>{CHART_DRAWING}</w:r></w:p></w:hdr>"#
            )
            .into_bytes(),
        ),
        (
            "word/footnotes.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {STORY_NAMESPACES}><w:footnote w:id="-1" w:type="separator"><w:p w14:paraId="77777777"><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p w14:paraId="66666666"><w:r><w:t>Note text</w:t></w:r><w:r>{CHART_DRAWING}</w:r></w:p></w:footnote></w:footnotes>"#
            )
            .into_bytes(),
        ),
    ];
    if let Some(bytes) = chart_part {
        parts.push(("word/charts/chart1.xml".to_owned(), bytes.to_vec()));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The drawings in `content` no chart was read for.
fn opaque_drawings(content: &[BlockContent]) -> usize {
    content
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .flat_map(|paragraph| &paragraph.content)
        .filter_map(|item| match item {
            ParagraphContent::Inline(InlineNode::Run(run)) => Some(run),
            _ => None,
        })
        .flat_map(|run| &run.content)
        .filter(|item| matches!(item, RunContent::OpaqueDrawing { .. }))
        .count()
}

fn saved_part(parts: &[(String, Vec<u8>)], path: &str) -> String {
    parts
        .iter()
        .find(|(name, _)| name == path)
        .map(|(_, bytes)| String::from_utf8_lossy(bytes).into_owned())
        .unwrap_or_else(|| panic!("{path} is not in the package"))
}

/// A drawing whose chart part the parser has no chart for must stay opaque:
/// reading it as a picture would invent a `<a:blip r:embed="rId1"/>`, and in a
/// Word-shaped package `rId1` is the styles part. A full save replays the
/// drawing verbatim, exactly as it replays a chart it did read.
fn assert_no_stray_picture(chart_part: Option<&[u8]>) {
    let bytes = charted_story_docx(chart_part);
    let mut document = Document::open(&bytes).unwrap();
    assert_eq!(document.structure().body_paragraphs, 3);
    assert!(document.model().charts.is_empty());
    for story in [
        document.model().body.content.clone(),
        document.headers()[0].1.content.clone(),
        document.model().footnotes[0].content.clone(),
    ] {
        assert_eq!(opaque_drawings(&story), 1);
    }

    document
        .replace_paragraph_text("11111111", "Edited natively")
        .unwrap();
    let saved = document.save().unwrap();

    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    for path in [
        "word/document.xml",
        "word/header1.xml",
        "word/footnotes.xml",
    ] {
        let xml = saved_part(&parts, path);
        assert!(xml.contains(CHART_DRAWING), "{path} lost its drawing");
        assert!(!xml.contains("pic:pic"), "{path} gained a picture");
        assert!(!xml.contains("a:blip"), "{path} gained a picture");
        assert!(
            !xml.contains(r#"r:embed="rId1""#),
            "{path} embeds the styles part"
        );
    }
    assert!(saved_part(&parts, "word/document.xml").contains("Edited natively"));
    assert_eq!(
        chart_part,
        parts
            .iter()
            .find(|(path, _)| path == "word/charts/chart1.xml")
            .map(|(_, bytes)| bytes.as_slice())
    );

    let reopened = Document::open(&saved).unwrap();
    assert_eq!(reopened.structure(), document.structure());
    assert_eq!(opaque_drawings(&reopened.model().body.content), 1);
    assert_eq!(
        get_paragraph_text(reopened.paragraph("11111111").unwrap()),
        "Edited natively"
    );
}

#[test]
fn an_unreadable_chart_part_writes_no_picture_in_any_story() {
    assert_no_stray_picture(Some(DAMAGED_CHART));
}

#[test]
fn an_absent_chart_part_writes_no_picture_in_any_story() {
    assert_no_stray_picture(None);
}

const BAR_CHART: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sales</c:v></c:tx><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#;

#[cfg(all(feature = "raster", feature = "fonts-latin"))]
#[test]
fn read_pages_reads_the_body_chart_once_without_header_or_note_values() {
    let source = charted_story_docx(Some(BAR_CHART));
    let document = Document::open(&source).unwrap();
    let read = document.read_pages(0, None).unwrap();
    assert!(read.pages[0].charts.is_empty());
    let charts = &read.pages[1].charts;
    assert_eq!(charts.len(), 1);
    assert_eq!(charts[0].categories, ["Q1"]);
    assert_eq!(charts[0].series.len(), 1);
    assert_eq!(charts[0].series[0].name.as_deref(), Some("Sales"));
    assert_eq!(charts[0].series[0].values, [Some(2.0)]);
    assert_eq!(document.save().unwrap(), source);
}

/// The charted runs in `content`.
fn chart_runs(content: &[BlockContent]) -> usize {
    content
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .flat_map(|paragraph| &paragraph.content)
        .filter_map(|item| match item {
            ParagraphContent::Inline(InlineNode::Run(run)) => Some(run),
            _ => None,
        })
        .flat_map(|run| &run.content)
        .filter(|item| matches!(item, RunContent::Chart { .. }))
        .count()
}

fn stories(document: &Document) -> [Vec<BlockContent>; 3] {
    [
        document.model().body.content.clone(),
        document.headers()[0].1.content.clone(),
        document.model().footnotes[0].content.clone(),
    ]
}

/// A model edit the writer never reads, so the save takes the full write.
fn take_the_full_write(document: &mut Document) {
    let BlockContent::Paragraph(paragraph) = &mut document.model_mut().body.content[0] else {
        panic!("paragraph");
    };
    std::sync::Arc::make_mut(paragraph).list_rendering = Some(
        serde_json::from_str(
            r#"{"marker":"","level":0,"numId":0,"isBullet":false,"numFmt":"","levelNumFmts":[]}"#,
        )
        .unwrap(),
    );
}

/// A chart the parser did read is placed by its `w:drawing`, which a save
/// replays verbatim: the chart part, its relationship and the drawing all
/// come back on reopen, in the body, a header and a footnote alike. The one
/// finding is the note writer moving the root's chart binding onto the
/// `w:footnote` element, as it does for any foreign markup in a note.
#[test]
fn a_chart_survives_a_full_write_in_every_story() {
    let bytes = charted_story_docx(Some(BAR_CHART));
    let mut document = Document::open(&bytes).unwrap();
    assert!(!document.model().charts.is_empty());
    for story in stories(&document) {
        assert_eq!(chart_runs(&story), 1);
    }

    take_the_full_write(&mut document);
    let saved = document.save().unwrap();
    let before = ooxml_opc::unzip_parts(&bytes).unwrap();
    let after = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(
        ooxml_fidelity::roundtrip_findings(&before, &after).unwrap(),
        vec!["fingerprint differs: word/footnotes.xml"]
    );
    for path in [
        "word/document.xml",
        "word/header1.xml",
        "word/footnotes.xml",
    ] {
        assert!(
            saved_part(&after, path).contains(CHART_DRAWING),
            "{path} lost its chart drawing"
        );
    }

    let mut reopened = Document::open(&saved).unwrap();
    assert_eq!(reopened.structure(), document.structure());
    for story in stories(&reopened) {
        assert_eq!(chart_runs(&story), 1);
    }

    take_the_full_write(&mut reopened);
    reopened
        .replace_paragraph_text("11111111", "Edited natively")
        .unwrap();
    let edited = ooxml_opc::unzip_parts(&reopened.save().unwrap()).unwrap();
    assert_eq!(
        ooxml_fidelity::losses(
            &ooxml_fidelity::element_census(&before).unwrap(),
            &ooxml_fidelity::element_census(&edited).unwrap()
        ),
        vec![]
    );
    assert!(saved_part(&edited, "word/document.xml").contains("Edited natively"));
    assert_eq!(
        saved_part(&edited, "word/charts/chart1.xml").as_bytes(),
        BAR_CHART
    );
}

#[test]
fn an_unedited_save_keeps_a_chart_in_every_story() {
    let bytes = charted_story_docx(Some(BAR_CHART));
    let saved = Document::open(&bytes).unwrap().save().unwrap();
    let before = ooxml_opc::unzip_parts(&bytes).unwrap();
    let after = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(
        ooxml_fidelity::roundtrip_findings(&before, &after).unwrap(),
        Vec::<String>::new()
    );
    for path in [
        "word/document.xml",
        "word/header1.xml",
        "word/footnotes.xml",
        "word/charts/chart1.xml",
    ] {
        assert_eq!(
            saved_part(&after, path),
            saved_part(&before, path),
            "{path}"
        );
    }
    for path in [
        "word/document.xml",
        "word/header1.xml",
        "word/footnotes.xml",
    ] {
        assert!(
            saved_part(&after, path).contains(CHART_DRAWING),
            "{path} lost its chart drawing"
        );
    }

    let reopened = Document::open(&saved).unwrap();
    for story in stories(&reopened) {
        assert_eq!(chart_runs(&story), 1);
    }
}

const TEXT_BOX_NAMESPACES: &str = concat!(
    r#" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
    r#" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
    r#" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""#,
    r#" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#,
    r#" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#,
    r#" xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="wps v""#,
);

/// The GB/T callout shape from issue #202: an `mc:Choice` textbox with a VML
/// fallback, a bare textbox, and character-unit first-line indents.
fn text_box_docx() -> Vec<u8> {
    let body = concat!(
        r##"<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>1000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>2000</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapNone/><wp:docPr id="11" name="Text Box 11"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:ind w:firstLineChars="200" w:firstLine="420"/></w:pPr><w:r><w:t>Choice callout</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape id="_x0000_s1026" type="#_x0000_t202"><v:textbox><w:txbxContent><w:p><w:r><w:t>Fallback callout</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"##,
        r#"<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="21" name="Text Box 21"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Inline callout</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#,
        r#"<w:p><w:pPr><w:ind w:firstLineChars="200" w:firstLine="420"/></w:pPr><w:r><w:t>Body</w:t></w:r></w:p>"#,
        r#"<w:p><w:pPr><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>"#,
    );
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document{TEXT_BOX_NAMESPACES}><w:body>{body}</w:body></w:document>"#
    );
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_full_write_keeps_shape_text_box_bodies_and_character_unit_indents() {
    let source = text_box_docx();
    let original = saved_part(
        &ooxml_opc::unzip_parts(&source).unwrap(),
        "word/document.xml",
    );
    let mut document = Document::open(&source).unwrap();
    take_the_full_write(&mut document);
    let saved = document.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let xml = saved_part(&parts, "word/document.xml");

    for texts in [&original, &xml] {
        assert_eq!(texts.matches("<w:txbxContent>").count(), 3);
    }
    assert!(xml.contains("Choice callout"));
    assert!(xml.contains("Fallback callout"));
    assert!(xml.contains("Inline callout"));
    assert_eq!(xml.matches(r#"<wps:cNvSpPr txBox="1"/>"#).count(), 2);

    assert_eq!(xml.matches(r#"w:firstLineChars="200""#).count(), 2);
    assert_eq!(xml.matches(r#"w:firstLine="420""#).count(), 2);
    assert!(xml.contains(r#"<w:ind w:firstLine="0" w:firstLineChars="0"/>"#));

    let mut reopened = Document::open(&saved).unwrap();
    take_the_full_write(&mut reopened);
    let resaved = saved_part(
        &ooxml_opc::unzip_parts(&reopened.save().unwrap()).unwrap(),
        "word/document.xml",
    );
    assert_eq!(resaved, xml);
}

#[test]
fn an_unedited_save_keeps_shape_text_box_bodies_and_character_unit_indents() {
    let source = text_box_docx();
    let saved = Document::open(&source).unwrap().save().unwrap();
    let xml = saved_part(
        &ooxml_opc::unzip_parts(&saved).unwrap(),
        "word/document.xml",
    );
    assert_eq!(
        xml,
        saved_part(
            &ooxml_opc::unzip_parts(&source).unwrap(),
            "word/document.xml"
        )
    );

    assert!(xml.matches("<w:txbxContent>").count() >= 2);
    assert!(xml.contains("Choice callout"));
    assert!(xml.contains("Inline callout"));
    assert_eq!(xml.matches(r#"<wps:cNvSpPr txBox="1"/>"#).count(), 2);

    assert_eq!(xml.matches(r#"w:firstLineChars="200""#).count(), 2);
    assert_eq!(xml.matches(r#"w:firstLine="420""#).count(), 2);
    assert!(xml.contains(r#"w:firstLineChars="0""#));
    assert!(xml.contains(r#"w:firstLine="0""#));
}

#[test]
fn saving_keeps_vml_text_box_xml_byte_identical() {
    const PICT: &str = r#"<w:pict><v:shape id="Text Box 1" o:spid="_x0000_s1026" style="position:absolute;margin-left:36pt;margin-top:72pt;width:144pt;height:72pt;z-index:1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;v-text-anchor:top" filled="f" stroked="f"><v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>VML label</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"#;
    let package = story_docx(
        &format!("<w:p><w:r><w:t>Host before</w:t></w:r><w:r>{PICT}</w:r></w:p>"),
        None,
    );
    let xml = saved_document(&package);
    assert!(xml.contains(PICT), "{xml}");

    let session = docx_edit::EditingDoc::new(11);
    docx_edit::seed_from_docx(&session, &package).unwrap();
    let canonical =
        docx_edit::to_canonical_bytes(&docx_edit::project_story(&session, "body").unwrap());
    let canonical = String::from_utf8(canonical).unwrap();
    assert!(!canonical.contains("textBox"), "{canonical}");

    let mut document = Document::open(&package).unwrap();
    let BlockContent::Paragraph(host) = &mut document.model_mut().body.content[0] else {
        panic!("host paragraph");
    };
    let mut edited = false;
    for content in std::sync::Arc::make_mut(host).content.iter_mut() {
        let ParagraphContent::Inline(InlineNode::Run(run)) = content else {
            continue;
        };
        for item in run.content.iter_mut() {
            if let RunContent::Text { text, .. } = item {
                assert_eq!(text, "Host before");
                *text = "Host after".to_owned();
                edited = true;
            }
        }
    }
    assert!(edited);
    let edited_xml = saved_part(
        &ooxml_opc::unzip_parts(&document.save().unwrap()).unwrap(),
        "word/document.xml",
    );
    assert!(edited_xml.contains("Host after"), "{edited_xml}");
    assert!(!edited_xml.contains("Host before"), "{edited_xml}");
    assert!(edited_xml.contains(PICT), "{edited_xml}");

    let resaved = saved_document(&Document::open(&package).unwrap().save().unwrap());
    assert_eq!(resaved, xml);
}

#[test]
fn a_vml_text_box_leaves_later_paragraph_ids_as_without_it() {
    let text_id = |text_box: &str| {
        let body = format!(
            r#"<w:p><w:r><w:pict><v:shape style="width:72pt;height:36pt">{text_box}</v:shape></w:pict></w:r></w:p><w:p w:textId="80000001"><w:r><w:t>Body</w:t></w:r></w:p>"#
        );
        // One seed for both packages, so ids differ only by what the parse allocates.
        let options = docx_parse::S9ParseOptions {
            determinism_seed: Some(
                "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855".to_owned(),
            ),
            ..Default::default()
        };
        let parsed = docx_parse::parse_docx_s9_wire(&story_docx(&body, None), options).unwrap();
        let BlockContent::Paragraph(paragraph) = &parsed.document.package.document.content[1]
        else {
            panic!("body paragraph");
        };
        paragraph.text_id.clone()
    };
    let boxed = r#"<v:textbox><w:txbxContent><w:p w:textId="80000000"><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></v:textbox>"#;
    assert!(text_id("").is_some());
    assert_eq!(text_id(boxed), text_id(""));
}

/// A minimal package holding `body`, plus `word/numbering.xml` when given.
fn story_docx(body: &str, numbering: Option<&str>) -> Vec<u8> {
    let numbering_override = if numbering.is_some() {
        r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>"#
    } else {
        ""
    };
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document{TEXT_BOX_NAMESPACES}><w:body>{body}</w:body></w:document>"#
    );
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{numbering_override}</Types>"#
            )
            .into_bytes(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
    ];
    if let Some(numbering) = numbering {
        parts.push((
            "word/_rels/document.xml.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>"#.to_vec(),
        ));
        parts.push((
            "word/numbering.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{numbering}</w:numbering>"#
            )
            .into_bytes(),
        ));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The document part after `Document::open` → `save`.
fn saved_document(package: &[u8]) -> String {
    let saved = Document::open(package).unwrap().save().unwrap();
    saved_part(
        &ooxml_opc::unzip_parts(&saved).unwrap(),
        "word/document.xml",
    )
}

fn text_box_drawing(body: &str, body_properties: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="Text Box 31"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{body}</w:txbxContent></wps:txbx>{body_properties}</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

#[test]
fn saving_keeps_a_table_inside_a_text_box() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>TABLE-CELL</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let package = story_docx(
        &text_box_drawing(table, r#"<wps:bodyPr rot="0" vert="horz"/>"#),
        None,
    );

    let xml = saved_document(&package);

    assert!(xml.contains("TABLE-CELL"));
    let body = xml
        .split_once("<w:txbxContent>")
        .and_then(|(_, rest)| rest.split_once("</w:txbxContent>"))
        .unwrap()
        .0;
    assert!(body.starts_with("<w:tbl>"));
    assert_eq!(body.matches("<w:tc>").count(), 1);

    let resaved = saved_document(&Document::open(&package).unwrap().save().unwrap());
    assert_eq!(resaved, xml);
}

/// The parser reads `anchor` into a canonical name; every one of them has to
/// be written back as the schema token, or the next open reads it as none.
#[test]
fn saving_keeps_every_text_box_anchor() {
    for token in ["t", "ctr", "b", "dist", "just"] {
        let package = story_docx(
            &text_box_drawing(
                r#"<w:p><w:r><w:t>Anchored</w:t></w:r></w:p>"#,
                &format!(r#"<wps:bodyPr rot="0" vert="horz" anchor="{token}"/>"#),
            ),
            None,
        );
        let xml = saved_document(&package);
        assert!(
            xml.contains(&format!(r#"anchor="{token}""#)),
            "{token}: {xml}"
        );
        let resaved = saved_document(&Document::open(&package).unwrap().save().unwrap());
        assert_eq!(resaved, xml, "{token} second save");
    }
}

#[test]
fn saving_keeps_the_writing_direction_of_a_vertical_text_box() {
    let package = story_docx(
        &text_box_drawing(
            r#"<w:p><w:r><w:t>Vertical</w:t></w:r></w:p>"#,
            r#"<wps:bodyPr rot="0" vert="eaVert"/>"#,
        ),
        None,
    );

    let xml = saved_document(&package);

    assert!(xml.contains(r#"<wps:bodyPr rot="0" vert="eaVert"/>"#));
    assert!(!xml.contains(r#"vert="horz""#));

    let resaved = saved_document(&Document::open(&package).unwrap().save().unwrap());
    assert_eq!(resaved, xml);
}

const HANGING_NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

#[test]
fn a_direct_character_first_line_indent_outranks_a_numbering_hanging_indent() {
    let package = story_docx(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:firstLineChars="200"/></w:pPr><w:r><w:t>Numbered</w:t></w:r></w:p>"#,
        Some(HANGING_NUMBERING),
    );

    let xml = saved_document(&package);

    // Level indents ride list rendering; w:ind saves back as authored.
    assert!(xml.contains(r#"<w:ind w:firstLineChars="200"/>"#));
    assert!(!xml.contains("hangingChars"));
    assert!(!xml.contains("w:hanging="));

    let resaved = saved_document(&Document::open(&package).unwrap().save().unwrap());
    assert_eq!(resaved, xml);
}

#[test]
fn mixed_unit_indents_keep_the_direction_each_unit_was_authored_with() {
    let package = story_docx(
        r#"<w:p><w:pPr><w:ind w:firstLine="420" w:hangingChars="200"/></w:pPr><w:r><w:t>Mixed</w:t></w:r></w:p>"#,
        None,
    );

    let xml = saved_document(&package);

    assert!(xml.contains(r#"<w:ind w:firstLine="420" w:hangingChars="200"/>"#));

    let resaved = saved_document(&Document::open(&package).unwrap().save().unwrap());
    assert_eq!(resaved, xml);
}

/// Written exactly as a save serializes it, so an unedited save reproduces it.
const DUPLICATE_ID_DOCUMENT: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid" xmlns:w16="http://schemas.microsoft.com/office/word/2018/wordml" xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex" xmlns:w16sdtdh="http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 w15 w16se w16cid w16 w16cex w16sdtdh wp14">"#,
    r#"<w:body><w:p w14:paraId="1A2B3C4D"><w:r><w:t>first</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>second</w:t></w:r></w:p>"#,
    r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>"#,
    r#"<w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>"#,
    r#"<w:p w14:paraId="1A2B3C4D"><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    r#"<w:p w14:paraId="0B000003"><w:r><w:t>third</w:t></w:r></w:p>"#,
    r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#,
);

/// Three body paragraphs, one in a table cell, share the source ID `1A2B3C4D`.
fn duplicate_id_docx() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&story_docx("", None)).unwrap();
    for (name, bytes) in &mut parts {
        if name == "word/document.xml" {
            *bytes = DUPLICATE_ID_DOCUMENT.as_bytes().to_vec();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn identified_texts(document: &Document) -> Vec<(String, String)> {
    document
        .paragraphs()
        .into_iter()
        .map(|paragraph| {
            (
                paragraph.para_id.clone().unwrap_or_default(),
                get_paragraph_text(paragraph),
            )
        })
        .collect()
}

fn paragraph_ids(document: &Document) -> Vec<String> {
    identified_texts(document)
        .into_iter()
        .map(|(id, _)| id)
        .collect()
}

#[test]
fn a_repeated_paragraph_id_addresses_its_own_paragraph() {
    let mut document = Document::open(&duplicate_id_docx()).unwrap();
    let ids = paragraph_ids(&document);
    assert_eq!((ids[0].as_str(), ids[3].as_str()), ("1A2B3C4D", "0B000003"));
    assert_eq!(
        ids.iter().collect::<std::collections::BTreeSet<_>>().len(),
        4,
        "{ids:?}"
    );
    assert_eq!(
        get_paragraph_text(document.paragraph(&ids[1]).unwrap()),
        "second"
    );

    let receipt = document
        .replace_paragraph_text(&ids[1], "replacement")
        .unwrap();
    assert_eq!(receipt.range.unwrap().start.para, ids[1]);
    let section_texts: Vec<String> = document.sections()[0]
        .content
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some(get_paragraph_text(paragraph)),
            _ => None,
        })
        .collect();
    assert_eq!(section_texts, ["first", "replacement", "third"]);

    let saved = document.save().unwrap();
    let xml = saved_part(
        &ooxml_opc::unzip_parts(&saved).unwrap(),
        "word/document.xml",
    );
    assert_eq!(xml.matches(r#"w14:paraId="1A2B3C4D""#).count(), 2);
    assert_eq!(
        identified_texts(&Document::open(&saved).unwrap()),
        [
            ("1A2B3C4D", "first"),
            (ids[1].as_str(), "replacement"),
            (ids[2].as_str(), "cell"),
            ("0B000003", "third"),
        ]
        .map(|(id, text)| (id.to_owned(), text.to_owned()))
    );
}

#[test]
fn an_unedited_repeated_paragraph_id_saves_as_authored() {
    let document = Document::open(&duplicate_id_docx()).unwrap();
    let ids = paragraph_ids(&document);
    assert_eq!(
        get_paragraph_text(document.paragraph(&ids[2]).unwrap()),
        "cell"
    );

    let saved = document.save().unwrap();
    assert_eq!(
        saved_part(
            &ooxml_opc::unzip_parts(&saved).unwrap(),
            "word/document.xml"
        ),
        DUPLICATE_ID_DOCUMENT
    );
}

#[test]
fn an_ambiguous_paragraph_id_is_refused() {
    let mut document = Document::open(&duplicate_id_docx()).unwrap();
    let BlockContent::Paragraph(last) = &mut document.model_mut().body.content[3] else {
        panic!("paragraph")
    };
    std::sync::Arc::make_mut(last).para_id = Some("1A2B3C4D".to_owned());

    assert!(document.paragraph("1A2B3C4D").is_none());
    assert!(matches!(
        document.replace_paragraph_text("1A2B3C4D", "replacement"),
        Err(betteroffice_docx::Error::AmbiguousParagraph(_))
    ));
}

const W14_ID: &str = "1A2B3C4D";
const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15""#;
const XML_DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

fn word_paragraph(id: &str, text: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}" w14:textId="77777777"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
}

/// A package as Word writes it rather than as a save serializes it: `1A2B3C4D`
/// repeats in the body, a nested table cell and a content control, and the
/// last body paragraph's ID `0B000003` is written with a character reference.
fn word_docx(edit: impl FnOnce(&mut Vec<(String, String)>)) -> Vec<u8> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let cell = |content: String| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{content}</w:tc></w:tr></w:tbl>"#
        )
    };
    let body = [
        word_paragraph(W14_ID, "first"),
        word_paragraph(W14_ID, "second"),
        cell(cell(word_paragraph(W14_ID, "nested")) + &word_paragraph("0B000002", "")),
        format!(
            r#"<w:sdt><w:sdtPr><w:alias w:val="Clause"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
            word_paragraph(W14_ID, "control")
        ),
        word_paragraph("0B00000&#x33;", "third"),
    ]
    .concat();
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"{XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(
                r#"{XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            format!(
                r#"{XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="{REL}/header" Target="header1.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml".to_owned(),
            format!(
                r#"{XML_DECLARATION}<w:document {NAMESPACES}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml".to_owned(),
            format!(
                "{XML_DECLARATION}<w:hdr {NAMESPACES}>{}</w:hdr>",
                word_paragraph("0C000001", "header")
            ),
        ),
        (
            "customXml/item1.xml".to_owned(),
            format!("{XML_DECLARATION}<data xmlns=\"urn:custom\">kept</data>"),
        ),
    ];
    edit(&mut parts);
    let parts: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(name, xml)| (name, xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The `w14:paraId` of each `w:p` start tag in a serialized part.
fn written_ids(xml: &str) -> Vec<String> {
    xml.match_indices("<w:p")
        .filter(|(at, _)| matches!(xml.as_bytes()[at + 4], b' ' | b'>' | b'/'))
        .map(|(at, _)| {
            let tag = &xml[at..at + xml[at..].find('>').unwrap()];
            tag.split(r#"w14:paraId=""#)
                .nth(1)
                .and_then(|rest| rest.split('"').next())
                .unwrap_or_default()
                .to_owned()
        })
        .collect()
}

fn package_part(package: &[u8], path: &str) -> String {
    saved_part(&ooxml_opc::unzip_parts(package).unwrap(), path)
}

/// The IDs `word_docx` authors in the parts a save serializes, in document order.
const AUTHORED_IDS: [(&str, &[&str]); 2] = [
    (
        "word/document.xml",
        &[W14_ID, W14_ID, W14_ID, "0B000002", W14_ID, "0B000003"],
    ),
    ("word/header1.xml", &["0C000001"]),
];

/// `text` with its character references written out.
fn decoded(text: &str) -> String {
    let mut written = String::new();
    let mut rest = text;
    while let Some(at) = rest.find("&#") {
        written.push_str(&rest[..at]);
        let (reference, after) = rest[at + 2..].split_once(';').unwrap();
        let code = match reference.strip_prefix(['x', 'X']) {
            Some(hex) => u32::from_str_radix(hex, 16).unwrap(),
            None => reference.parse().unwrap(),
        };
        written.push(char::from_u32(code).unwrap());
        rest = after;
    }
    written.push_str(rest);
    written
}

fn decoded_ids(xml: &str) -> Vec<String> {
    written_ids(xml)
        .into_iter()
        .map(|id| decoded(&id))
        .collect()
}

#[test]
fn an_unedited_save_keeps_every_part_and_every_authored_paragraph_id() {
    let input = word_docx(|_| {});
    let saved = Document::open(&input).unwrap().save().unwrap();
    let (before, after) = (
        ooxml_opc::unzip_parts(&input).unwrap(),
        ooxml_opc::unzip_parts(&saved).unwrap(),
    );
    assert_eq!(
        before.iter().map(|(name, _)| name).collect::<Vec<_>>(),
        after.iter().map(|(name, _)| name).collect::<Vec<_>>()
    );
    for ((name, source), (_, written)) in before.iter().zip(&after) {
        if let Some((_, authored)) = AUTHORED_IDS.iter().find(|(part, _)| part == name) {
            assert_eq!(
                decoded_ids(&String::from_utf8_lossy(written)),
                *authored,
                "{name}"
            );
        }
        assert_eq!(written, source, "{name}");
    }
}

#[test]
fn an_edit_keeps_repeated_ids_addressable_across_save_and_reopen_cycles() {
    let input = word_docx(|_| {});
    let ids = paragraph_ids(&Document::open(&input).unwrap());
    assert_eq!(
        ids.iter().collect::<std::collections::BTreeSet<_>>().len(),
        6
    );
    let addressable = |document: &Document| {
        for id in &ids {
            assert_eq!(document.paragraph(id).unwrap().para_id.as_ref(), Some(id));
        }
    };

    let first = Document::open(&input).unwrap().save().unwrap();
    let reopened = Document::open(&first).unwrap();
    assert_eq!(paragraph_ids(&reopened), ids);
    addressable(&reopened);

    let mut cycled = input.clone();
    for (index, text) in [(2, "nested edit"), (4, "control edit"), (1, "second edit")] {
        let mut document = Document::open(&cycled).unwrap();
        assert_eq!(paragraph_ids(&document), ids);
        addressable(&document);
        document.replace_paragraph_text(&ids[index], text).unwrap();
        cycled = document.save().unwrap();
    }
    let reopened = Document::open(&cycled).unwrap();
    assert_eq!(paragraph_ids(&reopened), ids);
    addressable(&reopened);
    assert_eq!(
        identified_texts(&reopened),
        [
            (W14_ID, "first"),
            (ids[1].as_str(), "second edit"),
            (ids[2].as_str(), "nested edit"),
            ("0B000002", ""),
            (ids[4].as_str(), "control edit"),
            ("0B000003", "third"),
        ]
        .map(|(id, text)| (id.to_owned(), text.to_owned()))
    );

    let xml = package_part(&cycled, "word/document.xml");
    assert_eq!(decoded_ids(&xml), ids);
    for untouched in [
        word_paragraph(W14_ID, "first"),
        word_paragraph("0B000002", ""),
        word_paragraph("0B00000&#x33;", "third"),
    ] {
        assert!(xml.contains(&untouched), "{untouched}\n{xml}");
    }
    assert_eq!(
        package_part(&cycled, "word/header1.xml"),
        package_part(&input, "word/header1.xml")
    );
}

/// `id` with its last digit written as a character reference.
fn escaped(id: &str) -> String {
    let (head, last) = id.split_at(7);
    format!("{head}&#x{:X};", last.as_bytes()[0])
}

type PartsEdit<'a> = Box<dyn Fn(&mut Vec<(String, String)>) + 'a>;

fn replace_in(parts: &mut [(String, String)], name: &str, from: &str, to: &str) {
    let (_, xml) = parts.iter_mut().find(|(part, _)| part == name).unwrap();
    assert!(xml.contains(from), "{name} lacks {from}");
    *xml = xml.replacen(from, to, 1);
}

/// The package holding `reference` in a later body paragraph, a header or a comment companion.
fn escaped_id_variants(reference: &str) -> [(&'static str, PartsEdit<'_>); 3] {
    [
        (
            "a later body paragraph",
            Box::new(move |parts| {
                replace_in(parts, "word/document.xml", "0B00000&#x33;", reference)
            }),
        ),
        (
            "a header paragraph",
            Box::new(move |parts| replace_in(parts, "word/header1.xml", "0C000001", reference)),
        ),
        (
            "a comment companion reference",
            Box::new(move |parts| {
                parts.push((
                    "word/comments.xml".to_owned(),
                    format!(
                        r#"{XML_DECLARATION}<w:comments {NAMESPACES}><w:comment w:id="0" w:author="Ada">{}</w:comment></w:comments>"#,
                        word_paragraph("0D000001", "note")
                    ),
                ));
                parts.push((
                    "word/commentsExtended.xml".to_owned(),
                    format!(
                        r#"{XML_DECLARATION}<w15:commentsEx {NAMESPACES}><w15:commentEx w15:paraId="0D000001" w15:paraIdParent="{reference}" w15:done="0"/></w15:commentsEx>"#
                    ),
                ));
            }),
        ),
    ]
}

#[test]
fn an_edit_gives_fresh_ids_that_avoid_escaped_ids_in_every_part() {
    let taken = paragraph_ids(&Document::open(&word_docx(|_| {})).unwrap())[1].clone();
    let reference = escaped(&taken);
    let variants = escaped_id_variants(&reference);
    for (holder, edit) in &variants {
        let mut document = Document::open(&word_docx(edit)).unwrap();
        let ids = paragraph_ids(&document);
        assert!(!ids[1..5].contains(&taken), "{holder}: {ids:?}");
        document.replace_paragraph_text(&ids[1], "edited").unwrap();
        let saved = document.save().unwrap();

        let written: Vec<String> = ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .iter()
            .flat_map(|(_, xml)| decoded_ids(&String::from_utf8_lossy(xml)))
            .collect();
        let mut seen = std::collections::BTreeSet::new();
        for id in written.iter().filter(|id| id.as_str() != W14_ID) {
            assert!(seen.insert(id), "{holder}: {written:?}");
        }
        if *holder == "a later body paragraph" {
            let xml = package_part(&saved, "word/document.xml");
            assert!(xml.contains(&reference), "{xml}");
            assert_eq!(
                decoded_ids(&xml),
                [
                    W14_ID,
                    ids[1].as_str(),
                    W14_ID,
                    "0B000002",
                    W14_ID,
                    taken.as_str(),
                ]
            );
        }

        let reopened = Document::open(&saved).unwrap();
        assert_eq!(paragraph_ids(&reopened), ids, "{holder}");
        assert_eq!(
            get_paragraph_text(reopened.paragraph(&ids[1]).unwrap()),
            "edited"
        );
    }
}

#[test]
fn a_model_change_saves_the_fresh_ids_it_reads_with() {
    let mut document = Document::open(&word_docx(|_| {})).unwrap();
    let mut ids = paragraph_ids(&document);
    let mut expected = identified_texts(&document);
    document.model_mut().body.content.swap(1, 3);
    ids.swap(1, 4);
    expected.swap(1, 4);

    let saved = document.save().unwrap();
    assert_eq!(written_ids(&package_part(&saved, "word/document.xml")), ids);
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(identified_texts(&reopened), expected);
    assert_eq!(
        get_paragraph_text(reopened.paragraph(&ids[4]).unwrap()),
        "second"
    );
}

#[test]
fn an_editing_session_reads_a_fresh_id_only_once_saved() {
    use docx_edit::{
        AnchorResolution, EditingDoc, ParagraphAnchor, ParagraphRef, SourceStory, SourceStoryKind,
        seed_from_docx,
    };

    let mut document = Document::open(&word_docx(|_| {})).unwrap();
    let ids = paragraph_ids(&document);
    document
        .replace_paragraph_text(&ids[1], "second edit")
        .unwrap();
    let session = EditingDoc::new(7);
    seed_from_docx(&session, &document.save().unwrap()).unwrap();
    let resolve = |para_id: &str| {
        session.resolve_paragraph_anchor(&ParagraphAnchor::Persisted {
            story: SourceStory {
                part_uri: "/word/document.xml".to_owned(),
                kind: SourceStoryKind::Body,
                item_id: None,
            },
            para_id: para_id.to_owned(),
        })
    };

    let AnchorResolution::Found(ParagraphRef::Session { story, para_id }) = resolve(&ids[1]) else {
        panic!("{:?}", resolve(&ids[1]))
    };
    let edited = session
        .paragraphs(&story)
        .unwrap()
        .into_iter()
        .find(|paragraph| paragraph.para_id == para_id)
        .unwrap();
    assert_eq!(edited.text, "second edit");
    assert_eq!(resolve(&ids[4]), AnchorResolution::Missing);
    assert!(matches!(resolve(W14_ID), AnchorResolution::Ambiguous(_)));
}

#[test]
fn saving_an_edited_document_twice_gives_the_same_bytes() {
    let mut document = Document::open(&sample_docx()).unwrap();
    document
        .replace_paragraph_text("11111111", "Edited natively")
        .unwrap();

    let first = document.save().unwrap();
    let second = document.save().unwrap();
    assert_eq!(first, second);
}

#[test]
fn saving_between_edits_matches_applying_both_edits_before_one_save() {
    let source = sample_docx();
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("11111111", "First edit")
        .unwrap();
    document.save().unwrap();
    document
        .replace_paragraph_text("33333333", "Second edit")
        .unwrap();
    let saved_between = document.save().unwrap();

    let mut fresh = Document::open(&source).unwrap();
    fresh
        .replace_paragraph_text("11111111", "First edit")
        .unwrap();
    fresh
        .replace_paragraph_text("33333333", "Second edit")
        .unwrap();
    assert_eq!(saved_between, fresh.save().unwrap());
}

fn plain_paragraph(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A package with a styles part whose main part holds `body`.
fn body_docx(body: &str) -> Vec<u8> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"{XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(
                r#"{XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            format!(
                r#"{XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml".to_owned(),
            format!(
                r#"{XML_DECLARATION}<w:document {NAMESPACES}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/styles.xml".to_owned(),
            format!(
                r#"{XML_DECLARATION}<w:styles {NAMESPACES}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
            ),
        ),
    ];
    let parts: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(name, xml)| (name, xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn editing_text_before_a_nested_field_preserves_its_cached_result_on_reopen() {
    use betteroffice_docx::ParagraphContent::Inline;

    let source = body_docx(concat!(
        r#"<w:p w14:paraId="55555555"><w:r><w:t>abc</w:t></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> REF Bookmark </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        r#"<w:r><w:t xml:space="preserve">First </w:t></w:r>"#,
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t>Second</w:t></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    ));
    let mut document = Document::open(&source).unwrap();
    let BlockContent::Paragraph(paragraph) = &mut document.model_mut().body.content[0] else {
        panic!("expected a paragraph");
    };
    let Inline(InlineNode::Run(run)) = &mut std::sync::Arc::make_mut(paragraph).content[0] else {
        panic!("expected a run before the field");
    };
    let RunContent::Text { text, .. } = &mut run.content[0] else {
        panic!("expected text before the field");
    };
    text.insert(1, 'X');

    let saved = document.save().unwrap();
    let reopened = Document::open(&saved).unwrap();
    let paragraph = reopened.paragraph("55555555").unwrap();
    let [
        Inline(InlineNode::Run(run)),
        Inline(InlineNode::ComplexField(owner)),
    ] = paragraph.content.as_slice()
    else {
        panic!("expected a run followed by the owner field");
    };
    assert!(matches!(
        run.content.as_slice(),
        [RunContent::Text { text, .. }] if text == "aXbc"
    ));
    assert_eq!(owner.instruction, "QUOTE");
    let [InlineNode::ComplexField(nested)] = owner
        .structured_result
        .as_ref()
        .and_then(|result| result.inline.as_deref())
        .unwrap()
    else {
        panic!("expected a nested field in the owner result");
    };
    assert_eq!(nested.instruction, "REF Bookmark");
    assert_eq!(nested.field_result.len(), 2);
    for (run, (expected, bold)) in nested
        .field_result
        .iter()
        .zip([("First ", false), ("Second", true)])
    {
        let [RunContent::Text { text, .. }] = run.content.as_slice() else {
            panic!("expected a cached text run");
        };
        assert_eq!(text, expected);
        assert_eq!(
            run.formatting
                .as_ref()
                .and_then(|formatting| formatting.bold)
                .unwrap_or_default(),
            bold
        );
    }

    let seeded = betteroffice_docx::EditingDoc::new(1);
    docx_edit::seed_from_docx(&seeded, &saved).unwrap();
    let label =
        seeded
            .story_segments("body")
            .unwrap()
            .into_iter()
            .find_map(|segment| match segment.content {
                docx_edit::SegmentContent::OtherEmbed { kind, payload } if kind == "field" => {
                    let instruction = serde_json::to_value(&payload["instruction"]).unwrap();
                    (instruction == "QUOTE")
                        .then(|| serde_json::to_value(&payload["displayText"]).unwrap())
                }
                _ => None,
            });
    assert_eq!(label, Some(serde_json::json!("First Second")));
}

/// Paragraphs without IDs: two in the body, one in a table cell, one in a
/// content control and a closing one, in that order.
fn unidentified_paragraphs() -> [String; 5] {
    [
        plain_paragraph("Opening line"),
        plain_paragraph("Middle line"),
        plain_paragraph("Cell words"),
        plain_paragraph("Control words"),
        plain_paragraph("Closing line"),
    ]
}

fn unidentified_docx() -> Vec<u8> {
    let [opening, middle, cell, control, closing] = unidentified_paragraphs();
    body_docx(&format!(
        r#"{opening}{middle}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl><w:sdt><w:sdtPr><w:alias w:val="Clause"/></w:sdtPr><w:sdtContent>{control}</w:sdtContent></w:sdt>{closing}"#
    ))
}

/// Asserts that `saved` is `source` with each of the paragraphs in `edits`,
/// given in document order, replaced by one paragraph holding its new text.
fn assert_only_paragraphs_changed(source: &str, saved: &str, edits: &[(&str, &str)]) {
    let (mut source_rest, mut saved_rest) = (source, saved);
    for (paragraph, text) in edits {
        let at = source_rest
            .find(paragraph)
            .unwrap_or_else(|| panic!("{paragraph} is not in the source"));
        let kept = &source_rest[..at];
        assert!(
            saved_rest.starts_with(kept),
            "the bytes before the paragraph edited to {text:?} changed:\nsource: {kept}\nsaved: {saved_rest}"
        );
        saved_rest = &saved_rest[kept.len()..];
        assert!(
            saved_rest.starts_with("<w:p"),
            "no paragraph where {text:?} was written: {saved_rest}"
        );
        let end = saved_rest
            .find("</w:p>")
            .map(|end| end + "</w:p>".len())
            .unwrap_or_else(|| panic!("the paragraph edited to {text:?} is not closed"));
        assert!(
            saved_rest[..end].contains(&format!(">{text}<")),
            "the edited paragraph lacks {text:?}: {}",
            &saved_rest[..end]
        );
        saved_rest = &saved_rest[end..];
        source_rest = &source_rest[at + paragraph.len()..];
    }
    assert_eq!(
        saved_rest, source_rest,
        "the bytes after the last edited paragraph changed"
    );
}

fn assert_other_parts_kept(source: &[u8], saved: &[u8]) {
    let (before, after) = (
        ooxml_opc::unzip_parts(source).unwrap(),
        ooxml_opc::unzip_parts(saved).unwrap(),
    );
    assert_eq!(
        before.iter().map(|(name, _)| name).collect::<Vec<_>>(),
        after.iter().map(|(name, _)| name).collect::<Vec<_>>(),
        "the saved package has other parts"
    );
    for ((name, source), (_, written)) in before.iter().zip(&after) {
        if name != "word/document.xml" {
            assert_eq!(written, source, "{name} changed");
        }
    }
}

fn assert_index_edit_keeps_other_bytes(index: usize, text: &str) {
    let source = unidentified_docx();
    let paragraphs = unidentified_paragraphs();
    let paragraph = paragraphs[index].as_str();
    let mut document = Document::open(&source).unwrap();
    let r = document.replace_paragraph_text_at(index, text);
    assert!(r.is_ok(), "{r:?}");
    let saved = document.save().unwrap();

    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraphs()[index]),
        text,
        "paragraph {index}"
    );
    let saved_main = package_part(&saved, "word/document.xml");
    assert!(
        !saved_main.contains("w14:paraId"),
        "the save wrote a paragraph ID: {saved_main}"
    );
    assert_only_paragraphs_changed(
        &package_part(&source, "word/document.xml"),
        &saved_main,
        &[(paragraph, text)],
    );
    assert_other_parts_kept(&source, &saved);
}

#[test]
fn editing_a_paragraph_without_an_id_by_index_keeps_every_other_byte() {
    assert_index_edit_keeps_other_bytes(1, "Rewritten middle");
}

#[test]
fn editing_a_table_cell_paragraph_by_index_keeps_every_other_byte() {
    assert_index_edit_keeps_other_bytes(2, "Rewritten cell");
}

#[test]
fn editing_a_content_control_paragraph_by_index_keeps_every_other_byte() {
    assert_index_edit_keeps_other_bytes(3, "Rewritten control");
}

#[test]
fn an_index_past_the_last_paragraph_is_refused() {
    let mut document = Document::open(&unidentified_docx()).unwrap();
    let len = document.paragraphs().len();
    assert_eq!(len, 5);
    let error = document
        .replace_paragraph_text_at(len, "nowhere")
        .unwrap_err();
    assert!(
        matches!(
            error,
            betteroffice_docx::Error::ParagraphIndexOutOfRange { index, len: 5 } if index == 5
        ),
        "{error:?}"
    );
}

/// The body part of `document`'s save, with every other part as the source holds it.
fn saved_suggestion(source: &[u8], document: &Document) -> String {
    let (source, saved) = (
        ooxml_opc::unzip_parts(source).unwrap(),
        ooxml_opc::unzip_parts(&document.save().unwrap()).unwrap(),
    );
    for (name, bytes) in &source {
        if name != "word/document.xml" {
            assert_eq!(
                saved
                    .iter()
                    .find(|(saved, _)| saved == name)
                    .map(|(_, bytes)| bytes),
                Some(bytes),
                "{name}"
            );
        }
    }
    saved_part(&saved, "word/document.xml")
}

#[test]
fn a_suggesting_edit_by_id_saves_a_tracked_change() {
    let source = word_docx(|_| {});
    let mut document = Document::open(&source).unwrap();
    let context =
        betteroffice_docx::EditCtx::local("Reviewer", "2026-01-02T03:04:05.000Z").suggesting();
    let receipt = document
        .replace_paragraph_text_with(W14_ID, "first edited", 1, &context)
        .unwrap();
    assert!(!receipt.revision_ids.is_empty());

    let xml = saved_suggestion(&source, &document);
    assert!(
        xml.contains(r#"w:author="Reviewer" w:date="2026-01-02T03:04:05.000Z""#),
        "{xml}"
    );
    assert!(xml.contains("<w:ins "), "{xml}");
    assert!(xml.contains("edited</w:t>"), "{xml}");
}

#[test]
fn a_suggesting_edit_by_index_saves_a_tracked_change() {
    let source = unidentified_docx();
    let mut document = Document::open(&source).unwrap();
    let context =
        betteroffice_docx::EditCtx::local("Reviewer", "2026-01-02T03:04:05.000Z").suggesting();
    document
        .replace_paragraph_text_at_with(1, "Rewritten middle", 1, &context)
        .unwrap();

    let xml = saved_suggestion(&source, &document);
    assert!(xml.contains(r#"<w:del w:id="1" w:author="Reviewer" w:date="2026-01-02T03:04:05.000Z"><w:r><w:delText>Middle line</w:delText></w:r></w:del>"#), "{xml}");
    assert!(xml.contains(r#"<w:ins w:id="1" w:author="Reviewer" w:date="2026-01-02T03:04:05.000Z"><w:r><w:t>Rewritten middle</w:t></w:r></w:ins>"#), "{xml}");
    assert!(xml.contains(&unidentified_paragraphs()[0]), "{xml}");
}

#[test]
fn edits_by_index_and_by_id_share_one_save() {
    let paragraphs = [
        word_paragraph("0A000001", "Identified first"),
        plain_paragraph("Unidentified middle"),
        word_paragraph("0A000002", "Identified last"),
        plain_paragraph("Unidentified tail"),
    ];
    let source = body_docx(&paragraphs.concat());
    let source_main = package_part(&source, "word/document.xml");
    let mut document = Document::open(&source).unwrap();
    assert_eq!(document.paragraphs()[1].para_id, None);

    let r = document.replace_paragraph_text_at(1, "Middle by index");
    assert!(r.is_ok(), "{r:?}");
    let r = document.replace_paragraph_text("0A000002", "Last by id");
    assert!(r.is_ok(), "{r:?}");
    let saved = document.save().unwrap();

    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraphs()[1]),
        "Middle by index"
    );
    assert_eq!(
        reopened.paragraph("0A000002").map(get_paragraph_text),
        Some("Last by id".to_owned())
    );
    let saved_main = package_part(&saved, "word/document.xml");
    assert_eq!(
        saved_main.matches("w14:paraId").count(),
        source_main.matches("w14:paraId").count(),
        "the save changed the number of paragraph IDs: {saved_main}"
    );
    assert_only_paragraphs_changed(
        &source_main,
        &saved_main,
        &[
            (paragraphs[1].as_str(), "Middle by index"),
            (paragraphs[2].as_str(), "Last by id"),
        ],
    );
    assert_other_parts_kept(&source, &saved);
}

#[test]
fn an_edit_by_index_mints_no_paragraph_id() {
    let source = unidentified_docx();
    let mut document = Document::open(&source).unwrap();
    let r = document.replace_paragraph_text_at(1, "Rewritten middle");
    assert!(r.is_ok(), "{r:?}");
    let receipt = r.unwrap();
    assert!(
        receipt.new_para_ids.is_empty(),
        "{:?}",
        receipt.new_para_ids
    );
    assert!(
        receipt.revision_ids.is_empty(),
        "{:?}",
        receipt.revision_ids
    );
    let range = receipt.range.expect("the receipt has a range");
    assert_eq!(range.start.story, "body");
    assert_eq!(range.start.offset, 0);
    assert_eq!(
        range.end.offset,
        "Rewritten middle".encode_utf16().count() as u32
    );
    assert_eq!(document.paragraphs()[1].para_id, None);
    let saved = document.save().unwrap();

    let original = Document::open(&source).unwrap();
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        get_paragraph_text(reopened.paragraphs()[1]),
        "Rewritten middle"
    );
    assert_eq!(
        get_paragraph_text(reopened.paragraphs()[0]),
        get_paragraph_text(original.paragraphs()[0])
    );
    assert_eq!(
        get_paragraph_text(reopened.paragraphs()[2]),
        get_paragraph_text(original.paragraphs()[2])
    );
}

#[test]
fn edits_by_index_of_two_paragraphs_without_ids_report_the_same_scratch_key() {
    let source = unidentified_docx();
    let mut document = Document::open(&source).unwrap();
    let first = document
        .replace_paragraph_text_at(0, "Rewritten opening")
        .unwrap();
    let last = document
        .replace_paragraph_text_at(4, "Rewritten closing")
        .unwrap();
    assert!(first.new_para_ids.is_empty());
    assert!(last.new_para_ids.is_empty());
    let first_range = first.range.unwrap();
    let last_range = last.range.unwrap();
    assert_eq!(first_range.start.para, "1:0");
    assert_eq!(first_range.end.para, "1:0");
    assert_eq!(last_range.start.para, first_range.start.para);
    assert_eq!(last_range.end.para, first_range.end.para);
    let saved = document.save().unwrap();

    let original = Document::open(&source).unwrap();
    let reopened = Document::open(&saved).unwrap();
    let mut expected: Vec<String> = original
        .paragraphs()
        .into_iter()
        .map(get_paragraph_text)
        .collect();
    expected[0] = "Rewritten opening".to_owned();
    expected[4] = "Rewritten closing".to_owned();
    let texts: Vec<String> = reopened
        .paragraphs()
        .into_iter()
        .map(get_paragraph_text)
        .collect();
    assert_eq!(texts, expected);
    let saved_main = package_part(&saved, "word/document.xml");
    assert!(!saved_main.contains("w14:paraId"));
}

#[test]
fn an_edit_by_index_of_a_paragraph_with_an_id_reports_that_id() {
    let source = sample_docx();
    let mut by_index = Document::open(&source).unwrap();
    let index = by_index
        .paragraphs()
        .iter()
        .position(|paragraph| paragraph.para_id.as_deref() == Some("33333333"))
        .unwrap();
    let mut by_id = Document::open(&source).unwrap();

    let receipt = by_index
        .replace_paragraph_text_at(index, "Rewritten by index")
        .unwrap();
    let expected = by_id
        .replace_paragraph_text("33333333", "Rewritten by index")
        .unwrap();
    assert_eq!(receipt, expected);
    assert_eq!(by_index.save().unwrap(), by_id.save().unwrap());
}

#[test]
fn replacing_the_text_of_a_paragraph_inside_a_direction_element_keeps_the_element() {
    let document_xml = concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>"#,
        r#"<w:p w14:paraId="55555555"><w:dir w:val="rtl"><w:r><w:t>abc</w:t></w:r></w:dir></w:p>"#,
        r#"<w:sectPr/></w:body></w:document>"#
    );
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        ("word/document.xml".to_owned(), document_xml.as_bytes().to_vec()),
    ];
    let mut document = Document::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    document.replace_paragraph_text("55555555", "xyz").unwrap();
    let scopes = |document: &Document| -> Vec<String> {
        let paragraph = document.paragraph("55555555").unwrap();
        paragraph
            .content
            .iter()
            .filter_map(|item| match item {
                ParagraphContent::Inline(InlineNode::Run(run)) => Some(run),
                _ => None,
            })
            .flat_map(|run| &run.direction_scopes)
            .map(|scope| {
                format!(
                    "{}:{}",
                    scope.kind.element(),
                    scope.val.as_deref().unwrap_or("")
                )
            })
            .collect()
    };
    assert_eq!(scopes(&document), ["w:dir:rtl"]);
    for block in &mut document.model_mut().body.content {
        if let BlockContent::Paragraph(paragraph) = block
            && paragraph.para_id.as_deref() == Some("55555555")
        {
            std::sync::Arc::make_mut(paragraph)
                .formatting
                .get_or_insert_with(Default::default)
                .alignment = Some("center".to_owned());
        }
    }
    let saved = document.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let xml = saved_part(&parts, "word/document.xml");
    assert!(
        xml.contains(r#"<w:dir w:val="rtl"><w:r><w:t>xyz</w:t></w:r></w:dir>"#),
        "{xml}"
    );
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(scopes(&reopened), ["w:dir:rtl"]);
}
