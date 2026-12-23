#![cfg(all(feature = "raster", feature = "fonts-latin"))]

use betteroffice_docx::{Document, DocumentPages, PngTarget, RenderOptions};

const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;
const DRAWING: &str = r#"<w:r><w:drawing><wp:inline><wp:extent cx="1828800" cy="914400"/><wp:docPr id="7" name="Chart" descr="Quarterly sales"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="chart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
const PICTURE: &str = r#"<w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="228600"/><wp:docPr id="8" name="Photo" descr="Lake"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="8" name="Photo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="image"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
const CHART: &str = r#"<c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>Sales</c:v></c:tx><c:cat><c:strLit><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:formatCode>0%</c:formatCode><c:pt idx="0"><c:v>0.5</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart>"#;
const PAGE: &str = r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>99</w:t></w:r></w:fldSimple>"#;
const TOTAL: &str = r#"<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>88</w:t></w:r></w:fldSimple>"#;
const BREAK: &str = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;

const HEADER: &str = r#"<w:p><w:r><w:t>H</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p>"#;

fn docx(body: &str, chart: &str, header: &str) -> Vec<u8> {
    let bands = !header.is_empty();
    let refs = if bands {
        r#"<w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/>"#
    } else {
        ""
    };
    let mut parts = vec![
        ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
        ("word/document.xml".to_owned(), format!(r#"<w:document {NS}><w:body>{body}<w:sectPr>{refs}<w:pgSz w:w="9000" w:h="8640"/><w:pgMar w:top="1080" w:right="900" w:bottom="1080" w:left="900" w:header="360" w:footer="360"/></w:sectPr></w:body></w:document>"#).into_bytes()),
    ];
    let mut types = String::from(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>"#,
    );
    let mut rels = String::from(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    let mut add = |kind: &str, target: &str, xml: String| {
        let mime = if kind == "chart" {
            "drawingml.chart".to_owned()
        } else {
            format!("wordprocessingml.{kind}")
        };
        types.push_str(&format!(r#"<Override PartName="/word/{target}" ContentType="application/vnd.openxmlformats-officedocument.{mime}+xml"/>"#));
        rels.push_str(&format!(r#"<Relationship Id="{kind}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#));
        parts.push((format!("word/{target}"), xml.into_bytes()));
    };
    if !chart.is_empty() {
        add(
            "chart",
            "charts/chart1.xml",
            format!(
                r#"<c:chartSpace {NS}><c:chart><c:plotArea>{chart}</c:plotArea></c:chart></c:chartSpace>"#
            ),
        );
    }
    if bands {
        add(
            "header",
            "header1.xml",
            format!(r#"<w:hdr {NS}>{header}</w:hdr>"#),
        );
        add(
            "footer",
            "footer1.xml",
            format!(r#"<w:ftr {NS}><w:p><w:r><w:t>F</w:t></w:r>{PAGE}</w:p></w:ftr>"#),
        );
        add(
            "footnotes",
            "footnotes.xml",
            format!(
                r#"<w:footnotes {NS}><w:footnote w:id="1"><w:p><w:r><w:t>Note</w:t></w:r>{PAGE}</w:p></w:footnote></w:footnotes>"#
            ),
        );
    }
    if body.contains("<w:numPr>") {
        add(
            "numbering",
            "numbering.xml",
            format!(
                r#"<w:numbering {NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ),
        );
    }
    if body.contains("r:embed") {
        use base64::Engine;
        rels.push_str(r#"<Relationship Id="image" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image.png"/>"#);
        let png = base64::engine::general_purpose::STANDARD
            .decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
            .unwrap();
        parts.push(("word/media/image.png".into(), png));
    }
    types.push_str("</Types>");
    rels.push_str("</Relationships>");
    parts.push(("[Content_Types].xml".into(), types.into_bytes()));
    parts.push(("word/_rels/document.xml.rels".into(), rels.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn document(body: &str) -> Document {
    Document::open(&docx(body, "", "")).unwrap()
}

fn table(rows: &str) -> String {
    format!(r#"<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>{rows}</w:tbl>"#)
}

fn row(content: &str) -> String {
    format!("<w:tr><w:tc>{content}</w:tc></w:tr>")
}

fn chart_pages(body: &str, chart: &str) -> DocumentPages {
    Document::open(&docx(body, chart, ""))
        .unwrap()
        .read_pages(0, None)
        .unwrap()
}

#[test]
fn values_are_complete_until_the_parser_limit() {
    for (count, series) in [(5_001usize, 2), (100_003, 1)] {
        let points: String = (0..count)
            .map(|n| format!(r#"<c:pt idx="{n}"><c:v>{n}</c:v></c:pt>"#))
            .collect();
        let data = format!("<c:ser><c:val><c:numLit>{points}</c:numLit></c:val></c:ser>");
        let chart = format!("<c:lineChart>{}</c:lineChart>", data.repeat(series));
        let pages = chart_pages(&format!("<w:p>{DRAWING}</w:p>"), &chart);
        let result = &pages.pages[0].charts[0];
        assert_eq!(result.series.len(), series);
        assert_eq!(result.omitted_series, 0);
        assert_eq!(result.omitted_points, count.saturating_sub(100_000));
        for values in &result.series {
            assert_eq!(values.values.len() + result.omitted_points, count);
            for (index, value) in values.values.iter().enumerate() {
                assert_eq!(*value, Some(index as f64));
            }
        }
    }
}

#[test]
fn chart_data_follows_every_anchor_and_pictures_are_separate() {
    let alone = format!("<w:p>{DRAWING}</w:p>");
    let next_to_text = format!("<w:p><w:r><w:t>Sales</w:t></w:r>{DRAWING}</w:p>");
    let boxed = format!(
        r#"<w:p><w:r><w:drawing><wp:anchor relativeHeight="1" behindDoc="0" layoutInCell="1" allowOverlap="1"><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2743200" cy="1600200"/><wp:wrapNone/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>{next_to_text}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"#
    );
    let revised = boxed.replace(
        "<w:r><w:t>Sales</w:t></w:r>",
        r#"<w:del w:author="Editor" w:id="1"><w:r><w:delText>Old</w:delText></w:r></w:del><w:ins w:author="Editor" w:id="2"><w:r><w:t>Sales</w:t></w:r></w:ins>"#,
    );
    let reference = chart_pages(&alone, CHART);
    let expected = &reference.pages[0].charts;
    assert_eq!(expected.len(), 1);
    assert_eq!(expected[0].series[0].values, [Some(0.5)]);
    assert_eq!(expected[0].series[0].number_format.as_deref(), Some("0%"));
    assert_eq!(expected[0].alt_text.as_deref(), Some("Quarterly sales"));
    for body in [
        next_to_text,
        table(&row(&alone)),
        table(&row(&boxed)),
        boxed,
        revised,
    ] {
        let read = chart_pages(&body, CHART);
        assert_eq!(&read.pages[0].charts, expected);
        assert!(read.pages[0].images.is_empty());
        if body.contains("txbxContent") {
            assert_eq!(read.pages[0].text, "Sales");
            assert_eq!(
                read.pages[0].paragraphs[0].in_table,
                body.starts_with("<w:tbl>")
            );
        }
    }
    let both = chart_pages(&format!("<w:p>{DRAWING}{PICTURE}{DRAWING}</w:p>"), CHART);
    let page = &both.pages[0];
    assert_eq!(page.charts.len(), 2);
    assert_eq!(page.images.len(), 1);
    assert_eq!(page.images[0].rel_id.as_deref(), Some("image"));
    assert_eq!((page.images[0].width, page.images[0].height), (36.0, 18.0));
}

#[test]
fn scatter_series_have_independent_x_values_and_blanks() {
    let series = |x| {
        format!(
            r#"<c:ser><c:xVal><c:numLit><c:pt idx="0"><c:v>{x}</c:v></c:pt></c:numLit></c:xVal><c:yVal><c:numLit><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="2"><c:v>7</c:v></c:pt></c:numLit></c:yVal></c:ser>"#
        )
    };
    let chart = format!(
        "<c:scatterChart>{}{}</c:scatterChart>",
        series(1),
        series(2)
    );
    let pages = chart_pages(&format!("<w:p>{DRAWING}</w:p>"), &chart);
    let chart = &pages.pages[0].charts[0];
    assert!(chart.categories.is_empty());
    assert_eq!(chart.series.len(), 2);
    assert_eq!(chart.series[0].x_values, [Some(1.0)]);
    assert_eq!(chart.series[1].x_values, [Some(2.0)]);
    assert_eq!(chart.series[1].values, [Some(5.0), None, Some(7.0)]);
}

fn numbered(count: usize) -> Vec<String> {
    (0..count).map(|i| format!("word{i:04}")).collect()
}

fn paragraph(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn paragraphs(words: &[String]) -> String {
    words.iter().map(|word| paragraph(word)).collect()
}

fn check_split(body: &str, expected: &[String]) -> DocumentPages {
    let doc = document(body);
    let read = doc.read_pages(0, None).unwrap();
    assert!(read.page_count >= 3);
    let words: Vec<_> = read
        .pages
        .iter()
        .flat_map(|p| p.text.split_whitespace())
        .collect();
    assert_eq!(words, expected);
    let middle = doc.read_pages(1, Some(1)).unwrap();
    assert_eq!(middle.pages, read.pages[1..2]);
    if body.contains("<w:tbl>") {
        // Every word in a table is a line of its own.
        for page in &read.pages {
            let words = page.text.split_whitespace().count();
            assert_eq!(words, shown_lines(&doc, page.index), "page {}", page.index);
        }
    }
    read
}

/// Counts the lines a rendered page shows. A line hidden by a clip leaves no ink.
fn shown_lines(doc: &Document, page: usize) -> usize {
    let options = RenderOptions {
        scale: 2.0,
        ..Default::default()
    };
    let png = doc.render_png(PngTarget { page }, &options).unwrap().bytes;
    let mut reader = png::Decoder::new(std::io::Cursor::new(png))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let width = reader.next_frame(&mut pixels).unwrap().line_size;
    let ink: Vec<_> = pixels
        .chunks(width)
        .map(|row| row.chunks(4).any(|pixel| pixel[0] < 128))
        .collect();
    ink.windows(2).filter(|pair| !pair[0] && pair[1]).count()
}

#[test]
fn a_split_row_reads_only_the_paragraphs_painted_on_each_page() {
    let words = numbered(120);
    let read = check_split(&table(&row(&paragraphs(&words))), &words);
    for page in &read.pages {
        let row = &page.tables[0].rows[0];
        assert_eq!(row.continued_from_previous, page.index > 0);
        assert_eq!(row.continued_on_next, page.index + 1 < read.page_count);
        assert_eq!(row.cells[0].text.replace('\n', " "), page.text);
        assert!(page.paragraphs.iter().all(|p| p.in_table));
    }
}

#[test]
fn each_page_reads_only_its_lines_of_a_long_paragraph() {
    let words = numbered(900);
    let body = paragraph(&words.join(" "));
    let read = check_split(&body, &words);
    #[cfg(feature = "pdf")]
    {
        let (_, painted, ..) = document(&body)
            .pdf_agreement_data(&Default::default())
            .unwrap();
        assert_eq!(painted.len(), read.page_count);
        for (page, (paint, _)) in read.pages.iter().zip(&painted) {
            assert!(page.text.split_whitespace().eq(paint.split_whitespace()));
        }
    }
    for page in &read.pages {
        assert_eq!(page.paragraphs.len(), 1);
        let p = &page.paragraphs[0];
        assert_eq!(p.text, page.text);
        assert_eq!(p.continued_from_previous, page.index > 0);
        assert_eq!(p.continued_on_next, page.index + 1 < read.page_count);
    }
}

#[test]
fn a_nested_table_stays_inside_its_split_parent_cell() {
    let words = numbered(120);
    let rows: String = words[50..55]
        .iter()
        .map(|word| row(&paragraph(word)))
        .collect();
    let cell = [
        paragraphs(&words[..50]),
        table(&rows),
        paragraphs(&words[55..]),
    ]
    .concat();
    let read = check_split(&table(&row(&cell)), &words);
    assert!(read.pages.iter().all(|page| page.tables.len() == 1));
    let nested: Vec<_> = read
        .pages
        .iter()
        .flat_map(|page| &page.tables[0].rows[0].cells[0].tables)
        .collect();
    assert_eq!(nested.len(), 1);
    assert!(!nested[0].continued_from_previous && !nested[0].continued_on_next);
    let lines: Vec<_> = nested[0]
        .rows
        .iter()
        .map(|r| r.cells[0].text.as_str())
        .collect();
    assert_eq!(lines, words[50..55]);
}

#[test]
fn a_vertical_merge_reads_its_later_lines_across_the_break() {
    let words = numbered(120);
    let mut body = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>{}</w:tc><w:tc><w:p/></w:tc></w:tr>"#,
        paragraphs(&words)
    );
    body.push_str(
        &"<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>"
            .repeat(119),
    );
    body.push_str("</w:tbl>");
    let read = check_split(&body, &words);
    let cell = &read.pages[0].tables[0].rows[0].cells[0];
    assert_eq!(cell.v_merge.as_deref(), Some("restart"));
    assert!(
        read.pages[1].tables[0]
            .rows
            .iter()
            .flat_map(|r| &r.cells)
            .any(|cell| !cell.text.is_empty())
    );
}

#[test]
fn tracked_deletions_moves_hidden_runs_and_deleted_rows_and_cells_are_omitted() {
    let changes = |id, text: &str| {
        format!(
            r#"<w:p><w:r><w:t>A</w:t></w:r><w:del w:id="{id}" w:author="Editor"><w:r><w:delText>gone</w:delText><w:tab/><w:br/></w:r>{PICTURE}{DRAWING}</w:del><w:ins w:id="{}" w:author="Editor"><w:r><w:t>{text}</w:t></w:r></w:ins><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r></w:p>"#,
            id + 1
        )
    };
    let moved = r#"<w:p><w:moveFrom w:author="Editor" w:id="5"><w:r><w:delText>moved</w:delText></w:r></w:moveFrom></w:p><w:p><w:moveTo w:author="Editor" w:id="6"><w:r><w:t>moved</w:t></w:r></w:moveTo></w:p>"#;
    let rows = format!(
        r#"<w:tr><w:trPr><w:del w:id="7" w:author="Editor"/></w:trPr><w:tc>{}</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:cellDel w:id="8" w:author="Editor"/></w:tcPr>{}</w:tc></w:tr>{}"#,
        paragraph("row"),
        paragraph("cell"),
        row(&changes(3, "new"))
    );
    let body = format!("{}{moved}{}", changes(1, "body"), table(&rows));
    let pages = chart_pages(&body, CHART);
    let page = &pages.pages[0];
    assert_eq!(page.text, "Abody\nmoved\nAnew");
    assert_eq!(page.paragraphs.len(), 3);
    assert!(page.images.is_empty());
    assert!(page.charts.is_empty());
}

#[test]
fn an_equation_reads_as_its_characters_where_it_stands() {
    let math = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=2</m:t></m:r></m:oMath>"#;
    let body = format!("<w:p><w:r><w:t>so </w:t></w:r>{math}<w:r><w:t> holds</w:t></w:r></w:p>");
    let read = document(&body).read_pages(0, None).unwrap();
    assert_eq!(read.pages[0].text, "so x=2 holds");
    assert!(read.pages[0].images.is_empty());
}

#[test]
fn bands_and_notes_use_their_own_fields_and_page_numbers() {
    let body = format!(
        r#"<w:p><w:r><w:t>Body</w:t></w:r>{PAGE}<w:r><w:t>/</w:t></w:r>{TOTAL}</w:p>{BREAK}<w:p><w:r><w:t>Other</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#
    );
    let doc = Document::open(&docx(&body, "", HEADER)).unwrap();
    let read = doc.read_pages(0, None).unwrap();
    assert_eq!(read.page_count, 2);
    assert_eq!(read.pages[0].text, "Body1/2");
    assert_eq!(read.pages[1].text, "Other1");
    assert!(read.pages[0].notes.is_empty());
    assert!(read.pages[1].notes.contains("Note2"));
    for page in read.pages {
        assert_eq!(page.header, format!("H{}", page.index + 1));
        assert_eq!(page.footer, format!("F{}", page.index + 1));
    }
}

#[test]
fn reading_preserves_source_bytes_and_sees_unsaved_edits() {
    let bytes = docx(
        r#"<w:p w14:paraId="11111111"><w:r><w:t>Before</w:t></w:r></w:p>"#,
        "",
        "",
    );
    let mut doc = Document::open(&bytes).unwrap();
    assert_eq!(doc.read_pages(0, None).unwrap().pages[0].text, "Before");
    assert_eq!(doc.save().unwrap(), bytes);
    doc.replace_paragraph_text("11111111", "After").unwrap();
    let edited = doc.read_pages(0, None).unwrap();
    assert_eq!(edited.pages[0].text, "After");
    let reopened = Document::open(&doc.save().unwrap()).unwrap();
    assert_eq!(edited, reopened.read_pages(0, None).unwrap());
}

#[test]
fn windows_use_physical_pages_and_keep_the_total_count() {
    let doc = document(&paragraphs(&numbered(120)));
    let all = doc.read_pages(0, None).unwrap();
    assert!(all.page_count >= 3);
    assert_eq!(all.page_count, all.pages.len());
    #[cfg(feature = "pdf")]
    {
        let (_, pages, ..) = doc.pdf_agreement_data(&Default::default()).unwrap();
        assert_eq!(all.page_count, pages.len());
    }
    for (start, limit) in [
        (all.page_count + 1, None),
        (0, Some(0)),
        (usize::MAX, Some(usize::MAX)),
    ] {
        let window = doc.read_pages(start, limit).unwrap();
        assert_eq!(window.page_count, all.page_count);
        assert!(window.pages.is_empty());
    }
    assert_eq!(doc.read_pages(1, Some(2)).unwrap().pages, all.pages[1..3]);
    assert_eq!(doc.read_pages(1, None).unwrap().pages, all.pages[1..]);
    assert_eq!(
        doc.read_pages(1, Some(usize::MAX)).unwrap().pages,
        all.pages[1..]
    );
}

#[test]
fn repeated_headers_are_read_again_only_in_text_and_rows() {
    let header = r#"<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc></w:tr>"#;
    let rows: String = numbered(100)
        .iter()
        .map(|word| row(&paragraph(word)))
        .collect();
    let body = format!(
        r#"<w:p w14:paraId="12345678"><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Entry</w:t></w:r></w:p>{}"#,
        table(&format!("{header}{rows}"))
    );
    let read = document(&body).read_pages(0, None).unwrap();
    let first = &read.pages[0];
    assert!(first.text.starts_with("Title\n1. Entry\nHeader\n"));
    assert_eq!(first.paragraphs[0].outline_level, Some(0));
    assert_eq!(first.paragraphs[1].marker.as_deref(), Some("1."));
    assert_eq!(first.paragraphs[1].text, "Entry");
    assert_eq!(first.paragraphs[2].text, "Header");
    assert!(!first.tables[0].rows[0].repeated_header);
    let second = &read.pages[1];
    assert!(second.text.starts_with("Header\n"));
    let header = &second.tables[0].rows[0];
    assert_eq!(header.cells[0].text, "Header");
    assert!(header.repeated_header);
    assert!(second.paragraphs.iter().all(|p| p.text != "Header"));
}

#[test]
fn repeated_headers_do_not_repeat_media() {
    let header = format!(
        "<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p>{DRAWING}{PICTURE}</w:p></w:tc></w:tr>"
    );
    let rows: String = numbered(45)
        .iter()
        .map(|word| row(&paragraph(word)))
        .collect();
    let read = chart_pages(&table(&format!("{header}{rows}")), CHART);
    assert_eq!(read.pages[0].charts.len(), 1);
    assert_eq!(read.pages[0].images.len(), 1);
    assert!(read.pages[1].tables[0].rows[0].repeated_header);
    for page in &read.pages[1..] {
        assert!(page.charts.is_empty() && page.images.is_empty());
    }
}

#[test]
fn cell_separators_are_flat_only_in_the_body() {
    let content = "<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>d</w:t></w:r></w:p>";
    let body = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>{content}</w:tc><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        paragraph("e")
    );
    let read = document(&body).read_pages(0, None).unwrap();
    let page = &read.pages[0];
    assert_eq!(page.text, "a b c d\te");
    let cell = &page.tables[0].rows[0].cells[0];
    assert_eq!(cell.text, "a\tb\nc\nd");
    assert_eq!(cell.grid_span, Some(2));
    assert_eq!(page.paragraphs.len(), 3);
}

#[test]
fn a_header_with_only_hidden_content_reads_as_empty() {
    let header = "<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>";
    let doc = Document::open(&docx(&paragraph("Body"), "", header)).unwrap();
    let page = &doc.read_pages(0, None).unwrap().pages[0];
    assert_eq!(page.text, "Body");
    assert_eq!((page.header.as_str(), page.footer.as_str()), ("", "F1"));
}

fn merge(value: &str, content: &str) -> String {
    format!(r#"<w:tc><w:tcPr><w:vMerge w:val="{value}"/></w:tcPr>{content}</w:tc>"#)
}

fn columns(count: usize, rows: &str) -> String {
    let columns = r#"<w:gridCol w:w="1700"/>"#.repeat(count);
    format!("<w:tbl><w:tblGrid>{columns}</w:tblGrid>{rows}</w:tbl>")
}

#[test]
fn a_merged_cell_keeps_its_column_in_every_row_it_covers() {
    let words = numbered(120);
    let last = |n: usize| format!("<w:tc>{}</w:tc>", paragraph(&format!("last{n}")));
    let mut rows = format!(
        "<w:tr>{}{}{}</w:tr>",
        merge("restart", &paragraph("first")),
        merge("restart", &paragraphs(&words)),
        last(0)
    );
    for n in 1..120 {
        rows.push_str(&format!(
            "<w:tr>{0}{0}{1}</w:tr>",
            merge("continue", "<w:p/>"),
            last(n)
        ));
    }
    let read = document(&columns(3, &rows)).read_pages(0, None).unwrap();
    assert!(read.page_count >= 3);
    let roles = |row: &betteroffice_docx::PageTableRow| {
        row.cells
            .iter()
            .map(|cell| cell.v_merge.clone())
            .collect::<Vec<_>>()
    };
    let (restart, next) = (Some("restart".to_owned()), Some("continue".to_owned()));
    let first = &read.pages[0].tables[0].rows;
    assert_eq!(roles(&first[0]), [restart.clone(), restart, None]);
    assert_eq!(first[0].cells[0].text, "first");
    assert_eq!(roles(&first[1]), [next.clone(), next.clone(), None]);
    assert!(read.pages[0].text.contains("\n\t\tlast1\n"));
    let second = &read.pages[1].tables[0].rows[0];
    assert_eq!(roles(second), [next.clone(), next, None]);
    assert_eq!(second.cells[0].text, "");
    assert!(second.cells[1].text.starts_with("word"));
    assert_eq!(second.cells[2].text, format!("last{}", second.index));
    let mut read_words = Vec::new();
    for page in &read.pages {
        read_words.extend(
            page.text
                .split_whitespace()
                .filter(|w| w.starts_with("word")),
        );
    }
    assert_eq!(read_words, words);
}

#[test]
fn text_merged_into_deleted_rows_is_read_in_its_column() {
    let words = numbered(120);
    let row = |mark: &str, first: String, second: String| {
        format!(
            "<w:tr>{mark}{first}{second}<w:tc>{}</w:tc></w:tr>",
            paragraph("last")
        )
    };
    let mut rows = row(
        "",
        merge("restart", &paragraph("first")),
        merge("restart", &paragraphs(&words)),
    );
    let next = || merge("continue", "<w:p/>");
    let deleted = r#"<w:trPr><w:del w:id="1" w:author="Editor"/></w:trPr>"#;
    rows.push_str(&row(deleted, next(), next()).repeat(119));
    let read = document(&columns(3, &rows)).read_pages(0, None).unwrap();
    assert!(read.page_count >= 3);
    let text: String = read.pages.iter().map(|p| p.text.clone() + "\n").collect();
    let read_words = text.split_whitespace().filter(|w| w.starts_with("word"));
    assert_eq!(read_words.collect::<Vec<_>>(), words);
    assert_eq!(text.matches("last").count(), 1);
    for page in &read.pages[1..] {
        let [row] = &page.tables[0].rows[..] else {
            panic!("{:?}", page.tables);
        };
        let cells: Vec<_> = row.cells.iter().map(|cell| cell.text.as_str()).collect();
        assert_eq!((cells.len(), cells[0], cells[2]), (3, "", ""));
        assert!(cells[1].starts_with("word") && page.text.starts_with("\tword"));
    }
}

#[test]
fn a_deleted_cell_in_a_deleted_row_keeps_its_column() {
    let words = numbered(120);
    let row = |mark: &str, cell: &str, last: String| {
        let first = paragraph("first");
        format!("<w:tr>{mark}<w:tc>{first}</w:tc><w:tc>{cell}{first}</w:tc>{last}</w:tr>")
    };
    let mut rows = row("", "", merge("restart", &paragraphs(&words)));
    let deleted = row(
        r#"<w:trPr><w:del w:id="1" w:author="Editor"/></w:trPr>"#,
        r#"<w:tcPr><w:cellDel w:id="2" w:author="Editor"/></w:tcPr>"#,
        merge("continue", "<w:p/>"),
    );
    rows.push_str(&deleted.repeat(119));
    let read = document(&columns(3, &rows)).read_pages(0, None).unwrap();
    assert!(read.page_count >= 3);
    for page in &read.pages[1..] {
        assert!(page.text.starts_with("\t\tword"), "{:?}", page.text);
        assert_eq!(page.tables[0].rows[0].cells.len(), 3);
    }
}

#[test]
fn a_deleted_merged_cell_is_left_out_of_every_row_it_covers() {
    let words = numbered(120);
    let row = |mark: &str, first: String, second: String| {
        let last = paragraph("last");
        format!("<w:tr>{mark}{first}{second}<w:tc>{last}</w:tc></w:tr>")
    };
    let first = merge("restart", &paragraph("gone")).replace(
        "</w:tcPr>",
        r#"<w:cellDel w:id="2" w:author="Editor"/></w:tcPr>"#,
    );
    let mut rows = row("", first, merge("restart", &paragraphs(&words)));
    let next = || merge("continue", "<w:p/>");
    let deleted = r#"<w:trPr><w:del w:id="1" w:author="Editor"/></w:trPr>"#;
    rows.push_str(&row(deleted, next(), next()).repeat(119));
    let read = document(&columns(3, &rows)).read_pages(0, None).unwrap();
    assert!(read.page_count >= 3);
    for page in &read.pages {
        assert!(page.text.starts_with("word"), "{:?}", page.text);
        assert_eq!(page.tables[0].rows[0].cells.len(), 2);
    }
}

#[test]
fn a_nested_table_in_a_merged_cell_says_that_it_goes_on() {
    let words = numbered(120);
    let nested = format!("{}<w:p/>", table(&row(&paragraphs(&words))));
    let mut rows = format!(
        "<w:tr>{}<w:tc><w:p/></w:tc></w:tr>",
        merge("restart", &nested)
    );
    let next = format!(
        "<w:tr>{}<w:tc><w:p/></w:tc></w:tr>",
        merge("continue", "<w:p/>")
    );
    rows.push_str(&next.repeat(119));
    let read = check_split(&columns(2, &rows), &words);
    let nested: Vec<_> = read
        .pages
        .iter()
        .flat_map(|page| &page.tables[0].rows)
        .flat_map(|row| &row.cells[0].tables)
        .map(|table| (table.continued_from_previous, table.continued_on_next))
        .collect();
    assert_eq!(nested.len(), read.page_count);
    for (page, flags) in nested.into_iter().enumerate() {
        assert_eq!(flags, (page > 0, page + 1 < read.page_count));
    }
}

#[test]
fn a_paragraph_over_two_columns_is_read_whole_on_its_page() {
    let words = numbered(1500);
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr><w:pgSz w:w="9000" w:h="8640"/><w:pgMar w:top="1080" w:right="900" w:bottom="1080" w:left="900"/><w:cols w:num="2" w:space="400"/></w:sectPr></w:pPr><w:r><w:t>{}</w:t></w:r></w:p>"#,
        words.join(" ")
    );
    let read = document(&body).read_pages(0, None).unwrap();
    let pages: Vec<_> = read.pages.iter().filter(|p| !p.text.is_empty()).collect();
    assert!(pages.len() >= 3);
    for (index, page) in pages.iter().enumerate() {
        let [paragraph] = &page.paragraphs[..] else {
            panic!("{} paragraphs", page.paragraphs.len());
        };
        assert_eq!(paragraph.text, page.text);
        assert!(!page.text.contains('\n'));
        assert_eq!(paragraph.continued_from_previous, index > 0);
        assert_eq!(paragraph.continued_on_next, index + 1 < pages.len());
    }
    let read_words = pages.iter().flat_map(|page| page.text.split_whitespace());
    assert_eq!(read_words.collect::<Vec<_>>(), words);
}

#[test]
fn lines_an_exact_row_hides_do_not_go_on() {
    let body = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr><w:tc><w:p><w:r><w:t>{}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        numbered(60).join(" ")
    );
    let read = document(&body).read_pages(0, None).unwrap();
    assert_eq!(read.page_count, 1);
    let paragraph = &read.pages[0].paragraphs[0];
    assert!(paragraph.text.starts_with("word0000") && !paragraph.text.contains("word0059"));
    assert!(!paragraph.continued_on_next);
}

#[test]
fn a_drawn_rule_is_no_paragraph() {
    let rule = r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:rect style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" fillcolor="gray" stroked="f"/></w:pict></w:r></w:p>"#;
    let body = [paragraph("A").as_str(), rule, &paragraph("B")].concat();
    let page = &document(&body).read_pages(0, None).unwrap().pages[0];
    assert_eq!(page.text, "A\nB");
    assert_eq!(page.paragraphs.len(), 2);
    let item = rule.replace(
        "<w:p>",
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>"#,
    );
    let page = &document(&item).read_pages(0, None).unwrap().pages[0];
    assert_eq!(
        (page.text.as_str(), page.paragraphs[0].text.as_str()),
        ("1.", "")
    );
    // A zero-width space of the document itself stays.
    let run =
        |style: &str, text: &str| format!("<w:r><w:rPr>{style}</w:rPr><w:t>{text}</w:t></w:r>");
    let runs = [run("", "A"), run("<w:b/>", "\u{200b}"), run("", "B")].concat();
    let body = rule.replace("</w:p>", &format!("{runs}</w:p>"));
    let page = &document(&body).read_pages(0, None).unwrap().pages[0];
    assert_eq!(page.text, "A\u{200b}B");
}

#[test]
fn a_deleted_floating_picture_is_left_out() {
    let floating = PICTURE
        .replace("<wp:inline>", r#"<wp:anchor behindDoc="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#)
        .replace("<wp:docPr", r#"<wp:wrapSquare wrapText="bothSides"/><wp:docPr"#)
        .replace("</wp:inline>", "</wp:anchor>");
    let deleted = format!(r#"<w:del w:id="1" w:author="Editor">{floating}</w:del>"#);
    for (picture, count) in [(&floating, 1), (&deleted, 0)] {
        let body = format!("<w:p>{picture}<w:r><w:t>A</w:t></w:r></w:p>");
        let page = &document(&body).read_pages(0, None).unwrap().pages[0];
        assert_eq!((page.text.as_str(), page.images.len()), ("A", count));
    }
}

#[test]
fn a_list_item_without_text_keeps_its_marker() {
    let item = |run: &str| {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>{run}</w:p>"#
        )
    };
    let text = |text: &str| item(&format!("<w:r><w:t>{text}</w:t></w:r>"));
    let body = [text("One"), item(""), text("Three")].concat();
    let page = &document(&body).read_pages(0, None).unwrap().pages[0];
    assert_eq!(page.text, "1. One\n2.\n3. Three");
    assert_eq!(page.paragraphs[1].marker.as_deref(), Some("2."));
    assert_eq!(page.paragraphs[1].text, "");
}

#[test]
fn a_deleted_equation_is_left_out() {
    let math = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=2</m:t></m:r></m:oMath>"#;
    let delete = |inner: &str| format!(r#"<w:del w:id="1" w:author="Editor">{inner}</w:del>"#);
    for deleted in [
        delete(&format!(
            r#"<w:hyperlink w:anchor="b">{math}</w:hyperlink>"#
        )),
        format!(
            "<w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>",
            delete(math)
        ),
        delete(&format!(
            "<w:sdt><w:sdtContent>{math}</w:sdtContent></w:sdt>"
        )),
        // Nothing to typeset, so it is laid out as text.
        delete(&format!(
            r#"<w:hyperlink w:anchor="b">{}</w:hyperlink>"#,
            math.replace("<m:r><m:t>x=2</m:t></m:r>", "")
        )),
    ] {
        let body = format!("<w:p><w:r><w:t>A</w:t></w:r>{deleted}</w:p>");
        let read = document(&body).read_pages(0, None).unwrap();
        assert_eq!(read.pages[0].text, "A");
    }
}

#[test]
fn a_picture_is_listed_in_a_group_and_after_a_character_the_shaper_refuses() {
    let group = r#"<w:p><w:r><w:drawing><wp:inline xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wp:extent cx="1905000" cy="952500"/><wp:docPr id="1" name="Group"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/><a:chOff x="0" y="0"/><a:chExt cx="1905000" cy="952500"/></a:xfrm></wpg:grpSpPr><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="image"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#;
    let after = format!("<w:p><w:r><w:t>See\u{2028}</w:t></w:r>{PICTURE}</w:p>");
    for body in [group, after.as_str()] {
        let read = document(body).read_pages(0, None).unwrap();
        let [image] = &read.pages[0].images[..] else {
            panic!("{:?}", read.pages[0].images);
        };
        assert_eq!(image.rel_id.as_deref(), Some("image"));
        assert_eq!((image.width, image.height), (36.0, 18.0));
    }
}

#[test]
fn a_series_keeps_its_bubble_sizes_and_its_own_categories() {
    let points = |tag: &str, kind: &str, values: [&str; 2]| {
        let [a, b] = values;
        format!(
            r#"<c:{tag}><c:{kind}Lit><c:pt idx="0"><c:v>{a}</c:v></c:pt><c:pt idx="1"><c:v>{b}</c:v></c:pt></c:{kind}Lit></c:{tag}>"#
        )
    };
    let body = format!("<w:p>{DRAWING}</w:p>");
    let bubbles = format!(
        "<c:bubbleChart><c:ser>{}{}{}</c:ser></c:bubbleChart>",
        points("xVal", "num", ["1", "2"]),
        points("yVal", "num", ["3", "4"]),
        points("bubbleSize", "num", ["5", "6"])
    );
    let read = chart_pages(&body, &bubbles);
    let series = &read.pages[0].charts[0].series[0];
    assert_eq!(series.x_values, [Some(1.0), Some(2.0)]);
    assert_eq!(series.values, [Some(3.0), Some(4.0)]);
    assert_eq!(series.bubble_sizes, [Some(5.0), Some(6.0)]);
    let plot = |tag: &str, labels: [&str; 2]| {
        format!(
            "<c:{tag}><c:ser>{}{}</c:ser></c:{tag}>",
            points("cat", "str", labels),
            points("val", "num", ["1", "2"])
        )
    };
    let combined = [
        plot("barChart", ["A", "B"]),
        plot("lineChart", ["A", "B"]),
        plot("areaChart", ["C", "D"]),
    ];
    let read = chart_pages(&body, &combined.concat());
    let chart = &read.pages[0].charts[0];
    assert_eq!(chart.categories, ["A", "B"]);
    assert!(chart.series[0].categories.is_empty() && chart.series[1].categories.is_empty());
    assert_eq!(chart.series[2].categories, ["C", "D"]);
}
