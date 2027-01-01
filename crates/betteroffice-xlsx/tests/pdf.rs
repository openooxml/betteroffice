#![cfg(feature = "pdf")]

use std::collections::HashMap;
use std::io::Read;

use betteroffice_xlsx::{
    CalculationOptions, Error, Op, PdfOptions, SheetId, Workbook, pdf_warning_kind_name,
};
use flate2::bufread::ZlibDecoder;

fn book(settings: &str) -> Workbook {
    let parts = [
        (
            "xl/workbook.xml".into(),
            br#"<workbook><sheets>
                <sheet name="Data" sheetId="1" r:id="r1"/>
                <sheet name="Private" sheetId="2" state="veryHidden" r:id="r2"/>
                <sheet name="Last" sheetId="3" r:id="r3"/>
            </sheets><definedNames>
                <definedName name="_xlnm.Print_Area" localSheetId="0">Data!$B$1:$B$3</definedName>
                <definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1</definedName>
            </definedNames></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            br#"<Relationships>
                <Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
                <Relationship Id="r3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
                <Relationship Id="r4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
            </Relationships>"#.to_vec(),
        ),
        (
            "xl/styles.xml".into(),
            br#"<styleSheet><cellXfs count="1"><xf/></cellXfs>
                <dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></dxf></dxfs>
            </styleSheet>"#.to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".into(),
            format!(
                r#"<worksheet><sheetData>
                    <row r="1"><c r="A1"><v>9</v></c></row>
                    <row r="2"><c r="B2" t="inlineStr"><is><t>LABEL</t></is></c></row>
                    <row r="3"><c r="B3"><v>4</v></c></row>
                    <row r="99"><c r="B99"><v>888</v></c></row>
                </sheetData><mergeCells><mergeCell ref="A1:B1"/></mergeCells>
                <conditionalFormatting sqref="A1">
                    <cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>5</formula></cfRule>
                </conditionalFormatting>
                <hyperlinks><hyperlink ref="B2" r:id="url"/></hyperlinks>
                {settings}
                <headerFooter><oddHeader>&amp;C&amp;F/&amp;P/&amp;N</oddHeader><oddFooter>&amp;D/&amp;T</oddFooter></headerFooter>
                <rowBreaks><brk id="2" man="1"/></rowBreaks></worksheet>"#
            )
            .into_bytes(),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".into(),
            br#"<Relationships><Relationship Id="url" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/" TargetMode="External"/></Relationships>"#.to_vec(),
        ),
        (
            "xl/worksheets/sheet2.xml".into(),
            br#"<worksheet><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData></worksheet>"#.to_vec(),
        ),
        (
            "xl/worksheets/sheet3.xml".into(),
            format!(
                r#"<worksheet><sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData>{settings}</worksheet>"#
            )
            .into_bytes(),
        ),
    ];
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn decoded_stream(bytes: &mut &[u8]) -> Vec<u8> {
    let start = bytes.windows(8).position(|w| w == b"\nstream\n").unwrap();
    let mut stream = &std::mem::take(bytes)[start + 8..];
    let mut content = Vec::new();
    ZlibDecoder::new(&mut stream)
        .read_to_end(&mut content)
        .unwrap();
    *bytes = stream;
    content
}

fn page_stream(bytes: &mut &[u8]) -> String {
    String::from_utf8(decoded_stream(bytes)).unwrap()
}

fn text(pdf: &str, content: &str) -> String {
    let cmap: HashMap<_, _> = pdf
        .lines()
        .filter_map(|line| {
            let (cid, unicode) = line.trim().strip_prefix('<')?.split_once("> <")?;
            let value = u32::from_str_radix(unicode.strip_suffix('>')?, 16).ok()?;
            Some((cid.to_ascii_uppercase(), char::from_u32(value)?))
        })
        .collect();
    content
        .lines()
        .filter(|line| line.ends_with("] TJ"))
        .flat_map(|line| line.split('<').skip(1))
        .filter_map(|code| cmap.get(&code[..4]).copied())
        .collect()
}

const TITLE: &str = "ABCDEFGHIJKLMNOPQRST";

fn spill_book() -> Workbook {
    spill_book_with_rows("", "", LAST_SHEET)
}

const LAST_SHEET: &str =
    r#"<worksheet><sheetData><row r="1"><c r="A1"><v>9</v></c></row></sheetData></worksheet>"#;

fn spill_book_with_rows(rows: &str, settings: &str, last_sheet: &str) -> Workbook {
    let parts = [
        (
            "xl/workbook.xml".into(),
            br#"<workbook><sheets>
                <sheet name="Data" sheetId="1" r:id="r1"/>
                <sheet name="Last" sheetId="2" r:id="r2"/>
            </sheets></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            br#"<Relationships>
                <Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
            </Relationships>"#.to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".into(),
            format!(
                r#"<worksheet><cols><col min="1" max="2" width="5" customWidth="1"/></cols>
                <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{TITLE}</t></is></c></row>{rows}</sheetData>
                {settings}
                <colBreaks><brk id="1" man="1"/><brk id="2" man="1"/></colBreaks></worksheet>"#
            )
            .into_bytes(),
        ),
        (
            "xl/worksheets/sheet2.xml".into(),
            last_sheet.as_bytes().to_vec(),
        ),
    ];
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[test]
fn each_page_copies_only_its_part_of_the_spill() {
    let export = spill_book()
        .export_pdf(&PdfOptions::default().sheets([SheetId(0)]))
        .unwrap();
    assert_eq!(export.page_sources.len(), 3);
    let pdf = String::from_utf8_lossy(&export.bytes);
    let mut bytes = export.bytes.as_slice();
    let mut joined = String::new();
    for _ in &export.page_sources {
        let part = text(&pdf, &page_stream(&mut bytes));
        assert!(part.len() > 1 && part.len() < TITLE.len(), "{part}");
        joined.push_str(&part);
    }
    assert_eq!(joined, TITLE);
}

#[test]
fn clipping_keeps_blocked_text_left_overflow_and_repeated_titles() {
    let parts = [
        (
            "xl/workbook.xml".into(),
            br#"<workbook><sheets><sheet name="Data" sheetId="1" r:id="r1"/></sheets>
              <definedNames>
                <definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$D$4</definedName>
                <definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A</definedName>
              </definedNames></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            br#"<Relationships>
              <Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
              <Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
            </Relationships>"#.to_vec(),
        ),
        (
            "xl/styles.xml".into(),
            br#"<styleSheet><cellXfs count="2"><xf/>
              <xf applyAlignment="1"><alignment horizontal="right"/></xf>
            </cellXfs></styleSheet>"#.to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".into(),
            br#"<worksheet><cols><col min="1" max="4" width="3" customWidth="1"/></cols>
              <sheetData>
                <row r="1"><c r="A1" t="inlineStr"><is><t>REPEATEDTITLE</t></is></c></row>
                <row r="2"><c r="C2" t="inlineStr"><is><t>ACCOUNT123456789</t></is></c><c r="D2"><v>7</v></c></row>
                <row r="3"><c r="A3" s="1" t="inlineStr"><is><t>RIGHTALIGNED</t></is></c></row>
                <row r="4"><c r="C4" t="inlineStr"><is><t>abcdefghijklmnop</t></is></c></row>
              </sheetData>
              <printOptions headings="1"/><pageSetup blackAndWhite="1"/>
              <colBreaks><brk id="3" man="1"/></colBreaks></worksheet>"#.to_vec(),
        ),
    ];
    let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let export = workbook.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(export.page_sources.len(), 2);
    let pdf = String::from_utf8_lossy(&export.bytes);
    let mut bytes = export.bytes.as_slice();
    let first = text(&pdf, &page_stream(&mut bytes));
    let second = text(&pdf, &page_stream(&mut bytes));
    assert!(first.contains("ACCOUNT123456789"), "{first}");
    for page in [&first, &second] {
        assert_eq!(page.matches("REPEATEDTITLE").count(), 1, "{page}");
        assert_eq!(page.matches("RIGHTALIGNED").count(), 1, "{page}");
        assert!(page.contains(|c: char| c.is_ascii_lowercase()), "{page}");
    }
    let body: String = first
        .chars()
        .chain(second.chars())
        .filter(char::is_ascii_lowercase)
        .collect();
    assert_eq!(body, "abcdefghijklmnop");
}

#[test]
fn spill_and_footer_use_the_shorter_page_count_before_the_workbook_limit() {
    let workbook = spill_book_with_rows(
        r#"<row r="2"><c r="A2"><v>8</v></c></row>"#,
        r#"<headerFooter><oddFooter>&amp;C&amp;P/&amp;N</oddFooter></headerFooter>
            <rowBreaks><brk id="1" man="1"/></rowBreaks>"#,
        LAST_SHEET,
    );
    let options = PdfOptions::default().max_pages(6);
    let export = workbook.export_pdf(&options).unwrap();
    assert_eq!(
        export.page_sources,
        [
            (SheetId(0), 0),
            (SheetId(0), 1),
            (SheetId(0), 2),
            (SheetId(0), 3),
            (SheetId(0), 4),
            (SheetId(1), 0),
        ]
    );
    let pdf = String::from_utf8_lossy(&export.bytes);
    let mut bytes = export.bytes.as_slice();
    for page in 1..=5 {
        let decoded = text(&pdf, &page_stream(&mut bytes));
        assert!(decoded.contains(&format!("{page}/6")), "{decoded}");
        if page == 5 {
            assert!(decoded.contains('T'), "{decoded}");
        }
    }
    assert_eq!(text(&pdf, &page_stream(&mut bytes)), "9");
}

#[test]
fn a_shorter_spill_can_use_the_space_left_by_a_longer_one() {
    let workbook = spill_book_with_rows(
        "",
        "",
        &format!(
            r#"<worksheet><cols><col min="1" max="1" width="5" customWidth="1"/></cols>
                <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{TITLE}</t></is></c></row></sheetData>
                <colBreaks><brk id="1" man="1"/></colBreaks></worksheet>"#
        ),
    );
    let export = workbook
        .export_pdf(&PdfOptions::default().max_pages(3))
        .unwrap();
    assert_eq!(
        export.page_sources,
        [(SheetId(0), 0), (SheetId(1), 0), (SheetId(1), 1)]
    );
}

#[test]
fn spill_pages_cannot_displace_a_later_worksheet() {
    let workbook = spill_book();
    let options = PdfOptions::default();
    assert_eq!(workbook.export_pdf(&options).unwrap().page_sources.len(), 4);
    let limited = workbook.export_pdf(&options.clone().max_pages(3)).unwrap();
    assert_eq!(limited.page_sources, [(SheetId(0), 0), (SheetId(1), 0)]);
    let pdf = String::from_utf8_lossy(&limited.bytes);
    let mut bytes = limited.bytes.as_slice();
    let first = text(&pdf, &page_stream(&mut bytes));
    assert_eq!(first, TITLE);
    assert_eq!(text(&pdf, &page_stream(&mut bytes)), "9");
    assert!(workbook.export_pdf(&options.max_pages(1)).is_err());
}

#[test]
fn prints_merged_titles_colours_links_and_fields_as_extractable_text() {
    let workbook = book(r#"<pageSetup paperSize="1" orientation="landscape"/>"#);
    let options = PdfOptions::default()
        .sheets([SheetId(0)])
        .title("Sales")
        .author("Sam")
        .file_name("BOOK")
        .date("DEC")
        .time("NOON");
    let export = workbook.export_pdf(&options).unwrap();
    assert_eq!(export.page_sources, [(SheetId(0), 0), (SheetId(0), 1)]);
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert_eq!(pdf.matches("/MediaBox [0 0 792 612]").count(), 2);
    assert!(pdf.contains("/Title (Sales)"));
    assert!(pdf.contains("/Author (Sam)"));
    assert!(pdf.contains("/URI (https://example.test/)"));
    assert!(pdf.contains("/ToUnicode "));
    let mut bytes = export.bytes.as_slice();
    for page in 1..=2 {
        let content = page_stream(&mut bytes);
        assert!(content.contains("0 1 0 rg"));
        let decoded = text(&pdf, &content);
        assert!(decoded.contains('9'));
        assert!(decoded.contains(&format!("BOOK/{page}/2")));
        assert!(decoded.contains("DEC/NOON"));
        assert_eq!(decoded.contains("LABEL"), page == 1);
        assert!(!decoded.contains("888"));
    }
}

#[test]
fn moved_and_renamed_sheet_keeps_its_print_area_and_repeated_title() {
    let mut workbook = book("");
    workbook
        .apply_ops(
            vec![
                Op::RenameSheet {
                    sheet: SheetId(0),
                    name: "Sales Data".into(),
                },
                Op::MoveSheet { from: 0, to: 2 },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    let options = PdfOptions::default().sheets([SheetId(2)]);
    let export = workbook.export_pdf(&options).unwrap();
    assert_eq!(export.page_sources, [(SheetId(2), 0), (SheetId(2), 1)]);
    let pdf = String::from_utf8_lossy(&export.bytes);
    let mut bytes = export.bytes.as_slice();
    for _ in 0..2 {
        let decoded = text(&pdf, &page_stream(&mut bytes));
        assert!(decoded.contains('9'));
        assert!(!decoded.contains("888"));
    }
}

#[test]
fn editing_the_print_area_replaces_the_source_name() {
    let mut workbook = book("");
    workbook
        .apply_ops(
            vec![Op::SetDefinedName {
                name: "_xlnm.Print_Area".into(),
                refers_to: "Data!$B$1:$B$2".into(),
                scope: Some(SheetId(0)),
                hidden: None,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let options = PdfOptions::default().sheets([SheetId(0)]);
    let export = workbook.export_pdf(&options).unwrap();
    assert_eq!(export.page_sources, [(SheetId(0), 0)]);
}

#[test]
fn seventeen_large_photos_across_sheets_share_one_image_for_the_repeat() {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut model = xlsx_model::Workbook::default();
    model.sheets.push(xlsx_model::Sheet::new("One"));
    model.sheets.push(xlsx_model::Sheet::new("Two"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let pixels = vec![0; 2048 * 256];
    for i in 0u8..17 {
        let mut bytes = Vec::new();
        let mut encoder = png::Encoder::new(&mut bytes, 2048, 2048);
        encoder.set_color(png::ColorType::Indexed);
        encoder.set_depth(png::BitDepth::One);
        encoder.set_palette(vec![i, 0, 0]);
        let mut writer = encoder.write_header().unwrap();
        writer.write_image_data(&pixels).unwrap();
        writer.finish().unwrap();
        parts.push((format!("xl/media/photo{i}.png"), bytes));
    }
    for sheet in 1..=2 {
        let name = format!("xl/worksheets/sheet{sheet}.xml");
        let (_, xml) = parts.iter_mut().find(|(path, _)| *path == name).unwrap();
        *xml = format!(
            r#"<worksheet xmlns:r="{REL}"><sheetData/><drawing r:id="drawing"/></worksheet>"#
        )
        .into_bytes();
        parts.push((
            format!("xl/worksheets/_rels/sheet{sheet}.xml.rels"),
            format!(
                r#"<Relationships><Relationship Id="drawing" Type="{REL}/drawing" Target="../drawings/drawing{sheet}.xml"/></Relationships>"#
            )
            .into_bytes(),
        ));
        let mut drawing = format!(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}">"#
        );
        let mut rels = String::from("<Relationships>");
        for row in 0..9 {
            let i = (sheet - 1) * 8 + row;
            drawing.push_str(&format!(
                r#"<xdr:oneCellAnchor>
                    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:ext cx="95250" cy="95250"/>
                    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{}" name="Photo{i}"/><xdr:cNvPicPr/></xdr:nvPicPr>
                    <xdr:blipFill><a:blip r:embed="photo{i}"/></xdr:blipFill><xdr:spPr/></xdr:pic>
                    <xdr:clientData/></xdr:oneCellAnchor>"#,
                i + 1
            ));
            rels.push_str(&format!(
                r#"<Relationship Id="photo{i}" Type="{REL}/image" Target="../media/photo{i}.png"/>"#
            ));
        }
        drawing.push_str("</xdr:wsDr>");
        rels.push_str("</Relationships>");
        parts.push((
            format!("xl/drawings/drawing{sheet}.xml"),
            drawing.into_bytes(),
        ));
        parts.push((
            format!("xl/drawings/_rels/drawing{sheet}.xml.rels"),
            rels.into_bytes(),
        ));
    }
    let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let export = workbook.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(export.page_sources, [(SheetId(0), 0), (SheetId(1), 0)]);
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert_eq!(pdf.matches("/Subtype /Image").count(), 17);
    assert_eq!(pdf.matches("/Width 2048").count(), 17);
}

/// An empty sheet with drawings, and what they show: relationship, its type, path and bytes.
fn drawing(anchors: &str, objects: &[(&str, &str, &str, &[u8])]) -> Workbook {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
    let mut model = xlsx_model::Workbook::default();
    model.sheets.push(xlsx_model::Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let sheet = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml");
    sheet.unwrap().1 =
        format!(r#"<worksheet xmlns:r="{REL}"><sheetData/><drawing r:id="d"/></worksheet>"#)
            .into_bytes();
    let relationship = |id: &str, kind: &str, path: &str| {
        format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="../{path}"/>"#)
    };
    let shown: String = objects
        .iter()
        .map(|(id, kind, path, _)| relationship(id, kind, path))
        .collect();
    let drawing = relationship("d", "drawing", "drawings/drawing1.xml");
    for (path, xml) in [
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            format!("<Relationships>{drawing}</Relationships>"),
        ),
        (
            "xl/drawings/drawing1.xml",
            format!(
                r#"<xdr:wsDr xmlns:xdr="{DML}/spreadsheetDrawing" xmlns:a="{DML}/main" xmlns:c="{DML}/chart" xmlns:r="{REL}">{anchors}</xdr:wsDr>"#
            ),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            format!("<Relationships>{shown}</Relationships>"),
        ),
    ] {
        parts.push((path.into(), xml.into_bytes()));
    }
    for (_, _, path, bytes) in objects {
        parts.push((format!("xl/{path}"), bytes.to_vec()));
    }
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn corner(name: &str, col: u32, row: u32) -> String {
    format!(
        "<xdr:{name}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>"
    )
}

fn picture(row: u32, id: &str) -> String {
    let from = corner("from", 0, row);
    format!(
        r#"<xdr:oneCellAnchor>{from}<xdr:ext cx="95250" cy="95250"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{}" name="{id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="{id}"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>"#,
        row + 1
    )
}

fn pixel() -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut writer = png::Encoder::new(&mut bytes, 1, 1).write_header().unwrap();
    writer.write_image_data(&[0]).unwrap();
    writer.finish().unwrap();
    bytes
}

#[test]
fn moved_drawings_take_their_pages_along() {
    let pages = |workbook: &Workbook| {
        let export = workbook.export_pdf(&PdfOptions::default()).unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes).into_owned();
        (
            export.page_sources.len(),
            pdf.matches("/Subtype /Image").count(),
        )
    };
    let image = pixel();
    let mut workbook = drawing(
        &picture(0, "good"),
        &[("good", "image", "media/good.png", &image)],
    );
    assert_eq!(pages(&workbook), (1, 1));
    let rows = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 60,
    };
    let options = CalculationOptions::default();
    workbook.apply_ops(vec![rows], options).unwrap();
    assert_eq!(pages(&workbook), (2, 1));

    let (from, to) = (corner("from", 0, 100), corner("to", 4, 108));
    let chart = format!(
        r#"<xdr:twoCellAnchor>{from}{to}<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="chart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#
    );
    let space = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let mut workbook = drawing(&chart, &[("chart", "chart", "charts/chart1.xml", space)]);
    assert_eq!(pages(&workbook), (3, 0));
    let frame = workbook.model().sheets[0].charts[0].frame_id();
    workbook
        .move_chart(SheetId(0), &frame, 0.0, -1_900.0, options)
        .unwrap();
    assert_eq!(pages(&workbook), (1, 0));
}

#[test]
fn pictures_that_cannot_be_read_leave_no_box() {
    let image = pixel();
    let objects: [(&str, &str, &str, &[u8]); 3] = [
        ("cut", "image", "media/cut.png", b"\x89PNG\r\n\x1a\nbroken"),
        ("jpeg", "image", "media/cut.jpg", b"\xff\xd8\xff\xe0broken"),
        ("good", "image", "media/good.png", &image),
    ];
    let anchors = [picture(0, "cut"), picture(4, "jpeg"), picture(9, "good")];
    let options = PdfOptions::default();
    let export = drawing(&anchors.concat(), &objects)
        .export_pdf(&options)
        .unwrap();
    let mut bytes = export.bytes.as_slice();
    let streams: String = (0..2).map(|_| page_stream(&mut bytes)).collect();
    assert_eq!(streams.matches(" Do\n").count(), 1);
    assert!(!streams.contains("0.75 g"));
    let kinds = export.warnings.iter();
    let kinds = kinds.map(|warning| pdf_warning_kind_name(&warning.kind));
    assert_eq!(kinds.filter(|name| *name == "image_undecodable").count(), 2);
}

#[test]
fn text_without_a_size_is_left_out() {
    let mut model = xlsx_model::Workbook::default();
    let mut format = model.styles.cell_format(None);
    format.font.size_pt = Some(0.0);
    let none = model.styles.intern_cell_format(&format).unwrap();
    let mut sheet = xlsx_model::Sheet::new("Data");
    for (col, text, style) in [(0, "GONE", none), (1, "KEPT", None)] {
        let cell = xlsx_model::Cell {
            value: xlsx_model::CellValue::Text { value: text.into() },
            style,
            ..xlsx_model::Cell::default()
        };
        sheet.set_cell(xlsx_model::CellRef::new(0, col), cell);
    }
    model.sheets.push(sheet);
    let workbook = Workbook::from_model(model).unwrap();
    let export = workbook.export_pdf(&PdfOptions::default()).unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    let page = page_stream(&mut export.bytes.as_slice());
    assert_eq!(text(&pdf, &page), "KEPT");
}

#[test]
fn selection_uses_workbook_order_and_skips_hidden_sheets_by_default() {
    let workbook = book("");
    let options = PdfOptions::default();
    let all = workbook.export_pdf(&options).unwrap();
    let expected = [(SheetId(0), 0), (SheetId(0), 1), (SheetId(2), 0)];
    assert_eq!(all.page_sources, expected);
    let selected = options.sheets([SheetId(2), SheetId(1), SheetId(2)]);
    let visible = workbook.export_pdf(&selected).unwrap();
    assert_eq!(visible.page_sources, [(SheetId(2), 0)]);
    let hidden = workbook.export_pdf(&selected.include_hidden(true)).unwrap();
    assert_eq!(hidden.page_sources, [(SheetId(1), 0), (SheetId(2), 0)]);
    for sheets in [vec![], vec![SheetId(1)], vec![SheetId(3)]] {
        let selection = PdfOptions::default().sheets(sheets);
        assert!(workbook.export_pdf(&selection).is_err());
    }
}

#[test]
fn headings_that_cover_the_grid_are_omitted_once_per_sheet() {
    for dimensions in [
        r#"paperWidth="1.8in""#,
        r#"paperWidth="2in""#,
        r#"paperHeight="1.8in" orientation="landscape""#,
        r#"paperWidth="3in" scale="400""#,
    ] {
        let workbook = book(&format!(
            r#"<printOptions headings="1"/><pageSetup {dimensions}/>"#
        ));
        let options = PdfOptions::default().sheets([SheetId(0)]);
        let export = workbook.export_pdf(&options).unwrap();
        let warnings: Vec<_> = export
            .warnings
            .iter()
            .map(|w| (w.page, pdf_warning_kind_name(&w.kind)))
            .filter(|(_, name)| !name.starts_with("font_"))
            .collect();
        assert_eq!(warnings, [(Some(0), "op_unsupported")]);
        let pdf = String::from_utf8_lossy(&export.bytes);
        let mut bytes = export.bytes.as_slice();
        let pages: Vec<_> = export
            .page_sources
            .iter()
            .map(|_| text(&pdf, &page_stream(&mut bytes)))
            .collect();
        assert!(pages.len() >= 2);
        assert!(pages.iter().any(|page| page.contains("LABEL")));
    }
}

fn drawing_book(first_settings: &str) -> Workbook {
    let mut png = Vec::new();
    let mut encoder = png::Encoder::new(&mut png, 1, 1);
    encoder.set_color(png::ColorType::Rgba);
    encoder.set_depth(png::BitDepth::Eight);
    let mut writer = encoder.write_header().unwrap();
    writer.write_image_data(&[255, 0, 0, 128]).unwrap();
    writer.finish().unwrap();
    let mut parts = vec![
        ("xl/media/logo.png".to_owned(), png),
        (
            "xl/workbook.xml".into(),
            br#"<workbook><sheets>
              <sheet name="First" sheetId="1" r:id="r1"/>
              <sheet name="Second" sheetId="2" r:id="r2"/>
            </sheets></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            br#"<Relationships>
              <Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
              <Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
            </Relationships>"#.to_vec(),
        ),
    ];
    let rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    for (n, settings) in [(1, first_settings), (2, "")] {
        let sheet = format!(
            r#"<worksheet xmlns:r="{rels}"><sheetData>
                <row r="1"><c r="A1"><v>5</v></c></row>
              </sheetData>{settings}<drawing r:id="d"/></worksheet>"#
        );
        let drawing = format!(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="{rels}">
              <xdr:oneCellAnchor>
                <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:ext cx="3600000" cy="2100000"/>
                <xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="bar"/></a:graphicData></a:graphic></xdr:graphicFrame>
                <xdr:clientData/>
              </xdr:oneCellAnchor>
              <xdr:oneCellAnchor>
                <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:ext cx="240000" cy="240000"/>
                <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr>
                <xdr:blipFill><a:blip r:embed="logo"/></xdr:blipFill><xdr:spPr/></xdr:pic>
                <xdr:clientData/>
              </xdr:oneCellAnchor></xdr:wsDr>"#
        );
        let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:varyColors val="0"/>
            <c:ser><c:idx val="0"/><c:order val="0"/>
              <c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>
              <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>4</c:v></c:pt></c:numLit></c:val>
            </c:ser><c:ser><c:idx val="1"/><c:order val="1"/>
              <c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></c:spPr>
              <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>7</c:v></c:pt></c:numLit></c:val>
            </c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
        let sheet_rels = format!(
            r#"<Relationships><Relationship Id="d" Type="{rels}/drawing" Target="../drawings/drawing{n}.xml"/></Relationships>"#
        );
        let drawing_rels = format!(
            r#"<Relationships><Relationship Id="bar" Type="{rels}/chart" Target="../charts/chart{n}.xml"/>
            <Relationship Id="logo" Type="{rels}/image" Target="../media/logo.png"/></Relationships>"#
        );
        for (path, xml) in [
            (format!("worksheets/sheet{n}.xml"), sheet),
            (format!("worksheets/_rels/sheet{n}.xml.rels"), sheet_rels),
            (format!("drawings/drawing{n}.xml"), drawing),
            (format!("drawings/_rels/drawing{n}.xml.rels"), drawing_rels),
            (format!("charts/chart{n}.xml"), chart.to_owned()),
        ] {
            parts.push((format!("xl/{path}"), xml.into_bytes()));
        }
    }
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[test]
fn monochrome_chart_and_shared_picture_keep_brightness_and_alpha_per_sheet() {
    let workbook = drawing_book(r#"<pageSetup blackAndWhite="1"/>"#);
    let export = workbook.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(export.page_sources, [(SheetId(0), 0), (SheetId(1), 0)]);
    let mut bytes = export.bytes.as_slice();
    assert_eq!(decoded_stream(&mut bytes), [128]);
    assert_eq!(decoded_stream(&mut bytes), [76, 76, 76]);
    let mono = page_stream(&mut bytes);
    for line in mono.lines() {
        let channels: Vec<_> = line.split_ascii_whitespace().collect();
        if let [r, g, b, "rg" | "RG"] = channels.as_slice() {
            assert!(r == g && g == b, "{line}");
        }
    }
    for gray in [76, 150] {
        let v = gray as f32 / 255.0;
        assert!(mono.contains(&format!("{v} {v} {v} rg")));
    }
    assert_eq!(decoded_stream(&mut bytes), [128]);
    assert_eq!(decoded_stream(&mut bytes), [255, 0, 0]);
    let color = page_stream(&mut bytes);
    assert!(color.contains("1 0 0 rg"));
    assert!(color.contains("0 1 0 rg"));
}

#[test]
fn draft_ignores_drawings_beyond_the_last_cell_before_counting_pages() {
    let workbook =
        drawing_book(r#"<pageSetup draft="1"/><rowBreaks><brk id="2" man="1"/></rowBreaks>"#);
    let options = PdfOptions::default().sheets([SheetId(0)]).max_pages(1);
    let export = workbook.export_pdf(&options).unwrap();
    assert_eq!(export.page_sources, [(SheetId(0), 0)]);
    let content = page_stream(&mut export.bytes.as_slice());
    assert_eq!(text(&String::from_utf8_lossy(&export.bytes), &content), "5");
}

#[test]
fn only_comments_still_warn_on_the_first_sheet_page() {
    let workbook = book(
        r#"<printOptions headings="1"/><pageSetup blackAndWhite="1" draft="1" cellComments="atEnd" errors="blank"/>"#,
    );
    let pdf = workbook.export_pdf(&PdfOptions::default()).unwrap();
    let warnings: Vec<_> = pdf
        .warnings
        .iter()
        .map(|warning| (warning.page, pdf_warning_kind_name(&warning.kind)))
        .filter(|(_, name)| !name.starts_with("font_"))
        .collect();
    let comments = "cell_comments_unsupported";
    assert_eq!(warnings, [(Some(0), comments), (Some(2), comments)]);
}

#[test]
fn omitted_and_explicit_default_print_options_produce_identical_pdf_bytes() {
    let options = PdfOptions::default();
    let plain = book("").export_pdf(&options).unwrap();
    let explicit = book(
        r#"<printOptions headings="0"/><pageSetup blackAndWhite="0" draft="0" errors="displayed"/>"#,
    )
    .export_pdf(&options)
    .unwrap();
    assert_eq!(plain.bytes, explicit.bytes);
}

#[test]
fn page_and_byte_limits_refuse_the_whole_export() {
    let workbook = book("");
    let options = PdfOptions::default();
    assert!(workbook.export_pdf(&options.clone().max_pages(2)).is_err());
    let field = options.clone().file_name("X".repeat(32_768));
    assert!(workbook.export_pdf(&field).is_err());
    assert!(matches!(
        workbook.export_pdf(&options.max_bytes(32)),
        Err(Error::Pdf(message)) if message.contains("output limit")
    ));
}
