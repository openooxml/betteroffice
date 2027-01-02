use betteroffice_docx::{Document, DroppedStructure, SaveOptions, SaveReport};

const DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
const NAMESPACES: &str = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14""#;
const SECTION: &str = r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#;
const SMART_TAG: &str = r#"<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:r><w:t>Ancient</w:t></w:r></w:smartTag>"#;
const MAIN: &str = "word/document.xml";
/// An empty paragraph with mark formatting, whose text edit the crate saves as a whole write.
const EMPTY_MARKED: &str = r#"<w:p w14:paraId="0000000E" w14:textId="77777777"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>"#;

fn main_part(body: &str) -> String {
    format!("{DECLARATION}<w:document {NAMESPACES}><w:body>{body}{SECTION}</w:body></w:document>")
}

fn docx(document: &str) -> Vec<u8> {
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (MAIN.to_owned(), document.as_bytes().to_vec()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn saved_main_part(package: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(package).unwrap();
    let (_, bytes) = parts
        .iter()
        .find(|(name, _)| name == MAIN)
        .expect("word/document.xml");
    String::from_utf8(bytes.clone()).unwrap()
}

fn paragraph(id: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}" w14:textId="77777777">{content}</w:p>"#)
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn smart_tag_paragraph() -> String {
    paragraph("0000000B", &format!("{}{SMART_TAG}", run("Near ")))
}

fn source() -> String {
    main_part(
        &[
            paragraph("0000000A", &run("Alpha.")),
            smart_tag_paragraph(),
            EMPTY_MARKED.to_owned(),
            paragraph("0000000D", &run("Delta.")),
        ]
        .concat(),
    )
}

fn open() -> Document {
    Document::open(&docx(&source())).unwrap()
}

fn report_of(document: &Document) -> SaveReport {
    let report = document.save_report().unwrap();
    assert_eq!(
        report.bytes,
        document.save().unwrap(),
        "report bytes differ from save"
    );
    report
}

fn assert_nothing_reported(report: &SaveReport) {
    assert!(
        report.kept_unchanged.is_none(),
        "{:?}",
        report.kept_unchanged
    );
    assert!(
        report.structure_dropped.is_none(),
        "{:?}",
        report.structure_dropped
    );
    assert!(!report.whole_model_write);
}

fn assert_whole_model_write(report: &SaveReport) {
    assert!(report.whole_model_write);
    assert!(
        report.kept_unchanged.is_none(),
        "{:?}",
        report.kept_unchanged
    );
    assert_eq!(
        dropped_by_paragraph(report),
        [("0000000B", vec!["w:smartTag"])]
    );
}

#[test]
fn an_unedited_save_reports_nothing_kept_or_dropped() {
    let source = source();
    let package = docx(&source);
    let document = Document::open(&package).unwrap();
    let report = report_of(&document);
    assert_nothing_reported(&report);
    assert_eq!(report.bytes, package);
    assert_eq!(saved_main_part(&report.bytes), source);
}

#[test]
fn an_unedited_save_with_options_reports_the_bytes_save_with_options_writes() {
    let document = open();
    let options = SaveOptions {
        update_modified_date: true,
        modified_by: Some("Reviewer".to_owned()),
        ..SaveOptions::default()
    };
    let report = document.save_report_with_options(options.clone()).unwrap();
    assert_eq!(report.bytes, document.save_with_options(options).unwrap());
}

#[test]
fn one_edited_paragraph_reports_nothing_and_keeps_the_smart_tag() {
    let mut document = open();
    document
        .replace_paragraph_text("0000000D", "Delta edited.")
        .unwrap();
    let report = report_of(&document);
    assert_nothing_reported(&report);
    let saved = saved_main_part(&report.bytes);
    assert!(saved.contains("Delta edited."), "{saved}");
    assert!(saved.contains(&smart_tag_paragraph()), "{saved}");
}

#[test]
fn one_edited_paragraph_with_options_reports_the_bytes_save_with_options_writes() {
    let mut document = open();
    document
        .replace_paragraph_text("0000000D", "Delta edited.")
        .unwrap();
    let options = SaveOptions {
        now: "2026-01-02T03:04:05.000Z".to_owned(),
        ..SaveOptions::default()
    };
    let report = document.save_report_with_options(options.clone()).unwrap();
    assert_eq!(report.bytes, document.save_with_options(options).unwrap());
    assert_nothing_reported(&report);
}

#[test]
fn a_whole_write_without_a_save_plan_says_so() {
    let mut document = open();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    let report = report_of(&document);
    assert_whole_model_write(&report);
    assert!(saved_main_part(&report.bytes).contains(">X<"));
}

#[test]
fn a_model_edit_that_drops_a_smart_tag_does_not_report_nothing_dropped() {
    let mut document = open();
    document
        .replace_paragraph_text("0000000D", "Delta edited.")
        .unwrap();
    document.model_mut();
    let report = report_of(&document);
    let saved = saved_main_part(&report.bytes);
    assert!(saved.contains("Delta edited."), "{saved}");
    assert!(!saved.contains("<w:smartTag"), "{saved}");
    assert_eq!(
        dropped_by_paragraph(&report),
        [("0000000B", vec!["w:smartTag"])]
    );
}

/// The paragraphs of the main part, the only one with losses, and what each lost.
fn dropped_by_paragraph(report: &SaveReport) -> Vec<(&str, Vec<&str>)> {
    let Some([structure]) = report.structure_dropped.as_deref() else {
        panic!("one part: {:?}", report.structure_dropped);
    };
    assert_eq!(structure.part, MAIN);
    structure
        .paragraphs
        .iter()
        .map(|paragraph| {
            let dropped = paragraph.dropped.iter().map(String::as_str).collect();
            (paragraph.para_id.as_str(), dropped)
        })
        .collect()
}

/// [`source`] with a text effect in 0000000A.
fn open_with_text_fill() -> Document {
    let fill = r#"<w:r><w:rPr><w14:textFill><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textFill></w:rPr><w:t>Filled</w:t></w:r>"#;
    let source = source().replace(&run("Alpha."), fill);
    assert!(source.contains(fill));
    Document::open(&docx(&source)).unwrap()
}

#[test]
fn a_whole_write_names_what_it_drops_from_paragraphs_nobody_edited() {
    let expected = [
        ("0000000A", vec!["w14:textFill"]),
        ("0000000B", vec!["w:smartTag"]),
    ];
    let mut document = open_with_text_fill();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    let report = report_of(&document);
    let saved = saved_main_part(&report.bytes);
    assert!(!saved.contains("textFill") && !saved.contains("smartTag"));
    assert!(report.whole_model_write);
    assert_eq!(dropped_by_paragraph(&report), expected);

    let mut document = open_with_text_fill();
    document.replace_paragraph_text("0000000D", "X").unwrap();
    document.model_mut();
    let report = report_of(&document);
    assert!(report.whole_model_write);
    assert_eq!(dropped_by_paragraph(&report), expected);
}

#[test]
fn a_whole_write_names_a_lost_section_change_and_not_the_margins_it_kept() {
    let margins = |top: u32| {
        format!(
            r#"<w:pgMar w:top="{top}" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>"#
        )
    };
    let change = format!(
        r#"{}<w:sectPrChange w:id="9" w:author="A" w:date="2026-01-02T03:04:05Z" w16du:dateUtc="2026-01-02T03:04:05Z"><w:sectPr>{}</w:sectPr></w:sectPrChange></w:sectPr>"#,
        margins(1000),
        margins(2000)
    );
    let source = main_part(EMPTY_MARKED)
        .replace("</w:sectPr>", &change)
        .replace(
            r#"mc:Ignorable="w14""#,
            r#"xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" mc:Ignorable="w14 w16du""#,
        );
    let mut document = Document::open(&docx(&source)).unwrap();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    document.model_mut();
    let report = report_of(&document);
    assert!(saved_main_part(&report.bytes).contains(r#"w:top="1000""#));
    let [dropped] = &report.structure_dropped.unwrap()[..] else {
        panic!("one part");
    };
    assert_eq!(dropped.dropped, ["w:sectPrChange"]);
}

#[test]
fn a_whole_write_that_drops_nothing_reports_nothing() {
    let body = [
        paragraph("0000000A", &run("Alpha.")),
        EMPTY_MARKED.to_owned(),
    ]
    .concat();
    let mut document = Document::open(&docx(&main_part(&body))).unwrap();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    document.model_mut();
    let report = report_of(&document);
    assert!(report.whole_model_write);
    assert!(
        report.structure_dropped.is_none(),
        "{:?}",
        report.structure_dropped
    );
}

#[test]
fn a_whole_write_with_options_reports_the_bytes_save_with_options_writes() {
    let mut document = open();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    let options = SaveOptions {
        now: "2026-01-02T03:04:05.000Z".to_owned(),
        update_modified_date: true,
        modified_by: None,
    };
    let report = document.save_report_with_options(options.clone()).unwrap();
    assert_eq!(report.bytes, document.save_with_options(options).unwrap());
    assert_whole_model_write(&report);
}

const STRUCTURED_DOCUMENT: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
    r#"<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"><w:body>"#,
    r#"<w:p w14:paraId="0000000A" w14:textId="77777777"><w:r><w:t xml:space="preserve">Near </w:t></w:r><w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:r><w:t>Ancient</w:t></w:r></w:smartTag></w:p>"#,
    r#"<w:p w14:paraId="0000000B" w14:textId="77777777"><w:customXml w:uri="urn:pr1" w:element="tagged"><w:r><w:t>Tagged</w:t></w:r></w:customXml></w:p>"#,
    r#"<w:p w14:paraId="0000000C" w14:textId="77777777"><w:bookmarkStart w:id="1" w:name="pr1mark"/><w:r><w:t>Marked</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#,
    r#"<w:p w14:paraId="0000000D" w14:textId="77777777"><w:pPr><mc:AlternateContent><mc:Choice Requires="w14"><w:jc w:val="center"/></mc:Choice><mc:Fallback><w:jc w:val="left"/></mc:Fallback></mc:AlternateContent></w:pPr><w:r><w:t>aaaa</w:t></w:r></w:p>"#,
    r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#,
    r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#,
);

#[test]
fn shortening_repeated_text_preserves_everything_but_the_edited_text() {
    let mut document = Document::open(&docx(STRUCTURED_DOCUMENT)).unwrap();
    document.replace_paragraph_text("0000000D", "aaa").unwrap();
    let report = report_of(&document);
    assert_nothing_reported(&report);
    assert_eq!(
        saved_main_part(&report.bytes),
        STRUCTURED_DOCUMENT.replace(">aaaa<", ">aaa<")
    );
}

#[test]
fn a_whole_write_in_the_save_plan_reports_the_structure_it_drops() {
    let source = STRUCTURED_DOCUMENT.replace("<w:body>", "<w:body><!-- a < b -->");
    let mut document = Document::open(&docx(&source)).unwrap();
    document.replace_paragraph_text("0000000D", "aaa").unwrap();
    let report = report_of(&document);
    let saved = saved_main_part(&report.bytes);
    assert!(saved.contains(">aaa<"));
    assert!(!saved.contains("<w:smartTag") && !saved.contains("<w:customXml"));
    assert!(!report.whole_model_write);
    assert!(
        report.kept_unchanged.is_none(),
        "{:?}",
        report.kept_unchanged
    );
    let dropped = report
        .structure_dropped
        .expect("the whole write's dropped structure is reported");
    assert_eq!(dropped.len(), 1, "{dropped:?}");
    let DroppedStructure {
        part,
        dropped: names,
        paragraphs,
    } = &dropped[0];
    assert_eq!(part, MAIN);
    assert_eq!(names, &["w:smartTag", "w:customXml", "#comment"]);
    let paragraphs: Vec<(u32, &str, &str, &[String])> = paragraphs
        .iter()
        .map(|paragraph| {
            (
                paragraph.ordinal,
                paragraph.para_id.as_str(),
                paragraph.text.as_str(),
                paragraph.dropped.as_slice(),
            )
        })
        .collect();
    let smart_tag = ["w:smartTag".to_owned()];
    let custom_xml = ["w:customXml".to_owned()];
    assert_eq!(
        paragraphs,
        [
            (0, "0000000A", "Near Ancient", &smart_tag[..]),
            (1, "0000000B", "Tagged", &custom_xml[..]),
        ]
    );
}
